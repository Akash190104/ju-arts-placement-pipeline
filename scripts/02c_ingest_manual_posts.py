#!/usr/bin/env python3
"""
Step 2c: Manual Job Lead Ingester
Jadavpur University, Faculty of Arts — Campus Recruitment Pipeline

Reads structured job leads pasted by Placement Coordinators into `data/manual_leads.txt`
(e.g., from curator LinkedIn feeds such as https://www.linkedin.com/in/nirmalya-kanungo-75a0a025a,
WhatsApp placement groups, alumni forwards, or faculty referrals), scores them using the EXACT
15-department syllabus scoring engine from `scripts/02_scrape_jobs.py`, and merges/deduplicates
them into `data/scored_jobs.json` and `data/scored_jobs.csv` WITHOUT losing existing scraped jobs.

Usage:
    /Users/akash/Projects/placement/.venv/bin/python scripts/02c_ingest_manual_posts.py
    /Users/akash/Projects/placement/.venv/bin/python scripts/02c_ingest_manual_posts.py --dry-run
"""

from __future__ import annotations

import argparse
import importlib.util
import json
import logging
import re
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Set, Tuple

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_INPUT_PATH = PROJECT_ROOT / "data" / "manual_leads.txt"
SCORED_JSON_PATH = PROJECT_ROOT / "data" / "scored_jobs.json"
SCORED_CSV_PATH = PROJECT_ROOT / "data" / "scored_jobs.csv"
SUMMARY_JSON_PATH = PROJECT_ROOT / "data" / "scrape_summary.json"
SCRAPER_MODULE_PATH = PROJECT_ROOT / "scripts" / "02_scrape_jobs.py"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("ju_manual_ingester")


def load_scraper_module():
    """Dynamically import scripts/02_scrape_jobs.py so both scripts share exact scoring logic."""
    spec = importlib.util.spec_from_file_location("ju_scrape_jobs", SCRAPER_MODULE_PATH)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Unable to load scraper module at {SCRAPER_MODULE_PATH}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


FIELD_ALIASES = {
    "company": "company_name",
    "company_name": "company_name",
    "organization": "company_name",
    "organisation": "company_name",
    "title": "job_title",
    "job_title": "job_title",
    "role": "job_title",
    "position": "job_title",
    "location": "location",
    "location_work_mode": "location",
    "city": "location",
    "url": "job_url",
    "job_url": "job_url",
    "link": "job_url",
    "source_url": "job_url",
    "source": "source_platform",
    "source_platform": "source_platform",
    "platform": "source_platform",
    "date": "date_posted",
    "date_posted": "date_posted",
    "hr_name": "hr_contact_name",
    "hr_contact_name": "hr_contact_name",
    "contact_name": "hr_contact_name",
    "recruiter": "hr_contact_name",
    "email": "hr_email",
    "hr_email": "hr_email",
    "contact_email": "hr_email",
    "contact_linkedin": "contact_linkedin_url",
    "contact_linkedin_url": "contact_linkedin_url",
    "linkedin": "contact_linkedin_url",
    "description": "description",
    "about": "description",
    "details": "description",
    "jd": "description",
}


def parse_manual_leads_file(path: Path) -> List[Dict[str, str]]:
    """
    Parse `---`-delimited blocks from manual_leads.txt.
    Lines starting with `#` are ignored as comments so template examples never pollute data.
    """
    if not path.exists():
        logger.warning("Manual leads file not found at %s", path)
        return []

    raw_lines = path.read_text(encoding="utf-8").splitlines()
    # Filter out comment lines (lines whose stripped form starts with '#')
    active_lines = [line for line in raw_lines if not line.lstrip().startswith("#")]
    content = "\n".join(active_lines).strip()
    if not content:
        return []

    raw_blocks = re.split(r"(?m)^\s*---+\s*$", content)
    entries: List[Dict[str, str]] = []

    for block in raw_blocks:
        block = block.strip()
        if not block:
            continue

        entry: Dict[str, str] = {}
        current_key: str | None = None

        for line in block.splitlines():
            m = re.match(r"^([A-Za-z][A-Za-z0-9_ ]{1,24})\s*:\s*(.*)$", line)
            if m:
                raw_k = re.sub(r"\s+", "_", m.group(1).strip().lower())
                mapped_k = FIELD_ALIASES.get(raw_k)
                if mapped_k:
                    current_key = mapped_k
                    val = m.group(2).strip()
                    if mapped_k in entry and entry[mapped_k]:
                        entry[mapped_k] = f"{entry[mapped_k]} {val}".strip()
                    else:
                        entry[mapped_k] = val
                    continue

            # Continuation line (e.g., multi-line Description)
            if current_key is not None:
                entry[current_key] = f"{entry.get(current_key, '')}\n{line.strip()}".strip()

        if entry.get("company_name") and entry.get("job_title"):
            entries.append(entry)
        elif entry:
            logger.warning("Skipping incomplete manual lead block (missing Company or Title): %s", entry)

    return entries


def score_manual_entries(
    entries: List[Dict[str, str]],
    scraper_mod: Any,
    skill_map: Dict[str, Any],
    allow_senior: bool = False,
    min_score: int = 20,
) -> List[Dict[str, Any]]:
    """Score parsed manual lead entries using the exact MultiDepartmentScorer."""
    scorer = scraper_mod.MultiDepartmentScorer(skill_map)
    today_str = date.today().strftime("%Y-%m-%d")
    scored: List[Dict[str, Any]] = []

    for entry in entries:
        company = scraper_mod.clean_raw_text(entry.get("company_name", ""))
        title = scraper_mod.clean_raw_text(entry.get("job_title", ""))
        desc = scraper_mod.clean_raw_text(entry.get("description", ""))
        location_raw = scraper_mod.clean_raw_text(entry.get("location", "")) or "India"
        url_raw = (entry.get("job_url") or "").strip()
        job_url = scraper_mod.canonicalize_url(url_raw) if url_raw.startswith(("http://", "https://")) else url_raw
        source = scraper_mod.clean_raw_text(entry.get("source_platform", "")) or "LinkedIn Curated Feed"

        if not allow_senior:
            is_sen, reason = scraper_mod.is_senior_or_ineligible(title, desc)
            if is_sen:
                logger.info("Skipping manual lead '%s' @ '%s' (%s). Pass --allow-senior to override.",
                            title, company, reason)
                continue

        is_remote = bool(re.search(r"\b(?:remote|wfh|work\s+from\s+home)\b", f"{location_raw} {title}", re.I))
        loc_mode = scraper_mod.format_location_work_mode(location_raw, is_remote, title, desc)
        sector = scraper_mod.infer_sector_industry(title, company, desc, source)
        date_posted = scraper_mod.normalize_date_posted(entry.get("date_posted", ""), today_str)

        score_res = scorer.score_job(
            title=title,
            description=desc,
            company=company,
            sector=sector,
            source_platform=source,
        )
        if score_res["relevance_score_primary"] < min_score:
            logger.info("Skipping low-relevance manual lead '%s' @ '%s' (score=%d).",
                        title, company, score_res["relevance_score_primary"])
            continue

        # Extract / validate contact info
        explicit_email = (entry.get("hr_email") or "").strip()
        hr_email = scraper_mod.extract_emails_from_text(desc, extra_emails=explicit_email)
        hr_name = scraper_mod.clean_raw_text(entry.get("hr_contact_name", "")) or scraper_mod.extract_hr_contact_name(desc)
        contact_li = (
            scraper_mod.extract_linkedin_profile_url(entry.get("contact_linkedin_url", ""))
            or scraper_mod.extract_linkedin_profile_url(desc)
        )

        about = scraper_mod.make_about_the_job(
            desc,
            title=title,
            company=company,
            location=loc_mode,
            sector=sector,
            matched_skills=score_res["matched_syllabus_skills"],
        )

        scored.append({
            "job_id": "",
            "company_name": company,
            "sector_industry": sector,
            "job_title": title,
            "about_the_job": about,
            "job_url": job_url,
            "source_platform": source,
            "location_work_mode": loc_mode,
            "date_posted": date_posted,
            "primary_department": score_res["primary_department"],
            "secondary_departments": score_res["secondary_departments"],
            "relevance_score_primary": int(score_res["relevance_score_primary"]),
            "matched_syllabus_skills": score_res["matched_syllabus_skills"],
            "department_tiers": score_res["department_tiers"],
            "hr_contact_name": hr_name,
            "hr_email": hr_email,
            "contact_linkedin_url": contact_li,
        })

    return scored


def merge_into_scored_dataset(
    new_jobs: List[Dict[str, Any]],
    scraper_mod: Any,
    json_path: Path = SCORED_JSON_PATH,
    csv_path: Path = SCORED_CSV_PATH,
    summary_path: Path = SUMMARY_JSON_PATH,
    dry_run: bool = False,
) -> Tuple[int, int]:
    """Merge new manual leads into data/scored_jobs.json without dropping existing scraped jobs."""
    existing_jobs: List[Dict[str, Any]] = []
    total_raw = 0
    if json_path.exists():
        with open(json_path, "r", encoding="utf-8") as f:
            payload = json.load(f)
        existing_jobs = payload.get("jobs", []) or []
        total_raw = int(payload.get("stats", {}).get("total_raw", len(existing_jobs)))

    seen_urls: Set[str] = set()
    seen_exact: Set[Tuple[str, str, str]] = set()
    seen_norm: Set[Tuple[str, str, str]] = set()

    for j in existing_jobs:
        if j.get("job_url"):
            seen_urls.add(scraper_mod.canonicalize_url(j["job_url"]) or j["job_url"])
        seen_exact.add((
            j.get("company_name", "").lower().strip(),
            j.get("job_title", "").lower().strip(),
            j.get("location_work_mode", "").lower().strip(),
        ))
        city_part = j.get("location_work_mode", "").split("/")[0].strip().lower()
        seen_norm.add((
            scraper_mod.normalize_company_for_dedup(j.get("company_name", "")),
            scraper_mod.normalize_title_for_dedup(j.get("job_title", "")),
            city_part,
        ))

    added = 0
    skipped_dup = 0
    merged = list(existing_jobs)

    for nj in new_jobs:
        u = scraper_mod.canonicalize_url(nj.get("job_url", "")) or nj.get("job_url", "")
        ex = (
            nj["company_name"].lower().strip(),
            nj["job_title"].lower().strip(),
            nj["location_work_mode"].lower().strip(),
        )
        city_part = nj["location_work_mode"].split("/")[0].strip().lower()
        nm = (
            scraper_mod.normalize_company_for_dedup(nj["company_name"]),
            scraper_mod.normalize_title_for_dedup(nj["job_title"]),
            city_part,
        )

        if (u and u in seen_urls) or ex in seen_exact or nm in seen_norm:
            skipped_dup += 1
            continue

        if u:
            seen_urls.add(u)
        seen_exact.add(ex)
        seen_norm.add(nm)
        merged.append(nj)
        added += 1

    if dry_run:
        logger.info("[DRY RUN] Would add %d new manual leads (%d duplicates skipped). Total would be %d.",
                    added, skipped_dup, len(merged))
        return added, skipped_dup

    if added == 0:
        logger.info("No new manual leads to add (%d duplicates skipped). Existing %d jobs untouched.",
                    skipped_dup, len(existing_jobs))
        return 0, skipped_dup

    # Re-sort cleanly and re-number sequential job_ids so zero duplicates occur
    merged.sort(key=lambda j: j.get("company_name", "").lower())
    merged.sort(key=lambda j: j.get("date_posted", ""), reverse=True)
    merged.sort(key=lambda j: 1 if j.get("hr_email") else 0, reverse=True)
    merged.sort(key=lambda j: int(j.get("relevance_score_primary", 0)), reverse=True)
    for idx, job_obj in enumerate(merged, 1):
        job_obj["job_id"] = f"REC-{idx:03d}"

    # Preserve existing platform diagnostics if summary exists
    existing_diag: Dict[str, Any] = {}
    existing_filter: Dict[str, Any] = {}
    if summary_path.exists():
        try:
            old_sum = json.loads(summary_path.read_text(encoding="utf-8"))
            existing_diag = old_sum.get("platform_diagnostics", {})
            existing_filter = old_sum.get("filter_and_dedup_breakdown", {})
        except Exception:
            pass
    existing_diag["ManualLeads"] = {
        "last_ingested_at": datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
        "added_last_run": added,
        "duplicates_skipped_last_run": skipped_dup,
    }

    scraper_mod.export_outputs(
        jobs=merged,
        total_raw=total_raw + added,
        platform_diagnostics=existing_diag,
        filter_stats=existing_filter,
        json_path=json_path,
        csv_path=csv_path,
        summary_path=summary_path,
    )
    logger.info("Merged %d manual leads into dataset (total=%d). Next: re-run scripts/03_build_workbook.py.",
                added, len(merged))
    return added, skipped_dup


def main() -> None:
    parser = argparse.ArgumentParser(description="Ingest manually pasted job leads into JU Arts scored_jobs dataset")
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT_PATH, help="Path to manual_leads.txt")
    parser.add_argument("--output-json", type=Path, default=SCORED_JSON_PATH, help="Path to scored_jobs.json")
    parser.add_argument("--output-csv", type=Path, default=SCORED_CSV_PATH, help="Path to scored_jobs.csv")
    parser.add_argument("--dry-run", action="store_true", help="Parse and score without modifying output files")
    parser.add_argument("--allow-senior", action="store_true", help="Allow senior titles if manually curated")
    args = parser.parse_args()

    scraper_mod = load_scraper_module()
    skill_map = scraper_mod.load_skill_map()

    entries = parse_manual_leads_file(args.input)
    if not entries:
        logger.info("No active (uncommented) manual lead entries found in %s. Nothing to merge.", args.input)
        return

    logger.info("Parsed %d active manual lead entries from %s.", len(entries), args.input)
    scored_manual = score_manual_entries(
        entries=entries,
        scraper_mod=scraper_mod,
        skill_map=skill_map,
        allow_senior=args.allow_senior,
    )
    logger.info("Scored %d eligible manual leads.", len(scored_manual))

    merge_into_scored_dataset(
        new_jobs=scored_manual,
        scraper_mod=scraper_mod,
        json_path=args.output_json,
        csv_path=args.output_csv,
        dry_run=args.dry_run,
    )


if __name__ == "__main__":
    main()
