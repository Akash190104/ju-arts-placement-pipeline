#!/usr/bin/env python3
"""
Step 1: Curriculum PDF Text Extraction & Multi-Department Skill Mapping
Jadavpur University — Faculty of Arts Campus Recruitment Pipeline

Responsibilities:
1. Optionally sync curriculum PDFs from Google Drive (`--sync-drive`) using `gdrive readonly`
   with rate-limit pacing and retry logic, skipping the duplicate Bengali PDF in History.
2. Extract clean UTF-8 text from all downloaded curriculum PDFs and the Placement Brochure
   into `data/extracted_text/` using `pdfplumber` with `pypdf` fallback (and preserving
   visual-inspection transcriptions for image-rendered pages such as Economics and Brochure
   skill-set/recruiter infographics).
3. Generate `config/department_skill_map.json` with all 15 canonical departments, exact
   filter keys, real syllabus-grounded competencies, non-rigid cross-department clusters,
   and 32 curated entry-level scrape queries.
4. Validate both `config/department_skill_map.json` and `config/coordinators.json`.
"""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
import time
from pathlib import Path
from typing import Any

import pdfplumber
from pypdf import PdfReader

BASE_DIR = Path("/Users/akash/Projects/placement")
CURRICULA_DIR = BASE_DIR / "data" / "curricula"
EXTRACTED_DIR = BASE_DIR / "data" / "extracted_text"
MANIFEST_PATH = BASE_DIR / "data" / "drive_manifest.json"
SKILL_MAP_PATH = BASE_DIR / "config" / "department_skill_map.json"
COORDINATORS_PATH = BASE_DIR / "config" / "coordinators.json"

ROOT_FOLDER_ID = "1lM5l2HonBBrQgOqP4wBYRKLQDs-bZgD9"
BROCHURE_ID = "1NrrrjrBipnxgJlXFYegf845CYBSmXtHa"
BROCHURE_URL = f"https://drive.google.com/file/d/{BROCHURE_ID}/view"

CANONICAL_DEPARTMENTS: list[tuple[str, str, str | None]] = [
    ("Bengali", "Bengali", "1nB8XC-lqfs1PU9WpoKF35sAXKWxPziwt"),
    ("Comparative Literature", "Comp_Lit", "1gAqFBImhq_auOxdNshB146Hro88mE4CO"),
    ("Economics", "Economics", "1OIgcRw-3iSh7Lrh0uZgOXyyhRCfpQx2Y"),
    ("Education", "Education", None),
    ("English", "English", "1GuKx0siKGIl8a_dCLVYCYuN2Wy6tX2Af"),
    ("Film Studies", "Film_Studies", None),
    ("History", "History", "1lwdJbUQUzGN_Ellgt6fJcJihp0msB3eo"),
    ("International Relations", "IR", "1FyWH7QIHy-DfIvNZTpY6KJR-oGlqi82N"),
    ("Journalism & Mass Communication", "Journalism_MC", None),
    ("Library & Information Science", "Lib_Info_Sci", "1jz6KpPbhEvO0vbceiOZ5XikxOU2cwD84"),
    ("Linguistics", "Linguistics", "1a820U_cLpl2qM2MdCxD4B2mvIXAgVMfX"),
    ("Philosophy", "Philosophy", None),
    ("Physical Education & Sports Science", "Phys_Ed", None),
    ("Sanskrit", "Sanskrit", "1O9tBfmZQv0zGTdheBv4HmrNL0KfjFUCV"),
    ("Sociology", "Sociology", "1TdZKrdYTgXeyQX3s1vSrx2kfmwTUVR3i"),
]

TARGET_GEOGRAPHIES = [
    "Kolkata, West Bengal, India",
    "Bengaluru, Karnataka, India",
    "Delhi, India",
    "Mumbai, Maharashtra, India",
    "Hyderabad, Telangana, India",
    "Pune, Maharashtra, India",
    "Remote",
]

# Transcribed verbatim from visual inspection of image-only PDF pages
ECONOMICS_IMAGE_TRANSCRIPTION = """
--- VISUAL TRANSCRIPTION OF IMAGE-ONLY PAGE 1 (Dept._of_Economics,_Profile,_JU.pdf) ---
DEPARTMENT OF ECONOMICS • JADAVPUR UNIVERSITY
CBCS Curriculum for Integrated Dual Degree (B.A. & M.A.) Program in Economics
Batch: 2025-2027 (PG) | Total: 42 Courses (23 Core, 11 DSE Electives, 4 GE, 2 AECC, 2 SEC)
Eligibility: At least 75% in aggregate with 75% marks in Mathematics / Applied Mathematics.

PART I: UNDERGRADUATE LEVEL (B.A. ECONOMICS) — SEMESTERS I TO VI (26 COURSES)
Semester I: Introductory Microeconomics; Mathematical Methods in Economics BI; English Comm./Env. Science; Mathematics 1 (Set Theory & Calculus)
Semester II: Introductory Macroeconomics; Statistical Methods for Economics; English Comm./Env. Science; Mathematics 2 (Linear Algebra & Diff. Eq.)
Semester III: Microeconomics BI (Consumer & Producer); Macroeconomics BI (Keynesian & IS-LM); Mathematical Methods in Economics BII; Computer Applications 1; Advanced Statistics (Prob. & Inference)
Semester IV: Microeconomics BII (Gen. Eq. & Game Theory); Macroeconomics BII (Schools & Growth); Introductory Econometrics; Computer Applications 2; Applied Economics / General Equilibrium / Linear Prog
Semester V: International Economics BI; Public Economics BI; Eco of Health & Education / Indian Economy / Res. & Env.; Financial Eco BI / Economic Thought / Topics Micro I
Semester VI: Indian Economy BI; Development Economics BI; Money & Fin. Markets / Open Economy / Topics Micro II; Project or Term Paper

PART II: POSTGRADUATE LEVEL (M.A. ECONOMICS) — SEMESTERS VII TO X (16 COURSES)
Semester VII: Microeconomics AI (Analysis & Strategy); Macroeconomics AI (Diseq. & Structuralist); Econometrics AI (Single Equation & MLE); Development Economics AI (Risk & Impact)
Semester VIII: General Equilibrium & Welfare Analysis; Macroeconomics AII (OLG, RBC & Growth); Econometrics AII (Systems & Time Series); Indian Economy AI (Reforms & Sectors)
Semester IX: Microeconomics AII (Games & Contracts) + 3 DSE Electives from: Advanced Econometrics AI, Advanced Economic Theory AI, Financial Economics AI, Indian Economic History, Institutional Economics AI, International Economics AI (Pure Trade Theory), Public Economics AI, Resource & Environmental Economics AI (Local), Agricultural Economics, Experimental Economics, Operations Research.
Semester X: 4 DSE Specializations from: Adv. Econometrics AII, Adv. Theory AII (Games/Info), Financial Eco AII (Corporate), Indian Economy AIII (Policies), Institutional Eco AII (Law & Eco), Int'l Eco AII (Money, BOP), Public Economics AII, Resource & Env. AII (Global), Special Topics in Econometrics, Financial Institutions, Int'l Finance & Risk Mgt., State Economy (WB Economy), Int'l Trade & Development, Coordinated Trade Policies, Economics of Corruption, Urban Economics, Behavioural Economics, Economics of Social Sector, Industrial Economics.
""".strip()

BROCHURE_VISUAL_TRANSCRIPTION = """
--- VISUAL TRANSCRIPTION OF IMAGE-ONLY PAGES 9-11 (Placement_Brochure.pdf) ---
PAGE 9 (Brochure p. 07) — Hard & Technical Skills Offered by 2+ Departments (out of 13):
7+ Departments: Research Methods & Academic Research (11); Academic & Research Writing, Citation & Referencing incl. Literature Review (7); Content Writing, Creative & Article Writing (7); Editing, Copyediting & Proofreading (7); Translation, Transcription & Subtitling (7); Archiving, Digital Preservation & Documentation (7).
4 to 5 Departments: Report Writing & Project/Research Documentation (5); Statistical Analysis (SPSS, R, STATA, etc.) (5); Journalism, Reporting & Media Analysis (5); Scriptwriting & Screenwriting (4); Textual, Literary & Linguistic Analysis (4); Data Collection, Interpretation & Analysis (4); Data Visualisation & Presentation (4); Survey Design & Fieldwork (4); MS Office & Spreadsheet Proficiency (4); Public Policy & Policy Analysis (4).
3 Departments: Manuscript Studies & Textual Criticism (3); Foreign & Classical Language Proficiency (3); Cultural, Heritage & Museum Studies (3); AI, NLP & Prompt Engineering (3); Text Mining & Digital Humanities Tools (3); SEO, Social Media & Digital Marketing (3); Graphic & Visual Design (3); Teaching, Tutoring & Pedagogy (3); Educational Content & Learning Resource Development (3).
2 Departments: Book History, Printing Technology & Press Practices (2); Cataloguing, Classification & Metadata (2); Programming & Scripting (Python, R, SQL, Bash) (2); Database Management & Querying (2); Project Management & Coordination (2); HR, CSR & Social Impact (2); Records & Knowledge Management (2); PR & Corporate Communications (2); Fact-Checking, OSINT & Forensic Text Analysis (2); Video/Audio Editing, VFX & Multimedia Production (2); Typesetting & Technical Documentation (LaTeX) (2); Publication Research & Editorial Assistance (2).

PAGE 10 (Brochure p. 08) — Soft Skills Offered Across Departments:
Critical & Analytical Thinking (11); Communication Written & Verbal (10); Teamwork & Collaboration (10); Time Management (8); Adaptability & Learning Agility (8); Planning, Coordination & Organisation (8); Problem-Solving & Decision-Making (7); Observation & Interpretation (6); Presentation & Public Speaking (6); Creative Thinking & Narrative Building (6); Interpersonal Skills & Stakeholder Engagement (6); Attention to Detail & Accuracy (6); Research Aptitude & Intellectual Curiosity (5); Leadership (5); Negotiation & Conflict Resolution (5); Active Listening & Empathy (5); Cross-Cultural Awareness & Sensitivity (5); Initiative & Self-Motivation (3); Ethics & Professional Integrity (3); Debate & Argumentation (2); Teaching & Pedagogical Skills (1); Political & Socio-Economic Awareness (1); Multilingual Competency (1); Quantitative & Numerical Aptitude (1); Social Work & Animal Welfare (1); Floor & Stage Management (1); Casting Direction (1); Film Curation & Festival Programming (1); Cultural Curation, Archiving & Research (1).

PAGE 11 (Brochure p. 09) — Previous Recruiters:
Accenture, Cognizant, ABP Digital, Teach For India, Network18, Infopro Learning, Launched Global, SACRED, Transworld GLS.
""".strip()

_last_gdrive_call = 0.0


def run_gdrive(args: list[str], max_retries: int = 5) -> subprocess.CompletedProcess[str]:
    global _last_gdrive_call
    cmd = ["gdrive"] + args
    res: subprocess.CompletedProcess[str] | None = None
    for attempt in range(max_retries):
        elapsed = time.time() - _last_gdrive_call
        if elapsed < 2.0:
            time.sleep(2.0 - elapsed)
        _last_gdrive_call = time.time()
        res = subprocess.run(cmd, capture_output=True, text=True)
        if res.returncode == 0:
            return res
        err = (res.stderr or "") + "\n" + (res.stdout or "")
        if any(t in err for t in ("403", "rateLimitExceeded", "userRateLimitExceeded", "429", "quota")):
            wait = 10 * (2**attempt)
            print(f"[gdrive retry {attempt+1}/{max_retries}] sleeping {wait}s...", flush=True)
            time.sleep(wait)
            continue
        return res
    assert res is not None
    return res


def sanitize_filename(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|]+', "_", name.strip())
    return re.sub(r"\s+", "_", name)


def sync_google_drive() -> dict[str, Any]:
    CURRICULA_DIR.mkdir(parents=True, exist_ok=True)
    brochure_out = CURRICULA_DIR / "brochure" / "Placement_Brochure.pdf"
    brochure_out.parent.mkdir(parents=True, exist_ok=True)
    if not brochure_out.exists() or brochure_out.stat().st_size == 0:
        res = run_gdrive(["readonly", "download", BROCHURE_ID, "--out", str(brochure_out)])
        if res.returncode != 0:
            raise RuntimeError(f"Failed to download brochure: {res.stderr}")

    manifest: dict[str, Any] = {
        "root_folder_id": ROOT_FOLDER_ID,
        "root_folder_url": f"https://drive.google.com/drive/folders/{ROOT_FOLDER_ID}",
        "brochure": {
            "id": BROCHURE_ID,
            "name": "Jadavpur University, Faculty of Arts, Placement Brochure.pdf",
            "url": BROCHURE_URL,
            "local_path": str(brochure_out),
        },
        "departments": {},
        "skipped_files": [],
    }

    for dept_name, fk, folder_id in CANONICAL_DEPARTMENTS:
        if not folder_id:
            manifest["departments"][fk] = {
                "name": dept_name,
                "filter_key": fk,
                "folder_id": None,
                "folder_url": BROCHURE_URL,
                "files": [],
            }
            continue

        dept_dir = CURRICULA_DIR / fk
        dept_dir.mkdir(parents=True, exist_ok=True)
        res = run_gdrive(["readonly", "ls", folder_id, "--json"])
        if res.returncode != 0:
            raise RuntimeError(f"Failed to list {dept_name} ({folder_id}): {res.stderr}")
        items = json.loads(res.stdout or "[]")
        files_meta = []
        for item in items:
            fid = item["id"]
            fname = item["name"]
            mime = item.get("mimeType", "")
            if mime == "application/vnd.google-apps.folder":
                continue
            if fk == "History" and "bengali" in fname.lower():
                manifest["skipped_files"].append(
                    {
                        "department": dept_name,
                        "filter_key": fk,
                        "id": fid,
                        "name": fname,
                        "reason": "Duplicate Bengali curriculum file inside History folder",
                    }
                )
                continue
            safe_name = sanitize_filename(fname)
            out_path = dept_dir / safe_name
            if not out_path.exists() or out_path.stat().st_size == 0:
                if mime.startswith("application/vnd.google-apps."):
                    if not safe_name.lower().endswith(".pdf"):
                        out_path = dept_dir / f"{safe_name}.pdf"
                    dl = run_gdrive(["readonly", "export", fid, str(out_path), "--format", "pdf"])
                else:
                    dl = run_gdrive(["readonly", "download", fid, "--out", str(out_path)])
                if dl.returncode != 0:
                    raise RuntimeError(f"Failed to fetch {fname}: {dl.stderr}")
            files_meta.append(
                {
                    "id": fid,
                    "name": fname,
                    "mimeType": mime,
                    "url": f"https://drive.google.com/file/d/{fid}/view",
                    "local_path": str(out_path),
                    "size_bytes": out_path.stat().st_size,
                }
            )
        manifest["departments"][fk] = {
            "name": dept_name,
            "filter_key": fk,
            "folder_id": folder_id,
            "folder_url": f"https://drive.google.com/drive/folders/{folder_id}",
            "files": files_meta,
        }

    MANIFEST_PATH.parent.mkdir(parents=True, exist_ok=True)
    MANIFEST_PATH.write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
    return manifest


def clean_extracted_text(raw: str) -> str:
    # Remove binary control bytes while preserving newlines and tabs
    cleaned = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", raw)
    cleaned = cleaned.replace("(cid:127)", "•")
    cleaned = cleaned.replace("&amp;", "&")
    return cleaned


def extract_pdf_text(pdf_path: Path) -> tuple[str, int, int]:
    pages: list[str] = []
    empty_pages = 0
    with pdfplumber.open(pdf_path) as pdf:
        n_pages = len(pdf.pages)
        reader = PdfReader(str(pdf_path))
        for i, page in enumerate(pdf.pages):
            txt = (page.extract_text() or "").strip()
            if len(txt) < 30 and i < len(reader.pages):
                alt = (reader.pages[i].extract_text() or "").strip()
                if len(alt) > len(txt):
                    txt = alt
            txt = clean_extracted_text(txt)
            if len(txt) < 30:
                empty_pages += 1
            pages.append(f"--- PAGE {i + 1} ({len(txt)} chars) ---\n{txt}")
    return "\n\n".join(pages), n_pages, empty_pages


def extract_all_curricula(manifest: dict[str, Any]) -> dict[str, list[str]]:
    EXTRACTED_DIR.mkdir(parents=True, exist_ok=True)
    extracted_by_dept: dict[str, list[str]] = {}

    # 1. Placement Brochure
    brochure_path = Path(manifest["brochure"]["local_path"])
    brochure_txt, b_pages, b_empty = extract_pdf_text(brochure_path)
    brochure_full = f"{brochure_txt}\n\n{BROCHURE_VISUAL_TRANSCRIPTION}\n"
    brochure_out = EXTRACTED_DIR / "Placement_Brochure.txt"
    brochure_out.write_text(brochure_full, encoding="utf-8")
    print(
        f"[EXTRACT] {'Brochure':14s} | {brochure_path.name:52s} | pages={b_pages:2d} | "
        f"image_pages={b_empty:2d} | chars={len(brochure_full):6d}"
    )

    # 2. Department PDFs
    for _, fk, _ in CANONICAL_DEPARTMENTS:
        dept_meta = manifest["departments"].get(fk, {})
        rel_files: list[str] = []
        for fmeta in dept_meta.get("files", []):
            pdf_path = Path(fmeta["local_path"])
            txt, n_pages, n_empty = extract_pdf_text(pdf_path)
            if fk == "Economics" and n_empty > 0:
                txt = f"{txt}\n\n{ECONOMICS_IMAGE_TRANSCRIPTION}\n"
            out_path = EXTRACTED_DIR / f"{fk}__{pdf_path.stem}.txt"
            out_path.write_text(txt, encoding="utf-8")
            rel_path = str(out_path.relative_to(BASE_DIR))
            rel_files.append(rel_path)
            print(
                f"[EXTRACT] {fk:14s} | {pdf_path.name:52s} | pages={n_pages:2d} | "
                f"image_pages={n_empty:2d} | chars={len(txt):6d}"
            )
        if not rel_files:
            rel_files = [str(brochure_out.relative_to(BASE_DIR))]
        extracted_by_dept[fk] = rel_files

    return extracted_by_dept


def build_department_profiles(
    manifest: dict[str, Any], extracted_by_dept: dict[str, list[str]]
) -> list[dict[str, Any]]:
    def drive_url_for(fk: str) -> str:
        return manifest["departments"].get(fk, {}).get("folder_url") or BROCHURE_URL

    def file_urls_for(fk: str) -> list[str]:
        files = manifest["departments"].get(fk, {}).get("files", [])
        return [f["url"] for f in files] if files else [BROCHURE_URL]

    profiles: list[dict[str, Any]] = [
        {
            "name": "Bengali",
            "filter_key": "Bengali",
            "drive_url": drive_url_for("Bengali"),
            "curriculum_file_urls": file_urls_for("Bengali"),
            "curriculum_source": "Google Drive PDFs (4-Year BA Hons NEP 2020 & MA Bengali Placement Curricula)",
            "extracted_files": extracted_by_dept["Bengali"],
            "core_skills": [
                "Print & Book Production (Layout, Typography, Proofreading, Copyediting, Copyright)",
                "Bengali & English Literary Criticism, Aesthetics & Book Reviewing",
                "Periodical Desk & Field Reporting, Hard News & Digital Feature Writing",
                "Bidirectional Translation & Transcreation (Bengali, English, Hindi, Urdu)",
                "Subtitling, Dubbing Script Adaptation & Bilingual Glossary Building",
                "Sociolinguistics, Semiotics, Stylistics & Bengali Terminology Standardization",
                "Folkloristics, Oral Traditions & Ethnographic Field Surveys",
                "Bengali Manuscriptology (Puthi Preservation & Script Evolution)",
                "Cinema-Literature Adaptation Analysis & OTT Literary IP Scouting",
                "Drama, Theatre Criticism, Vernacular Copywriting & EdTech Bengali Content",
            ],
            "tools_and_methods": [
                "Copyediting & Proofreading Style Sheets",
                "Print & Book Production Workflows (Mudran o Granthanirman)",
                "Bilingual Glossaries & Translation QA",
                "Subtitling & Transcription Workflows",
                "Ethnographic & Sociolinguistic Field Surveys",
                "Oral-History Archiving & Puthi Cataloguing",
                "Script Breakdown & Literary IP Assessment",
                "MS Office & Digital Content Management",
            ],
            "job_titles": [
                "Editorial Assistant",
                "Copy Editor / Proofreader",
                "Publishing & Production Trainee",
                "Bengali Content Writer / Vernacular Copywriter",
                "Junior Journalist / Desk Reporter",
                "Literary & Editorial Translator",
                "Localization & Subtitling Associate",
                "OTT Regional Content Analyst",
                "Script & Story Research Assistant",
                "Language & Terminology Associate",
                "Qualitative & Ethnographic Research Assistant",
                "Oral-History & Archival Associate",
                "Arts & Literary Festival Coordinator",
                "NGO Documentation Officer",
                "Bengali Subject Matter Expert (EdTech)",
            ],
            "adjacent_functions": [
                "Publishing & Academic Presses",
                "Digital Media & Vernacular Newsrooms",
                "OTT Platforms & Literary IP Scouting",
                "Localization, Translation & EdTech",
                "Archives, Museums & Cultural Festivals",
                "Social Research NGOs & Community Documentation",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "bengali",
                    "bangla",
                    "vernacular content",
                    "regional content",
                    "editorial assistant",
                    "copy editor",
                    "proofreader",
                    "translator",
                    "localization",
                    "subtitling",
                    "transcreation",
                    "publishing trainee",
                    "literary",
                    "book editor",
                ],
                "strong_skills": [
                    "bengali",
                    "bangla",
                    "copyediting",
                    "proofreading",
                    "translation",
                    "transcreation",
                    "subtitling",
                    "dubbing",
                    "book production",
                    "typesetting",
                    "manuscript",
                    "vernacular",
                    "bilingual",
                    "regional language",
                    "ott content",
                    "script research",
                    "oral history",
                    "folklore",
                    "periodical reporting",
                    "editorial",
                ],
                "adjacent_skills": [
                    "content writing",
                    "creative writing",
                    "journalism",
                    "feature writing",
                    "qualitative research",
                    "ethnography",
                    "field survey",
                    "archiving",
                    "documentation",
                    "cultural research",
                    "curriculum content",
                    "ai data annotation",
                    "language annotation",
                    "festival coordination",
                    "storytelling",
                ],
            },
        },
        {
            "name": "Comparative Literature",
            "filter_key": "Comp_Lit",
            "drive_url": drive_url_for("Comp_Lit"),
            "curriculum_file_urls": file_urls_for("Comp_Lit"),
            "curriculum_source": "Google Drive PDF (4-Year BA Hons NEP 2020 Placement Curriculum)",
            "extracted_files": extracted_by_dept["Comp_Lit"],
            "core_skills": [
                "Inter-Literary & Cross-Cultural Textual Analysis (Global & Indian Bhasha)",
                "Publishing, Copyediting, Proofreading & Literary Journalism",
                "Multilingual Literary Translation (English, Bangla, Hindi + Tamil/Nepali/Santali/Urdu)",
                "Localization, Subtitling & Cross-Cultural Content Adaptation",
                "Ethnographic & Oral-History Field Research (Interviewing, Transcription, Survey Ethics)",
                "Area Studies (Africa, Canada, Latin America, Bangladesh) & Cultural Sustainability",
                "Digital Humanities Interface Design, Electronic Variorums (Bichitra) & Geospatial Mapping",
                "Computational Text Analysis & Digital Archiving",
                "Cross-Media Storytelling, Screenwriting & OTT Literary IP Scouting",
                "Cultural Authenticity / Sensitivity Review & Festival Programming",
            ],
            "tools_and_methods": [
                "Digital Humanities Platforms & Electronic Variorums (Bichitra)",
                "Geospatial Literary Mapping & Computational Text Analysis",
                "Multilingual Translation Glossaries & Equivalence QA",
                "Ethnographic Interviewing & Oral-History Transcription",
                "Survey Design & Field Research Ethics",
                "Copyediting & Editorial Style Assessments",
                "Screenwriting & Cross-Media Adaptation Breakdowns",
            ],
            "job_titles": [
                "Editorial Assistant / Copy Editor",
                "Junior Content Writer & Cultural Journalist",
                "Publishing & Rights Trainee",
                "Book Reviewer / Cultural Critic",
                "Junior Literary & Editorial Translator",
                "Multilingual Content Coordinator",
                "Localization & Subtitling Associate",
                "Bilingual Proofreader",
                "Digital Archive & Digital Humanities Trainee",
                "Qualitative & Ethnographic Research Assistant",
                "Oral-History & Archival Associate",
                "Script & Story Research Assistant",
                "OTT / Media Content Analyst",
                "Cultural Heritage & Sustainability Trainee",
                "Arts & Literary Festival Coordinator",
                "NGO Documentation Officer",
            ],
            "adjacent_functions": [
                "Trade & Academic Publishing Houses",
                "Translation & Multilingual Localization",
                "Digital Humanities & Cultural Archives",
                "OTT Studios & Cross-Media IP Development",
                "Arts Journalism & Cultural Foundations",
                "Sustainability & Ethnographic NGOs",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "comparative literature",
                    "editorial assistant",
                    "copy editor",
                    "literary",
                    "translator",
                    "localization",
                    "subtitling",
                    "multilingual content",
                    "digital humanities",
                    "cultural critic",
                    "book reviewer",
                    "publishing",
                    "rights trainee",
                    "arts festival",
                ],
                "strong_skills": [
                    "copyediting",
                    "proofreading",
                    "translation",
                    "localization",
                    "subtitling",
                    "digital humanities",
                    "oral history",
                    "ethnographic",
                    "multilingual",
                    "bilingual",
                    "tamil",
                    "nepali",
                    "santali",
                    "urdu",
                    "cross-cultural",
                    "screenwriting",
                    "literary analysis",
                    "cultural sustainability",
                    "manuscript evaluation",
                    "geospatial mapping",
                ],
                "adjacent_skills": [
                    "content writing",
                    "editorial",
                    "creative writing",
                    "journalism",
                    "qualitative research",
                    "fieldwork",
                    "archiving",
                    "documentation",
                    "storytelling",
                    "media analysis",
                    "research writing",
                    "content curation",
                    "brand storytelling",
                    "ai prompt",
                    "llm evaluation",
                ],
            },
        },
        {
            "name": "Economics",
            "filter_key": "Economics",
            "drive_url": drive_url_for("Economics"),
            "curriculum_file_urls": file_urls_for("Economics"),
            "curriculum_source": "Google Drive PDF (Integrated Dual Degree BA & MA CBCS 42-Course Curriculum Profile)",
            "extracted_files": extracted_by_dept["Economics"],
            "core_skills": [
                "Microeconomics, General Equilibrium, Welfare Analysis, Game Theory & Contracts",
                "Macroeconomics (Keynesian, IS-LM, OLG, RBC, Growth, Open Economy & BOP)",
                "Econometrics (Single Equation, MLE, Systems, Time-Series & Advanced Econometrics)",
                "Mathematical Economics (Calculus, Linear Algebra, Differential Equations, Linear Programming)",
                "Advanced Statistics (Probability, Statistical Inference & Quantitative Modeling)",
                "Financial Economics, Corporate Finance, Money/Financial Markets & Risk Management",
                "Operations Research, Experimental Economics & Behavioural Economics",
                "Development Economics, Impact Evaluation, Health, Education & Social Sector Economics",
                "Public Economics, Indian Economy, Fiscal Policy, Trade Policy & State/Urban Economics",
                "Resource & Environmental Economics, Industrial Economics & Law & Economics",
            ],
            "tools_and_methods": [
                "Econometric & Time-Series Modeling (STATA, R, SPSS, Python)",
                "Statistical Inference & Quantitative Data Analysis",
                "Linear Programming & Operations Research Optimization",
                "MS Excel Financial & Statistical Modeling",
                "SQL & Computer Applications for Data Analysis",
                "Data Visualization & Economic Dashboards",
                "Impact Evaluation & Empirical Policy Analysis",
                "Financial Valuation & Market Risk Analysis",
            ],
            "job_titles": [
                "Junior Economist / Economic Research Analyst",
                "Data Analyst",
                "Business Analyst",
                "Financial Research Analyst",
                "Risk & Credit Analyst",
                "Market Research Analyst",
                "Quantitative Research Associate",
                "Operations Research / Supply Chain Analyst",
                "Public Policy & Fiscal Research Associate",
                "Monitoring & Evaluation (M&E) Data Analyst",
                "Management / Strategy Consulting Analyst",
                "BFSI Management Trainee",
                "ESG & Environmental Economics Analyst",
                "Economics Subject Matter Expert (EdTech)",
            ],
            "adjacent_functions": [
                "BFSI, Investment & Risk Analytics",
                "Management Consulting & Strategy",
                "Data Analytics & Business Intelligence",
                "Economic Policy & Think Tanks",
                "Development Sector M&E & Impact Evaluation",
                "Market Research & EdTech Analytics",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "economist",
                    "economic research",
                    "data analyst",
                    "business analyst",
                    "financial analyst",
                    "financial research",
                    "risk analyst",
                    "credit analyst",
                    "quantitative analyst",
                    "market research analyst",
                    "operations research",
                    "pricing analyst",
                    "consulting analyst",
                    "policy economist",
                ],
                "strong_skills": [
                    "econometrics",
                    "economics",
                    "time series",
                    "stata",
                    "spss",
                    "statistical analysis",
                    "regression",
                    "forecasting",
                    "financial modeling",
                    "macroeconomic",
                    "microeconomic",
                    "game theory",
                    "operations research",
                    "linear programming",
                    "impact evaluation",
                    "quantitative analysis",
                    "excel",
                    "sql",
                    "python",
                    "r programming",
                    "data visualization",
                    "risk management",
                ],
                "adjacent_skills": [
                    "public policy",
                    "monitoring and evaluation",
                    "m&e",
                    "market research",
                    "data interpretation",
                    "business intelligence",
                    "power bi",
                    "tableau",
                    "esg",
                    "sustainability",
                    "survey design",
                    "research report",
                    "consulting",
                    "strategy",
                    "management trainee",
                    "analytics",
                ],
            },
        },
        {
            "name": "Education",
            "filter_key": "Education",
            "drive_url": drive_url_for("Education"),
            "curriculum_file_urls": file_urls_for("Education"),
            "curriculum_source": "Placement Brochure + JU Arts Education (B.Ed / M.Ed / BA-MA) Starter Profile",
            "extracted_files": extracted_by_dept["Education"],
            "core_skills": [
                "Teaching, Tutoring, Classroom Delivery & Learner-Centric Pedagogy",
                "Curriculum Design & Instructional Design (Bloom's Taxonomy, ADDIE)",
                "Educational Content & Learning Resource Development",
                "Assessment, Rubric & Evaluation Framework Design",
                "Educational Psychology, Child Development & Inclusive Education",
                "Socio-Emotional Learning (SEL) & Student Mentoring",
                "Educational Research Methods, Survey Design & Statistical Analysis",
                "Teacher Training, Academic Coordination & School Operations",
                "Education Policy Analysis & Foundational Literacy/Numeracy (FLN)",
                "EdTech E-Learning Storyboarding & Learning Management Systems",
            ],
            "tools_and_methods": [
                "Instructional Design & Lesson Planning Frameworks",
                "Learning Management Systems (LMS: Moodle, Google Classroom, Canvas)",
                "Assessment & Question-Bank Authoring",
                "SPSS & MS Excel for Educational Statistics",
                "Classroom Observation & Qualitative Fieldwork",
                "MS Office, Google Workspace & Canva Presentations",
                "E-Learning Authoring & Storyboarding Concepts",
            ],
            "job_titles": [
                "Instructional Designer (Junior)",
                "Curriculum Developer / Curriculum Associate",
                "EdTech Content Developer / Academic SME",
                "Academic Coordinator",
                "Teaching Fellow / Educator",
                "Learning & Development (L&D) Trainee",
                "Education Programme Associate (NGO / CSR)",
                "Assessment & Test-Prep Content Associate",
                "Training & Enablement Coordinator",
                "Education Policy Research Assistant",
                "Student Success / Academic Counsellor",
            ],
            "adjacent_functions": [
                "EdTech & E-Learning Companies",
                "K-12 Schools, Fellowships & Higher Education",
                "Corporate Learning & Development (L&D)",
                "Education NGOs, CSR & FLN Foundations",
                "Education Policy & Assessment Organisations",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "instructional designer",
                    "curriculum developer",
                    "curriculum designer",
                    "academic coordinator",
                    "education associate",
                    "education program",
                    "teaching fellow",
                    "educator",
                    "teacher",
                    "learning and development",
                    "l&d",
                    "edtech",
                    "academic counsellor",
                    "training coordinator",
                    "pedagogy",
                ],
                "strong_skills": [
                    "instructional design",
                    "curriculum development",
                    "curriculum design",
                    "pedagogy",
                    "lesson planning",
                    "e-learning",
                    "lms",
                    "assessment design",
                    "learning outcomes",
                    "teacher training",
                    "educational content",
                    "inclusive education",
                    "foundational literacy",
                    "fln",
                    "teaching",
                    "tutoring",
                    "educational research",
                    "storyboarding",
                ],
                "adjacent_skills": [
                    "subject matter expert",
                    "sme",
                    "content development",
                    "training delivery",
                    "facilitation",
                    "monitoring and evaluation",
                    "survey design",
                    "spss",
                    "ngo",
                    "csr",
                    "social impact",
                    "program coordination",
                    "public policy",
                    "research writing",
                    "stakeholder engagement",
                ],
            },
        },
        {
            "name": "English",
            "filter_key": "English",
            "drive_url": drive_url_for("English"),
            "curriculum_file_urls": file_urls_for("English"),
            "curriculum_source": "Google Drive PDF (MA English Placement & Competency Curriculum)",
            "extracted_files": extracted_by_dept["English"],
            "core_skills": [
                "Close Textual Reading, Literary Theory & Critical Interpretation",
                "Academic Research Design, Literature Reviews & Citation-Verified Argumentation",
                "Editing, Copyediting, Proofreading & Publication Research",
                "Content Writing, Creative Writing, UX Writing & Technical Documentation",
                "Translation, Transcription, Script Development & Literary Adaptation",
                "Archival & Manuscript Research, Bibliographic Cataloguing & Rare-Book Documentation",
                "Book History, Print Culture & Editorial Production",
                "Digital Humanities, Encyclopaedic Knowledge Platforms & Online Archiving",
                "Corporate Communications, PR, Media Analysis & Public Engagement",
                "English Language Training, Communication Coaching & Educational Content Development",
            ],
            "tools_and_methods": [
                "Editorial Style Guides (Chicago, APA, MLA)",
                "Copyediting & Proofreading Markup Workflows",
                "Bibliographic Cataloguing & Archival Description",
                "Manuscript Transcription & Source Verification",
                "Digital Knowledge & Encyclopaedic CMS Platforms",
                "SEO Content Writing & Script Formatting",
                "Presentation, Public Speaking & Communication Coaching",
            ],
            "job_titles": [
                "Publishing / Editorial Associate",
                "Copy Editor / Proofreader",
                "Content Writer / Creative Writer",
                "UX Writer / Technical Writer Trainee",
                "Corporate Communications / PR Associate",
                "Literary Journalist / Feature Writer",
                "Academic Research Assistant / Project Associate",
                "Educational Content Developer / English SME",
                "English Language Trainer / Communication Instructor",
                "Translator / Transcription Associate",
                "Book Production / Editorial Assistant",
                "Scriptwriter / Creative Content Developer",
                "Archivist / Manuscript Documentation Assistant",
                "Digital Humanities Research Associate",
                "Gallery / Museum Education Associate",
                "Media & Content Researcher",
                "AI Writing / LLM Content Evaluator",
            ],
            "adjacent_functions": [
                "Publishing Houses, Journals & Media",
                "Corporate Communications, PR & Brand Marketing",
                "Tech Content, UX Writing & AI Content QA",
                "EdTech, Language Training & Higher Education",
                "Archives, Museums & Cultural Institutions",
                "Consulting & Research Communications",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "content writer",
                    "copywriter",
                    "copy editor",
                    "proofreader",
                    "editorial associate",
                    "editorial assistant",
                    "technical writer",
                    "ux writer",
                    "creative writer",
                    "english trainer",
                    "communication trainer",
                    "publishing associate",
                    "feature writer",
                    "content strategist",
                ],
                "strong_skills": [
                    "copyediting",
                    "proofreading",
                    "content writing",
                    "creative writing",
                    "editorial",
                    "technical writing",
                    "ux writing",
                    "literature review",
                    "academic writing",
                    "book production",
                    "publishing",
                    "copywriting",
                    "grammar",
                    "english proficiency",
                    "archival research",
                    "digital humanities",
                    "scriptwriting",
                    "corporate communications",
                ],
                "adjacent_skills": [
                    "seo",
                    "blog writing",
                    "research writing",
                    "documentation",
                    "storytelling",
                    "public relations",
                    "pr",
                    "translation",
                    "transcription",
                    "curriculum development",
                    "instructional design",
                    "prompt engineering",
                    "llm evaluation",
                    "ai trainer",
                    "museum education",
                    "knowledge management",
                    "communication skills",
                ],
            },
        },
        {
            "name": "Film Studies",
            "filter_key": "Film_Studies",
            "drive_url": drive_url_for("Film_Studies"),
            "curriculum_file_urls": file_urls_for("Film_Studies"),
            "curriculum_source": "Placement Brochure (Pages 07-08) + JU Film Studies Starter Profile",
            "extracted_files": extracted_by_dept["Film_Studies"],
            "core_skills": [
                "Scriptwriting, Screenwriting & Narrative Breakdown",
                "Film Curation, Film Festival Programming & Cultural Curation",
                "Video & Audio Editing, VFX & Multimedia Production",
                "Floor & Stage Management & Studio Production Coordination",
                "Casting Direction & Talent Coordination",
                "OTT, Television & Digital Media Content Analysis",
                "Documentary Research, Visual Storytelling & Archival Sourcing",
                "Film Criticism, Visual Culture & Cultural Journalism",
                "Graphic & Visual Design & Social Media Video Campaigns",
                "Audiovisual Archiving, Preservation & Metadata Documentation",
            ],
            "tools_and_methods": [
                "Screenwriting & Storyboard Breakdown Formats",
                "Non-Linear Video/Audio Editing (Premiere Pro, DaVinci Resolve, Audition concepts)",
                "VFX & Motion Graphics Production Pipelines",
                "Canva & Visual Graphic Design Tools",
                "Production Call-Sheets, Floor & Stage Management",
                "Film Festival Programming & Curatorial Dossiers",
                "Audiovisual Archival Cataloguing & Media Research",
            ],
            "job_titles": [
                "Scriptwriter / Screenwriter Trainee",
                "Script & Story Research Assistant",
                "Video Editor / Multimedia Producer",
                "Production Coordinator / Assistant Director Trainee",
                "Film Curator / Festival Programming Associate",
                "Casting Assistant / Talent Coordinator",
                "OTT Content Analyst / Acquisition Trainee",
                "Documentary Researcher",
                "Post-Production Coordinator",
                "Creative Producer Trainee",
                "Film & Culture Journalist / Critic",
                "Visual Content & Social Media Executive",
                "Film Archive & Media Preservation Assistant",
            ],
            "adjacent_functions": [
                "Film Studios, Production Houses & OTT Platforms",
                "Advertising, Brand Video & Digital Agencies",
                "Film Festivals, Cultural Spaces & Galleries",
                "Documentary & Broadcast Media",
                "Audiovisual Archives & Media Libraries",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "scriptwriter",
                    "screenwriter",
                    "video editor",
                    "film",
                    "production coordinator",
                    "assistant director",
                    "casting",
                    "multimedia producer",
                    "ott content",
                    "creative producer",
                    "post production",
                    "vfx",
                    "documentary researcher",
                    "festival coordinator",
                    "motion graphics",
                ],
                "strong_skills": [
                    "scriptwriting",
                    "screenwriting",
                    "video editing",
                    "audio editing",
                    "vfx",
                    "premiere pro",
                    "after effects",
                    "davinci resolve",
                    "final cut",
                    "film curation",
                    "festival programming",
                    "casting direction",
                    "stage management",
                    "storyboard",
                    "ott",
                    "documentary",
                    "cinematography",
                    "multimedia production",
                    "visual storytelling",
                ],
                "adjacent_skills": [
                    "social media",
                    "reels",
                    "youtube",
                    "content creation",
                    "graphic design",
                    "canva",
                    "creative writing",
                    "media analysis",
                    "cultural journalism",
                    "archiving",
                    "subtitling",
                    "event management",
                    "brand storytelling",
                    "podcast",
                ],
            },
        },
        {
            "name": "History",
            "filter_key": "History",
            "drive_url": drive_url_for("History"),
            "curriculum_file_urls": file_urls_for("History"),
            "curriculum_source": "Google Drive PDFs (4-Year UG NEP 2020 & MA History Placement Curricula)",
            "extracted_files": extracted_by_dept["History"],
            "core_skills": [
                "Primary-Source & Archival Research (Literary, Epigraphic, Numismatic, Archaeological, Colonial)",
                "Historiography & Critical Source Verification (Annales, Marxist, Subaltern, Postcolonial)",
                "Governance, Constitutional, Postcolonial Politics & Border/Citizenship Analysis",
                "Socio-Economic, Caste, Gender, Public Health & Environmental/Climate History",
                "Global Affairs & International Political Economy Context (UNO, Cold War, IMF, World Bank)",
                "Fact-Checking, Research Editing & Long-Form Analytical Writing",
                "Humanities & Social-Science Textbook / EdTech Content Development",
                "Material Culture, Art/Architecture, Numismatics & Museum Curatorial Documentation",
                "Heritage Conservation, Public History Outreach & Heritage Tourism Curation",
                "Documentary Background Research & Film-as-Historical-Source Analysis",
            ],
            "tools_and_methods": [
                "Archival Finding Aids & Manuscript Digitisation Workflows",
                "Primary-Source Evaluation & Fact-Checking Verification",
                "Annotated Bibliographies & Historiographical Reviews",
                "Epigraphic, Numismatic & Museum Artifact Cataloguing",
                "Policy Context Briefs & Thematic Historical Dossiers",
                "Field-Study & Heritage Walk Documentation",
                "MS Office & Historical Research Databases",
            ],
            "job_titles": [
                "Archival Research Associate / Intern",
                "Historical Researcher (Publishing / Media / Documentary)",
                "Qualitative Research Analyst",
                "Public Policy Research Assistant",
                "Development Sector Analyst (NGO / Think Tank)",
                "ESG & Environmental Research Associate",
                "Social Impact Research Trainee",
                "Fact-Checker / Research Editor",
                "Editorial Assistant (Academic / Trade)",
                "Content Writer / Humanities SME (EdTech)",
                "Cultural / Features Journalist",
                "Museum / Curatorial Trainee",
                "Numismatics / Antiquities Research Assistant",
                "Heritage Documentation / Tourism Coordinator",
                "Manuscript / Records Digitisation Assistant",
            ],
            "adjacent_functions": [
                "Museums, Archives & Heritage Organisations",
                "Think Tanks, NGOs & Public Policy Institutes",
                "Academic Publishing, Fact-Checking & EdTech",
                "Documentary, Journalism & Cultural Platforms",
                "ESG Research & Qualitative Consulting",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "historian",
                    "historical researcher",
                    "archivist",
                    "archival research",
                    "museum",
                    "curatorial",
                    "heritage",
                    "fact checker",
                    "fact-checker",
                    "research editor",
                    "documentary researcher",
                    "numismatics",
                    "history sme",
                    "humanities sme",
                ],
                "strong_skills": [
                    "archival research",
                    "primary source",
                    "historiography",
                    "fact-checking",
                    "fact checking",
                    "museum",
                    "heritage",
                    "curation",
                    "epigraphy",
                    "numismatics",
                    "manuscript",
                    "digitisation",
                    "digitization",
                    "public policy",
                    "constitutional",
                    "qualitative research",
                    "background research",
                    "literature review",
                    "annotated bibliography",
                ],
                "adjacent_skills": [
                    "policy research",
                    "think tank",
                    "editorial",
                    "proofreading",
                    "content writing",
                    "edtech",
                    "curriculum",
                    "ngo",
                    "social impact",
                    "esg",
                    "environmental policy",
                    "journalism",
                    "feature writing",
                    "report writing",
                    "documentation",
                    "knowledge management",
                ],
            },
        },
        {
            "name": "International Relations",
            "filter_key": "IR",
            "drive_url": drive_url_for("IR"),
            "curriculum_file_urls": file_urls_for("IR"),
            "curriculum_source": "Google Drive PDF (BA Hons UG4 & MA PG2 IR Placement Curriculum 2026-27, n=48 Cohort)",
            "extracted_files": extracted_by_dept["IR"],
            "core_skills": [
                "Geopolitics, Foreign Policy, Strategic & Security Studies & International Law",
                "OSINT Threat Intelligence, Country Risk Analysis & Corporate Due Diligence",
                "GIS & Geopolitical Mapping",
                "Public Policy Research, Legislative Analysis, International Political Economy (IPE)",
                "Political Consulting, Campaign Research & Constituency Analysis",
                "Monitoring & Evaluation (M&E), CSR Frameworks, ESG Advisory & Multilateral/UN Programmes",
                "Empirical Qualitative & Quantitative Research, Survey Design, Fieldwork & FGDs",
                "Statistical Data Analysis & Visualisation (SPSS, R, Excel, KoBoToolbox, LaTeX)",
                "Journalism, Political Commentary, SEO/Copywriting, PR & Multilingual Comms (Eng/Hin/Ben + Fr/Nep/Jp/De/Sa)",
                "Large-Scale Project/Event Operations, Stakeholder Negotiation, HR & SEL Facilitation",
            ],
            "tools_and_methods": [
                "OSINT & Geopolitical Risk Frameworks",
                "GIS & Geopolitical Mapping",
                "KoBoToolbox Digital Survey Capture & FGD Moderation",
                "SPSS, R, MS Excel & LaTeX",
                "Monitoring & Evaluation (M&E) & ESG Frameworks",
                "Canva, Graphic/Video Editing & HTML/Web Basics",
                "MS Office, Google Workspace & SEO/PR Campaigns",
                "Multilingual Proficiency (English, Hindi, Bengali + French, Nepali, Japanese, German, Sanskrit)",
            ],
            "job_titles": [
                "Political / Geopolitical Risk Analyst",
                "Foreign Policy & Strategic Affairs Researcher",
                "Security / OSINT Analyst",
                "Public Policy / Legislative Research Associate",
                "Think Tank Research Associate",
                "Political Consulting & Campaign Research Associate",
                "Monitoring & Evaluation (M&E) Associate",
                "NGO / International Development Programme Associate",
                "ESG & Corporate Due Diligence Analyst",
                "Research Data Analyst / Market Research Analyst",
                "Business Analyst",
                "Journalist / Political Correspondent",
                "Public Relations & Corporate Comms Executive",
                "Project Coordinator / Programme Associate",
                "CSR Executive / Associate",
                "HR Associate / Administrative Operations Executive",
            ],
            "adjacent_functions": [
                "Think Tanks, Strategic & Foreign Policy Institutes",
                "Geopolitical Risk, Security & ESG Advisory",
                "Public Policy, Legislative & Political Consulting",
                "UN, Multilateral Agencies, NGOs & CSR",
                "Market Research, Data & Business Consulting",
                "Journalism, PR, Digital Strategy & Operations",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "geopolitical",
                    "policy analyst",
                    "policy research",
                    "public policy",
                    "international relations",
                    "foreign policy",
                    "osint",
                    "political analyst",
                    "political consultant",
                    "legislative research",
                    "think tank",
                    "risk intelligence",
                    "due diligence",
                    "monitoring and evaluation",
                    "programme associate",
                    "program associate",
                ],
                "strong_skills": [
                    "public policy",
                    "geopolitics",
                    "foreign policy",
                    "osint",
                    "gis",
                    "monitoring and evaluation",
                    "m&e",
                    "kobotoolbox",
                    "spss",
                    "international law",
                    "security analysis",
                    "due diligence",
                    "esg",
                    "csr",
                    "legislative",
                    "political risk",
                    "focus group",
                    "survey design",
                    "policy brief",
                    "latex",
                ],
                "adjacent_skills": [
                    "research analyst",
                    "market research",
                    "business analyst",
                    "data analysis",
                    "public relations",
                    "corporate communications",
                    "journalism",
                    "seo",
                    "copywriting",
                    "project coordination",
                    "stakeholder engagement",
                    "event management",
                    "ngo",
                    "development sector",
                    "hr",
                    "french",
                    "german",
                    "japanese",
                ],
            },
        },
        {
            "name": "Journalism & Mass Communication",
            "filter_key": "Journalism_MC",
            "drive_url": drive_url_for("Journalism_MC"),
            "curriculum_file_urls": file_urls_for("Journalism_MC"),
            "curriculum_source": "Placement Brochure (DACEE Mass Comm, Pages 05, 07-09) + Starter Profile",
            "extracted_files": extracted_by_dept["Journalism_MC"],
            "core_skills": [
                "Print, Digital & Broadcast Journalism, Beat Reporting & Interviewing",
                "News Desk Sub-Editing, Copyediting, Proofreading & Feature Writing",
                "Public Relations (PR), Media Relations & Press Release Writing",
                "Corporate Communications, Internal Comms & Reputation Management",
                "SEO, Social Media Strategy, Community Management & Digital Marketing",
                "Brand Storytelling, Advertising Copywriting & Campaign Execution",
                "Fact-Checking, OSINT & Digital News Verification",
                "Multimedia Journalism (Video, Audio, Podcast & Photojournalism)",
                "Media Monitoring, Audience Analytics & Campaign Reporting",
                "Graphic/Visual Design & Stakeholder Outreach",
            ],
            "tools_and_methods": [
                "Newsroom CMS (WordPress / Digital Publishing)",
                "SEO & Social Media Analytics (GA4, Meta/LinkedIn Insights)",
                "PR Media Lists, Press Kits & Media Monitoring",
                "Fact-Checking & OSINT Verification Tools",
                "Video/Audio Editing & Podcast Production Basics",
                "Canva & Visual Social Design Tools",
                "AP/Editorial Style Guides & MS Office",
            ],
            "job_titles": [
                "Junior Journalist / Reporter / Correspondent",
                "Sub-Editor / News Desk Associate",
                "Public Relations (PR) Executive / Account Executive",
                "Corporate Communications Associate",
                "Social Media Executive / Community Manager",
                "Digital Marketing & Content Executive",
                "Copywriter / Brand Content Writer",
                "Fact-Checker / Verification Journalist",
                "Media Monitoring & Media Analyst",
                "Multimedia Producer / Podcast Associate",
                "Internal Communications Executive",
            ],
            "adjacent_functions": [
                "Newsrooms, Digital Portals & Broadcast Networks",
                "PR Agencies & Corporate Communications Teams",
                "Advertising, Social Media & Digital Marketing",
                "NGO / Think Tank Advocacy & Communications",
                "OTT, Podcasts & Brand Publishing",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "journalist",
                    "reporter",
                    "correspondent",
                    "sub-editor",
                    "sub editor",
                    "public relations",
                    "pr executive",
                    "corporate communications",
                    "communications associate",
                    "social media",
                    "community manager",
                    "media analyst",
                    "fact checker",
                    "broadcast",
                    "news desk",
                    "brand communications",
                ],
                "strong_skills": [
                    "journalism",
                    "reporting",
                    "press release",
                    "media relations",
                    "public relations",
                    "corporate communications",
                    "social media",
                    "seo",
                    "digital marketing",
                    "fact-checking",
                    "osint",
                    "copywriting",
                    "sub-editing",
                    "broadcast",
                    "podcast",
                    "multimedia",
                    "newsroom",
                    "crisis communications",
                    "brand storytelling",
                ],
                "adjacent_skills": [
                    "content writing",
                    "copyediting",
                    "proofreading",
                    "editorial",
                    "canva",
                    "video editing",
                    "campaign management",
                    "marketing",
                    "stakeholder communication",
                    "media analysis",
                    "event management",
                    "scriptwriting",
                    "research writing",
                ],
            },
        },
        {
            "name": "Library & Information Science",
            "filter_key": "Lib_Info_Sci",
            "drive_url": drive_url_for("Lib_Info_Sci"),
            "curriculum_file_urls": file_urls_for("Lib_Info_Sci"),
            "curriculum_source": "Google Drive PDF (BLIS Placement & Competency Curriculum + MLISc/DL Alignment)",
            "extracted_files": extracted_by_dept["Lib_Info_Sci"],
            "core_skills": [
                "Knowledge Organization, Classification & Facet Analysis (DDC 23rd Ed., Colon Classification)",
                "Bibliographic Cataloguing (CCC 5th Ed., AACR2R, MARC 21, Cutter-Sanborn Author Tables)",
                "OPAC / Web-OPAC Maintenance, Union Catalogues & Cooperative Cataloguing",
                "Taxonomy Design, Subject Indexing & Metadata Tagging",
                "Information Retrieval, Current Awareness Service (CAS) & Selective Dissemination of Information (SDI)",
                "Reference Services, Literature Searching & APA Bibliographic Compilation",
                "Digital Libraries, Institutional Repositories & Electronic Resource Management",
                "Corporate Knowledge Management (KM), Digital Asset Management (DAM) & Records Governance",
                "Relational Database Design (MS Access) & Library Automation Workflows",
                "Rare Manuscript Preservation, Conservation, Digitization & Archival Finding Aids",
            ],
            "tools_and_methods": [
                "DDC 23rd Edition & Colon Classification",
                "CCC 5th Edition, AACR2R & MARC 21 Metadata Standards",
                "OPAC / Web-OPAC & Library Management Systems (Koha / DSpace concepts)",
                "MS Access Relational Databases & MS Excel Trackers",
                "APA 6th Bibliographic & Citation Standards",
                "Digital Repository, DAM & Taxonomy Schemas",
                "Manuscript Preservation & Digitization Checklists",
                "ISBN / CIP Publishing Metadata Workflows",
            ],
            "job_titles": [
                "Library Trainee / Library Assistant / Junior Librarian",
                "Cataloguer / Metadata Associate",
                "Taxonomy & Metadata Specialist",
                "Knowledge Management (KM) Trainee / Associate",
                "Information Research Analyst",
                "Digital Library Assistant / Repository Coordinator",
                "Electronic Resources Executive",
                "Digital Asset Management (DAM) Coordinator",
                "Records Management & Documentation Executive",
                "Technical Processing Assistant / Junior Documentalist",
                "Reference Section Assistant / Research Support Executive",
                "Archival & Documentation Assistant",
                "Manuscript Preservation Trainee",
                "Museum / Heritage Library Assistant",
                "Publishing Metadata & Indexing Associate",
            ],
            "adjacent_functions": [
                "University, School & Public Libraries",
                "R&D Centres (CSIR, DRDO/DESIDOC, ICSSR) & Special Libraries",
                "Corporate Knowledge Centres, Consulting & Legal KM",
                "Archives, Museums & Digitization Projects",
                "Publishing Metadata, Indexing & DAM Teams",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "librarian",
                    "library assistant",
                    "library trainee",
                    "cataloguer",
                    "cataloger",
                    "metadata",
                    "taxonomy",
                    "knowledge management",
                    "archivist",
                    "documentalist",
                    "records management",
                    "digital asset",
                    "repository coordinator",
                    "information specialist",
                    "electronic resources",
                ],
                "strong_skills": [
                    "cataloguing",
                    "cataloging",
                    "classification",
                    "metadata",
                    "taxonomy",
                    "ddc",
                    "dewey decimal",
                    "marc 21",
                    "aacr2",
                    "opac",
                    "koha",
                    "dspace",
                    "knowledge management",
                    "digital library",
                    "digital repository",
                    "records management",
                    "digital asset management",
                    "information retrieval",
                    "ms access",
                    "archival preservation",
                    "digitization",
                    "indexing",
                ],
                "adjacent_skills": [
                    "database management",
                    "sql",
                    "excel",
                    "documentation",
                    "research support",
                    "literature search",
                    "bibliography",
                    "publishing",
                    "isbn",
                    "archiving",
                    "content tagging",
                    "data curation",
                    "ontology",
                    "information architecture",
                ],
            },
        },
        {
            "name": "Linguistics",
            "filter_key": "Linguistics",
            "drive_url": drive_url_for("Linguistics"),
            "curriculum_file_urls": file_urls_for("Linguistics"),
            "curriculum_source": "Google Drive PDF (MA in Linguistics Placement & Competency Curriculum, SLL)",
            "extracted_files": extracted_by_dept["Linguistics"],
            "core_skills": [
                "Computational Linguistics (CFG, HPSG, TAG Parsing, POS Tagging, Morphology/Syntax, Regex)",
                "Speech & Language Technology (ASR, TTS, IPA Transcription, Acoustic/Prosodic Modeling)",
                "Indian Language NLP / LLM Corpus Creation, Annotation & AI Prompt / Linguistic QA",
                "Field Linguistics Documentation, Informant Elicitation & Endangered-Language Archiving",
                "Lexicography, Monolingual/Bilingual Dictionary & WordNet Database Construction",
                "Technical, Literary & Media Translation, Machine-Aided Translation & Subtitling QA",
                "Pragmatics, Conversational & Critical Discourse Analysis, Semiotics & Stylistics",
                "Sociolinguistics, Multilingual Language Policy & L1/L2 Language Pedagogy/Assessment",
                "Psycholinguistics, Neurolinguistics (Aphasia, Dyslexia) & Forensic Discourse/Speaker Profiling",
                "Statistical Text Coding, Sentiment Analysis & Persuasive Client Communication",
            ],
            "tools_and_methods": [
                "IPA Phonetic & Phonemic Transcription",
                "Spectrographic Acoustic Analysis (Formants, Duration, Prosody / Praat concepts)",
                "Regular Expressions (Regex) & Syntactic/Morphological Parsing",
                "ASR / TTS Phonetic Annotation & Grapheme-to-Phoneme Rules",
                "LLM Evaluation, Prompt Engineering & Linguistic QA Guidelines",
                "WordNet & Lexicographic Database Construction",
                "CAT / Machine-Aided Translation & Subtitling QA Tools",
                "Fieldwork Audio-Text Archiving & Statistical Sentiment Coding",
            ],
            "job_titles": [
                "Junior Computational Linguist",
                "NLP / LLM Language Data Analyst",
                "Speech & Phonetics Annotation Specialist",
                "AI Prompt & Linguistic QA Reviewer",
                "AI Data Trainer / RLHF Linguist",
                "Localization & Translation Specialist",
                "Media & Subtitling Linguistic Reviewer",
                "Lexicography & Terminology Associate",
                "Field Linguistics Research Assistant",
                "Language Archiving & Corpus Coordinator",
                "Editorial & Copy-Editing Associate",
                "Language Education & EdTech Curriculum Developer",
                "Forensic Transcription & Text Analyst",
                "Sentiment / Text Data Analyst",
                "Public Policy & Language Research Assistant",
                "Communication & Psycholinguistic Research Trainee",
            ],
            "adjacent_functions": [
                "AI, Speech Tech (ASR/TTS) & NLP Product Companies",
                "LLM Evaluation, RLHF & Prompt Engineering Teams",
                "Localization, Translation & Lexicography Firms",
                "EdTech & Language Assessment Organisations",
                "Forensic, Clinical & Language-Policy Research",
                "Market Research, Sentiment Analytics & Technical Writing",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "linguist",
                    "computational linguist",
                    "language data",
                    "nlp analyst",
                    "speech annotation",
                    "phonetics",
                    "ai prompt",
                    "prompt engineer",
                    "llm evaluator",
                    "ai trainer",
                    "data annotator",
                    "localization specialist",
                    "lexicographer",
                    "terminology",
                    "transcription",
                    "corpus",
                ],
                "strong_skills": [
                    "computational linguistics",
                    "linguistics",
                    "nlp",
                    "natural language processing",
                    "asr",
                    "tts",
                    "speech recognition",
                    "phonetics",
                    "ipa",
                    "pos tagging",
                    "corpus annotation",
                    "data annotation",
                    "prompt engineering",
                    "rlhf",
                    "llm",
                    "lexicography",
                    "regex",
                    "discourse analysis",
                    "localization",
                    "translation",
                    "subtitling",
                    "sentiment analysis",
                    "taxonomy",
                ],
                "adjacent_skills": [
                    "copyediting",
                    "proofreading",
                    "technical writing",
                    "ux writing",
                    "language pedagogy",
                    "curriculum",
                    "edtech",
                    "bilingual",
                    "multilingual",
                    "qualitative research",
                    "statistical analysis",
                    "survey design",
                    "python",
                    "text mining",
                    "ontology",
                    "forensic",
                ],
            },
        },
        {
            "name": "Philosophy",
            "filter_key": "Philosophy",
            "drive_url": drive_url_for("Philosophy"),
            "curriculum_file_urls": file_urls_for("Philosophy"),
            "curriculum_source": "Placement Brochure + JU Philosophy Starter Profile",
            "extracted_files": extracted_by_dept["Philosophy"],
            "core_skills": [
                "Formal Symbolic Logic, Deductive/Inductive Reasoning & Argument Mapping",
                "Applied & Normative Ethics (AI Ethics, Business Ethics, Bioethics, Environmental Ethics)",
                "AI Safety, Algorithmic Fairness, Responsible AI Governance & LLM Reasoning Evaluation",
                "Philosophy of Language & Mind (Semantic Precision & Conceptual Modeling)",
                "Public Policy, Constitutional Ethics & Regulatory/Governance Analysis",
                "ESG, Corporate Governance & Ethics/Compliance Review",
                "Critical & Analytical Problem Solving for Consulting & Strategy",
                "Technical, Editorial, Persuasive & Academic Writing",
                "Debate, Structured Argumentation & Stakeholder Negotiation",
                "Critical-Thinking & Humanities Curriculum Development",
            ],
            "tools_and_methods": [
                "Formal Logic & Structured Argumentation Frameworks",
                "AI Ethics, Fairness & Risk-Assessment Rubrics",
                "LLM Reasoning Evaluation & Prompt Rubric Design",
                "Policy, Legal & Regulatory Text Analysis",
                "ESG & Governance Compliance Checklists",
                "Literature Synthesis, Citation & Copyediting Tools",
            ],
            "job_titles": [
                "AI Ethics & Responsible AI Analyst (Junior)",
                "AI Reasoning / RLHF Prompt Evaluator",
                "Policy & Governance Research Associate",
                "ESG & Sustainability Ethics Analyst",
                "Ethics, Risk & Compliance Trainee",
                "Management / Strategy Consulting Analyst",
                "Technical Writer / Editorial Associate",
                "Content Strategist / Copy Editor",
                "Legal Research / Paralegal Trainee",
                "Think Tank Research Assistant",
                "Critical Thinking & Humanities SME (EdTech)",
                "Corporate Communications Associate",
            ],
            "adjacent_functions": [
                "AI Safety, Prompt Engineering & LLM Reasoning QA",
                "Public Policy, Governance & Think Tanks",
                "ESG, Risk & Corporate Ethics/Compliance",
                "Consulting, Legal Research & Strategy",
                "Publishing, Technical Writing & EdTech",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "ai ethics",
                    "responsible ai",
                    "ethics analyst",
                    "governance analyst",
                    "compliance trainee",
                    "prompt evaluator",
                    "ai reasoning",
                    "rlhf",
                    "policy research",
                    "esg analyst",
                    "paralegal",
                    "legal research",
                    "technical writer",
                    "philosophy",
                ],
                "strong_skills": [
                    "ai ethics",
                    "responsible ai",
                    "formal logic",
                    "critical reasoning",
                    "ethics",
                    "governance",
                    "compliance",
                    "argumentation",
                    "policy analysis",
                    "esg",
                    "prompt engineering",
                    "llm evaluation",
                    "rlhf",
                    "critical thinking",
                    "regulatory analysis",
                    "legal research",
                    "technical writing",
                ],
                "adjacent_skills": [
                    "research writing",
                    "editorial",
                    "copyediting",
                    "proofreading",
                    "content strategy",
                    "consulting",
                    "problem solving",
                    "debate",
                    "stakeholder engagement",
                    "public policy",
                    "think tank",
                    "corporate communications",
                    "curriculum",
                    "ontology",
                    "knowledge representation",
                ],
            },
        },
        {
            "name": "Physical Education & Sports Science",
            "filter_key": "Phys_Ed",
            "drive_url": drive_url_for("Phys_Ed"),
            "curriculum_file_urls": file_urls_for("Phys_Ed"),
            "curriculum_source": "Placement Brochure + User-Provided B.P.Ed. & M.P.Ed. Competencies",
            "extracted_files": extracted_by_dept["Phys_Ed"],
            "core_skills": [
                "Basic teaching skills (Physical Education instruction, motor-skill & youth athletics delivery)",
                "Advanced pedagogical skills (PE curriculum design, physical literacy & inclusive sports education)",
                "Fundamental coaching; Advanced coaching and performance (conditioning, tactical training & performance optimization)",
                "Basic sports administration; Strategic sports management (leagues, venues, governance & institutional athletics)",
                "Research design and statistical analysis (empirical sports-science research, SPSS/Excel & performance analytics)",
                "Sports Event, Tournament & Facility Operations Management",
                "Corporate Fitness, Health & Wellness Program Coordination",
                "Sports Analytics, Biomechanics & Athlete Performance Tracking",
                "Sports-for-Development Community & NGO Youth Programmes",
                "Sports Marketing, Sponsorship Coordination & Sports Content",
            ],
            "tools_and_methods": [
                "Research Design & Statistical Analysis (SPSS, MS Excel, Data Visualisation)",
                "Athlete Performance Tracking & Fitness Assessment Protocols",
                "Coaching Periodization & Training Plan Logs",
                "Tournament Scheduling & Sports Event Operations SOPs",
                "PE Curriculum & Pedagogical Lesson Planning",
                "Facility, Equipment & Institutional Athletics Administration",
            ],
            "job_titles": [
                "Physical Education (PE) Teacher / Instructor",
                "Sports Coach / Assistant Coach",
                "Athletic Performance & Conditioning Coordinator",
                "Sports Management Trainee / Executive",
                "Sports Operations & Event Coordinator",
                "Tournament / League Operations Associate",
                "Sports Analytics & Performance Research Assistant",
                "Corporate Fitness & Wellness Coordinator",
                "Health Club / Sports Facility Operations Executive",
                "School / University Athletics Administrator",
                "Sports-for-Development Programme Associate (NGO / CSR)",
                "Sports Marketing & Sponsorship Executive",
                "Sports Media & Content Analyst",
            ],
            "adjacent_functions": [
                "Schools, Universities & Sports Academies",
                "Sports Franchises, Leagues & Event Management",
                "Sports Analytics & Athlete Performance Tech",
                "Corporate Wellness, Fitness & Preventive Health",
                "Sports-for-Development NGOs & CSR Foundations",
                "Sports Marketing, Retail & Media",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "physical education",
                    "pe teacher",
                    "sports coach",
                    "athletic coach",
                    "sports management",
                    "sports operations",
                    "sports coordinator",
                    "sports analyst",
                    "sports analytics",
                    "fitness coach",
                    "wellness coordinator",
                    "strength and conditioning",
                    "tournament",
                    "athletics",
                    "sports executive",
                    "sports marketing",
                ],
                "strong_skills": [
                    "physical education",
                    "basic teaching skills",
                    "advanced pedagogical skills",
                    "fundamental coaching",
                    "advanced coaching",
                    "coaching and performance",
                    "sports administration",
                    "strategic sports management",
                    "sports management",
                    "sports science",
                    "sports analytics",
                    "athletic coaching",
                    "fitness",
                    "wellness",
                    "tournament",
                    "sports event",
                    "conditioning",
                    "kinesiology",
                    "biomechanics",
                    "research design",
                    "statistical analysis",
                ],
                "adjacent_skills": [
                    "pedagogy",
                    "teaching",
                    "curriculum",
                    "spss",
                    "excel",
                    "data analysis",
                    "event management",
                    "operations",
                    "program coordination",
                    "youth development",
                    "ngo",
                    "csr",
                    "team leadership",
                    "health",
                    "training",
                ],
            },
        },
        {
            "name": "Sanskrit",
            "filter_key": "Sanskrit",
            "drive_url": drive_url_for("Sanskrit"),
            "curriculum_file_urls": file_urls_for("Sanskrit"),
            "curriculum_source": "Google Drive PDFs (4-Year BA Hons NEP 2020 & MA Sanskrit Placement Curricula)",
            "extracted_files": extracted_by_dept["Sanskrit"],
            "core_skills": [
                "Epigraphy, Palaeography & Manuscriptology (Brāhmī, Kharoṣṭī, Śāradā, Siddhamātṛkā, Gauḍī & Mediaeval Bengali)",
                "Manuscript Conservation, Collation, Text-Critical Editing & Estampage Transcription",
                "Pāṇinian Generative Grammar & Rule-Based Morphological/Syntactic Parsing (Siddhāntakaumudī, Kāraka, Samāsa)",
                "Navya-Nyāya Formal Logic & Semantic Ontology Modeling (Śābdabodha) for AI / Indic NLP",
                "Indo-European Historical Linguistics, Vedic Phonetics (Prātiśākhya) & Prakrit Studies",
                "Trilingual Translation & Orthographic/Diacritical Standardization (Sanskrit, Bengali, English; Devanāgarī & IAST)",
                "Academic Copyediting, Proofreading & Critical Edition Publishing",
                "Classical Poetics, Aesthetics, Dramaturgy & Cultural Criticism",
                "Arthaśāstra, Dharmaśāstra & Nīti Governance, Legal-History & Indian Knowledge Systems (IKS)",
                "Ayurvedic Wellness/Ecological Surveys, Seminar/Festival Coordination & Sanskrit Pedagogy",
            ],
            "tools_and_methods": [
                "Epigraphic Script Decipherment & Estampage Transcription",
                "Devanāgarī & Roman/IAST Diacritical Standardization",
                "Pāṇinian Morphological Derivation (Prakriyā) & Formal Grammar Parsing",
                "Navya-Nyāya Semantic Ontology & Knowledge Annotation",
                "Text-Critical Collation & MLA Bibliographic Referencing",
                "Historical Geography & Heritage GIS Mapping",
                "Indic Corpus Annotation & Lexicography",
                "Cultural Event, Debate & Seminar Management",
            ],
            "job_titles": [
                "Computational Linguistics / Indic NLP Analyst",
                "Formal Logic & AI Knowledge Annotator",
                "Linguistic Data Specialist (Indic Languages)",
                "Sanskrit Lexicography Associate",
                "Epigraphy & Archival Research Associate",
                "Manuscript & Museum Documentation Assistant",
                "Heritage & Historical GIS Trainee",
                "Digitisation & Cataloguing Associate",
                "Sanskrit–English/Bengali Translator",
                "Assistant Editor / Academic Copy Editor",
                "Proofreader & Publishing Coordinator",
                "EdTech & Indian Knowledge Systems (IKS) Content Developer",
                "Policy, Legal-History & Heritage Documentation Officer",
                "Cultural & Event Coordinator",
                "Wellness & Heritage Programme Associate",
                "Sanskrit Teacher / Foundation Teaching Trainee",
            ],
            "adjacent_functions": [
                "Indic Language Tech, AI/NLP & Knowledge Graphs",
                "Archives, Museums, Epigraphy & Heritage Bodies",
                "Academic & Indological Publishing Houses",
                "EdTech, Indian Knowledge Systems (IKS) & Schools",
                "Translation, Lexicography & Cultural Festivals",
                "Wellness, Governance & Humanities Research",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "sanskrit",
                    "indology",
                    "indian knowledge systems",
                    "iks",
                    "epigraphy",
                    "palaeography",
                    "manuscript",
                    "indic nlp",
                    "knowledge annotator",
                    "lexicography",
                    "heritage research",
                    "archival",
                    "translator",
                    "academic editor",
                ],
                "strong_skills": [
                    "sanskrit",
                    "indology",
                    "epigraphy",
                    "palaeography",
                    "manuscript",
                    "brahmi",
                    "devanagari",
                    "paninian",
                    "morphology",
                    "indic nlp",
                    "ontology",
                    "formal logic",
                    "translation",
                    "diacritical",
                    "indian knowledge systems",
                    "iks",
                    "critical edition",
                    "lexicography",
                    "cataloguing",
                    "digitisation",
                ],
                "adjacent_skills": [
                    "computational linguistics",
                    "ai annotation",
                    "data annotation",
                    "proofreading",
                    "copyediting",
                    "editorial",
                    "archiving",
                    "museum",
                    "heritage",
                    "teaching",
                    "curriculum",
                    "edtech",
                    "event coordination",
                    "wellness",
                    "policy research",
                    "research writing",
                ],
            },
        },
        {
            "name": "Sociology",
            "filter_key": "Sociology",
            "drive_url": drive_url_for("Sociology"),
            "curriculum_file_urls": file_urls_for("Sociology"),
            "curriculum_source": "Google Drive PDFs (4-Year BA Hons & MA Sociology Placement Curricula)",
            "extracted_files": extracted_by_dept["Sociology"],
            "core_skills": [
                "Qualitative & Quantitative Social Research Design, Ethics & Triangulation",
                "Survey Design, Sampling, Questionnaires, Interviewing, Ethnography & Fieldwork",
                "Descriptive & Social Statistics, Qualitative Coding & Thematic Analysis",
                "Indian Society, Social Stratification (Caste, Class, Gender, Marginalized Communities & Inclusion)",
                "Development Studies, Urban Society, Environment, Health & Globalization",
                "Applied Sociology: Programme Evaluation, Needs Assessment & Social Impact Assessment (SIA)",
                "Social Indicators, Action Research & Monitoring & Evaluation (M&E)",
                "Organisations, Work, Professions & Human Resource Development (HR / People Ops)",
                "Visual Culture, Technology, Information Society & Consumer/User Behaviour Inquiry",
                "Policy Summaries, Community Profiles & CSR / NGO Documentation",
            ],
            "tools_and_methods": [
                "Survey & Questionnaire Design & Sampling Plans",
                "Social Statistics & Descriptive Data Analysis (SPSS, MS Excel, Charts)",
                "Ethnographic Fieldwork, Participant Observation & FGD Moderation",
                "Qualitative Coding & Thematic Synthesis",
                "Needs Assessment & Social Impact Assessment (SIA) Frameworks",
                "Monitoring & Evaluation (M&E) & Social Indicator Tracking",
                "Organisational / Workplace Profiling & Literature Reviews",
            ],
            "job_titles": [
                "Social Research Assistant / Junior Research Analyst",
                "Survey & Fieldwork Associate",
                "Qualitative / Market Research Analyst",
                "UX Researcher (Junior)",
                "Development Project Assistant / Programme Associate",
                "Community Programme / Outreach Assistant",
                "Social Impact / M&E Research Associate",
                "CSR Project Assistant / Executive",
                "Policy Research Trainee / Associate",
                "HR / People Operations Trainee",
                "Organisational Research Associate",
                "NGO Project & Documentation Officer",
                "Social-Issue Content & Knowledge Associate",
            ],
            "adjacent_functions": [
                "NGOs, Development Sector & Corporate CSR",
                "Market Research, Consumer Insights & UX Research",
                "HR, People Operations & DEI / Organisational Consulting",
                "Public Policy, Social Impact & Think Tanks",
                "Media, Social-Issue Knowledge Services & EdTech",
            ],
            "scoring_terms": {
                "primary_titles": [
                    "sociology",
                    "social research",
                    "field researcher",
                    "fieldwork",
                    "survey associate",
                    "qualitative researcher",
                    "ux researcher",
                    "csr",
                    "social impact",
                    "community coordinator",
                    "development associate",
                    "ngo",
                    "hr executive",
                    "people operations",
                    "monitoring and evaluation",
                    "market research",
                ],
                "strong_skills": [
                    "social research",
                    "qualitative research",
                    "quantitative research",
                    "ethnography",
                    "fieldwork",
                    "survey design",
                    "sampling",
                    "interviewing",
                    "focus group",
                    "social impact assessment",
                    "needs assessment",
                    "programme evaluation",
                    "program evaluation",
                    "monitoring and evaluation",
                    "m&e",
                    "csr",
                    "social inclusion",
                    "gender",
                    "community outreach",
                    "spss",
                    "human resources",
                    "organisational",
                ],
                "adjacent_skills": [
                    "public policy",
                    "policy research",
                    "data analysis",
                    "excel",
                    "report writing",
                    "documentation",
                    "stakeholder engagement",
                    "user research",
                    "consumer insights",
                    "dei",
                    "talent acquisition",
                    "esg",
                    "sustainability",
                    "project coordination",
                    "grant writing",
                    "research writing",
                ],
            },
        },
    ]

    return profiles


def build_cross_department_clusters() -> list[dict[str, Any]]:
    return [
        {
            "cluster_id": "content_editorial_ux",
            "label": "Content, Editorial, Copywriting & UX Writing",
            "departments": [
                "English",
                "Comparative Literature",
                "Bengali",
                "Journalism & Mass Communication",
                "History",
                "Philosophy",
                "Sanskrit",
                "Linguistics",
                "International Relations",
            ],
            "role_patterns": [
                "content writer",
                "copy editor",
                "editorial assistant",
                "proofreader",
                "ux writer",
                "technical writer",
                "copywriter",
                "content strategist",
                "research editor",
            ],
            "skill_signals": [
                "content writing",
                "copyediting",
                "proofreading",
                "editorial",
                "creative writing",
                "ux writing",
                "technical writing",
                "seo",
                "literature review",
                "style guide",
            ],
        },
        {
            "cluster_id": "policy_research_thinktanks",
            "label": "Public Policy, Governance, Geopolitics & Think Tanks",
            "departments": [
                "International Relations",
                "Economics",
                "Sociology",
                "History",
                "Philosophy",
                "Education",
                "Linguistics",
                "Sanskrit",
            ],
            "role_patterns": [
                "policy analyst",
                "policy research associate",
                "think tank research",
                "geopolitical analyst",
                "legislative research",
                "governance analyst",
                "public affairs",
                "political consultant",
            ],
            "skill_signals": [
                "public policy",
                "policy brief",
                "governance",
                "geopolitics",
                "foreign policy",
                "legislative",
                "regulatory",
                "osint",
                "think tank",
                "socio-economic",
            ],
        },
        {
            "cluster_id": "corporate_comms_pr_brand",
            "label": "Corporate Communications, PR, Brand & Digital Marketing",
            "departments": [
                "Journalism & Mass Communication",
                "English",
                "International Relations",
                "Comparative Literature",
                "Film Studies",
                "Bengali",
                "Sociology",
                "Philosophy",
            ],
            "role_patterns": [
                "public relations",
                "corporate communications",
                "brand communications",
                "social media executive",
                "community manager",
                "digital marketing",
                "communications associate",
                "media relations",
            ],
            "skill_signals": [
                "public relations",
                "press release",
                "media relations",
                "corporate communications",
                "social media",
                "brand storytelling",
                "digital marketing",
                "campaign",
                "stakeholder communication",
            ],
        },
        {
            "cluster_id": "data_economic_statistical",
            "label": "Data, Economic, Market & Statistical Analytics",
            "departments": [
                "Economics",
                "Sociology",
                "International Relations",
                "Physical Education & Sports Science",
                "Linguistics",
                "Education",
                "Library & Information Science",
            ],
            "role_patterns": [
                "data analyst",
                "business analyst",
                "economic research analyst",
                "market research analyst",
                "financial analyst",
                "risk analyst",
                "quantitative research",
                "sports analyst",
            ],
            "skill_signals": [
                "statistical analysis",
                "spss",
                "stata",
                "econometrics",
                "excel",
                "sql",
                "python",
                "r programming",
                "data visualization",
                "survey design",
                "forecasting",
                "quantitative",
            ],
        },
        {
            "cluster_id": "translation_localization_publishing",
            "label": "Translation, Localization, Subtitling & Publishing",
            "departments": [
                "Bengali",
                "Comparative Literature",
                "English",
                "Sanskrit",
                "Linguistics",
                "History",
                "International Relations",
            ],
            "role_patterns": [
                "translator",
                "localization",
                "subtitling",
                "transcreation",
                "publishing trainee",
                "book production",
                "bilingual editor",
                "lexicography",
            ],
            "skill_signals": [
                "translation",
                "localization",
                "subtitling",
                "dubbing",
                "bilingual",
                "multilingual",
                "bengali",
                "sanskrit",
                "book production",
                "publishing",
                "glossary",
            ],
        },
        {
            "cluster_id": "km_archives_metadata_dh",
            "label": "Knowledge Management, Libraries, Archives, Metadata & Digital Humanities",
            "departments": [
                "Library & Information Science",
                "History",
                "English",
                "Comparative Literature",
                "Sanskrit",
                "Bengali",
                "Film Studies",
                "Linguistics",
            ],
            "role_patterns": [
                "librarian",
                "archivist",
                "cataloguer",
                "metadata",
                "taxonomy",
                "knowledge management",
                "museum",
                "digital humanities",
                "records management",
                "heritage documentation",
            ],
            "skill_signals": [
                "cataloguing",
                "metadata",
                "taxonomy",
                "archiving",
                "manuscript",
                "digitization",
                "knowledge management",
                "digital humanities",
                "ddc",
                "marc 21",
                "museum",
                "epigraphy",
            ],
        },
        {
            "cluster_id": "edtech_pedagogy_curriculum",
            "label": "EdTech, Pedagogy, Instructional Design & Curriculum Development",
            "departments": [
                "Education",
                "English",
                "Physical Education & Sports Science",
                "Economics",
                "History",
                "Sociology",
                "Bengali",
                "Sanskrit",
                "Linguistics",
                "Philosophy",
                "Comparative Literature",
                "International Relations",
            ],
            "role_patterns": [
                "instructional designer",
                "curriculum developer",
                "edtech",
                "subject matter expert",
                "academic coordinator",
                "teaching fellow",
                "language trainer",
                "learning and development",
            ],
            "skill_signals": [
                "curriculum",
                "instructional design",
                "pedagogy",
                "teaching",
                "e-learning",
                "lms",
                "assessment design",
                "educational content",
                "lesson planning",
                "training",
            ],
        },
        {
            "cluster_id": "media_film_script_production",
            "label": "Media, Film, OTT, Scriptwriting & Multimedia Production",
            "departments": [
                "Film Studies",
                "Journalism & Mass Communication",
                "Bengali",
                "Comparative Literature",
                "English",
                "History",
                "Sanskrit",
            ],
            "role_patterns": [
                "scriptwriter",
                "screenwriter",
                "video editor",
                "production coordinator",
                "ott content",
                "documentary researcher",
                "multimedia producer",
                "film curator",
                "creative producer",
            ],
            "skill_signals": [
                "scriptwriting",
                "screenwriting",
                "video editing",
                "audio editing",
                "vfx",
                "ott",
                "documentary",
                "film",
                "storyboard",
                "storytelling",
                "multimedia",
                "podcast",
            ],
        },
        {
            "cluster_id": "ai_nlp_annotation_prompt",
            "label": "AI Annotation, NLP, Speech Tech, Prompt Engineering & AI Ethics",
            "departments": [
                "Linguistics",
                "Philosophy",
                "Sanskrit",
                "English",
                "Bengali",
                "Comparative Literature",
                "Economics",
                "Library & Information Science",
                "International Relations",
            ],
            "role_patterns": [
                "computational linguist",
                "ai data annotator",
                "prompt engineer",
                "llm evaluator",
                "ai trainer",
                "rlhf",
                "nlp analyst",
                "ai ethics",
                "speech annotation",
                "knowledge annotator",
            ],
            "skill_signals": [
                "nlp",
                "prompt engineering",
                "llm",
                "rlhf",
                "data annotation",
                "ai ethics",
                "asr",
                "tts",
                "phonetics",
                "corpus",
                "ontology",
                "morphology",
                "formal logic",
            ],
        },
        {
            "cluster_id": "csr_development_ngo_me",
            "label": "CSR, Development Sector, NGO, M&E & Social Impact",
            "departments": [
                "Sociology",
                "International Relations",
                "Economics",
                "Education",
                "History",
                "Bengali",
                "Comparative Literature",
                "Physical Education & Sports Science",
                "Philosophy",
            ],
            "role_patterns": [
                "monitoring and evaluation",
                "csr executive",
                "development associate",
                "program associate",
                "ngo",
                "social impact",
                "community coordinator",
                "field researcher",
                "documentation officer",
            ],
            "skill_signals": [
                "monitoring and evaluation",
                "m&e",
                "csr",
                "social impact",
                "ngo",
                "fieldwork",
                "community",
                "kobotoolbox",
                "needs assessment",
                "impact evaluation",
                "grant writing",
                "esg",
            ],
        },
        {
            "cluster_id": "sports_coaching_wellness_analytics",
            "label": "Sports Management, Coaching, Wellness & Performance Analytics",
            "departments": [
                "Physical Education & Sports Science",
                "Education",
                "Sociology",
                "Journalism & Mass Communication",
                "Economics",
                "Sanskrit",
            ],
            "role_patterns": [
                "physical education",
                "sports coach",
                "sports management",
                "sports operations",
                "sports analyst",
                "wellness coordinator",
                "fitness",
                "tournament coordinator",
                "athletics",
            ],
            "skill_signals": [
                "physical education",
                "sports management",
                "sports administration",
                "coaching",
                "performance analytics",
                "fitness",
                "wellness",
                "tournament",
                "athletic",
                "sports science",
            ],
        },
        {
            "cluster_id": "consulting_ops_hr_grad_trainee",
            "label": "Consulting, Operations, HR, Event Coordination & Graduate Trainees",
            "departments": [
                "Economics",
                "International Relations",
                "Sociology",
                "English",
                "Philosophy",
                "Journalism & Mass Communication",
                "Education",
                "Physical Education & Sports Science",
                "History",
                "Library & Information Science",
            ],
            "role_patterns": [
                "management trainee",
                "graduate trainee",
                "consulting analyst",
                "hr executive",
                "people operations",
                "project coordinator",
                "operations executive",
                "event coordinator",
            ],
            "skill_signals": [
                "project coordination",
                "stakeholder engagement",
                "hr",
                "people operations",
                "talent acquisition",
                "consulting",
                "operations",
                "event management",
                "problem solving",
                "ms office",
            ],
        },
    ]


def build_scrape_queries() -> list[dict[str, Any]]:
    return [
        {
            "query": "content writer copy editor fresher",
            "target_departments": ["English", "Comparative Literature", "Journalism & Mass Communication", "Bengali"],
            "cluster_id": "content_editorial_ux",
            "locations": ["Kolkata, West Bengal, India", "Bengaluru, Karnataka, India", "Delhi, India", "Mumbai, Maharashtra, India", "Remote"],
        },
        {
            "query": "editorial assistant publishing trainee",
            "target_departments": ["English", "Comparative Literature", "Bengali", "History", "Sanskrit"],
            "cluster_id": "content_editorial_ux",
            "locations": ["Kolkata, West Bengal, India", "Delhi, India", "Mumbai, Maharashtra, India", "Bengaluru, Karnataka, India"],
        },
        {
            "query": "technical writer ux writer fresher",
            "target_departments": ["English", "Philosophy", "Linguistics", "Journalism & Mass Communication"],
            "cluster_id": "content_editorial_ux",
            "locations": ["Bengaluru, Karnataka, India", "Hyderabad, Telangana, India", "Pune, Maharashtra, India", "Remote"],
        },
        {
            "query": "public relations corporate communications executive fresher",
            "target_departments": ["Journalism & Mass Communication", "English", "International Relations", "Sociology"],
            "cluster_id": "corporate_comms_pr_brand",
            "locations": ["Mumbai, Maharashtra, India", "Delhi, India", "Bengaluru, Karnataka, India", "Kolkata, West Bengal, India"],
        },
        {
            "query": "journalist reporter sub editor fresher",
            "target_departments": ["Journalism & Mass Communication", "English", "Bengali", "History", "International Relations"],
            "cluster_id": "corporate_comms_pr_brand",
            "locations": ["Kolkata, West Bengal, India", "Delhi, India", "Mumbai, Maharashtra, India", "Bengaluru, Karnataka, India"],
        },
        {
            "query": "social media executive digital marketing fresher",
            "target_departments": ["Journalism & Mass Communication", "Film Studies", "English", "International Relations"],
            "cluster_id": "corporate_comms_pr_brand",
            "locations": ["Kolkata, West Bengal, India", "Mumbai, Maharashtra, India", "Bengaluru, Karnataka, India", "Delhi, India"],
        },
        {
            "query": "economic research analyst junior economist",
            "target_departments": ["Economics", "International Relations"],
            "cluster_id": "data_economic_statistical",
            "locations": ["Delhi, India", "Mumbai, Maharashtra, India", "Bengaluru, Karnataka, India", "Kolkata, West Bengal, India"],
        },
        {
            "query": "data analyst business analyst fresher",
            "target_departments": ["Economics", "Sociology", "International Relations", "Physical Education & Sports Science"],
            "cluster_id": "data_economic_statistical",
            "locations": ["Kolkata, West Bengal, India", "Bengaluru, Karnataka, India", "Hyderabad, Telangana, India", "Pune, Maharashtra, India"],
        },
        {
            "query": "market research analyst qualitative research fresher",
            "target_departments": ["Sociology", "Economics", "International Relations", "English"],
            "cluster_id": "data_economic_statistical",
            "locations": ["Mumbai, Maharashtra, India", "Delhi, India", "Bengaluru, Karnataka, India", "Kolkata, West Bengal, India"],
        },
        {
            "query": "financial research analyst risk analyst fresher",
            "target_departments": ["Economics"],
            "cluster_id": "data_economic_statistical",
            "locations": ["Mumbai, Maharashtra, India", "Bengaluru, Karnataka, India", "Kolkata, West Bengal, India", "Hyderabad, Telangana, India"],
        },
        {
            "query": "public policy research associate think tank",
            "target_departments": ["International Relations", "Economics", "Sociology", "History", "Philosophy"],
            "cluster_id": "policy_research_thinktanks",
            "locations": ["Delhi, India", "Bengaluru, Karnataka, India", "Mumbai, Maharashtra, India", "Kolkata, West Bengal, India"],
        },
        {
            "query": "geopolitical risk analyst osint international relations",
            "target_departments": ["International Relations", "History", "Journalism & Mass Communication"],
            "cluster_id": "policy_research_thinktanks",
            "locations": ["Delhi, India", "Bengaluru, Karnataka, India", "Mumbai, Maharashtra, India", "Hyderabad, Telangana, India"],
        },
        {
            "query": "monitoring and evaluation associate ngo",
            "target_departments": ["Sociology", "International Relations", "Economics", "Education"],
            "cluster_id": "csr_development_ngo_me",
            "locations": ["Delhi, India", "Kolkata, West Bengal, India", "Bengaluru, Karnataka, India", "Mumbai, Maharashtra, India"],
        },
        {
            "query": "csr executive social impact development associate",
            "target_departments": ["Sociology", "International Relations", "Economics", "Education", "History"],
            "cluster_id": "csr_development_ngo_me",
            "locations": ["Mumbai, Maharashtra, India", "Delhi, India", "Bengaluru, Karnataka, India", "Kolkata, West Bengal, India"],
        },
        {
            "query": "field researcher community coordinator sociology",
            "target_departments": ["Sociology", "History", "Comparative Literature", "Bengali"],
            "cluster_id": "csr_development_ngo_me",
            "locations": ["Kolkata, West Bengal, India", "Delhi, India", "Bengaluru, Karnataka, India", "Pune, Maharashtra, India"],
        },
        {
            "query": "hr executive people operations trainee fresher",
            "target_departments": ["Sociology", "International Relations", "English", "Philosophy", "Education"],
            "cluster_id": "consulting_ops_hr_grad_trainee",
            "locations": ["Kolkata, West Bengal, India", "Bengaluru, Karnataka, India", "Mumbai, Maharashtra, India", "Hyderabad, Telangana, India"],
        },
        {
            "query": "librarian library assistant cataloguer",
            "target_departments": ["Library & Information Science", "History", "English"],
            "cluster_id": "km_archives_metadata_dh",
            "locations": ["Kolkata, West Bengal, India", "Delhi, India", "Bengaluru, Karnataka, India", "Mumbai, Maharashtra, India"],
        },
        {
            "query": "knowledge management metadata archivist",
            "target_departments": ["Library & Information Science", "History", "English", "Comparative Literature", "Sanskrit"],
            "cluster_id": "km_archives_metadata_dh",
            "locations": ["Bengaluru, Karnataka, India", "Delhi, India", "Mumbai, Maharashtra, India", "Hyderabad, Telangana, India"],
        },
        {
            "query": "museum curatorial heritage documentation assistant",
            "target_departments": ["History", "Sanskrit", "Comparative Literature", "English", "Library & Information Science"],
            "cluster_id": "km_archives_metadata_dh",
            "locations": ["Kolkata, West Bengal, India", "Delhi, India", "Mumbai, Maharashtra, India", "Bengaluru, Karnataka, India"],
        },
        {
            "query": "computational linguist nlp language data analyst",
            "target_departments": ["Linguistics", "Sanskrit", "English", "Economics"],
            "cluster_id": "ai_nlp_annotation_prompt",
            "locations": ["Bengaluru, Karnataka, India", "Hyderabad, Telangana, India", "Pune, Maharashtra, India", "Remote"],
        },
        {
            "query": "ai data annotator prompt engineer llm evaluator",
            "target_departments": ["Linguistics", "Philosophy", "English", "Sanskrit", "Bengali"],
            "cluster_id": "ai_nlp_annotation_prompt",
            "locations": ["Bengaluru, Karnataka, India", "Hyderabad, Telangana, India", "Kolkata, West Bengal, India", "Remote"],
        },
        {
            "query": "translator localization subtitling specialist",
            "target_departments": ["Bengali", "Comparative Literature", "Linguistics", "Sanskrit", "English"],
            "cluster_id": "translation_localization_publishing",
            "locations": ["Kolkata, West Bengal, India", "Bengaluru, Karnataka, India", "Mumbai, Maharashtra, India", "Remote"],
        },
        {
            "query": "bengali content writer translator editor",
            "target_departments": ["Bengali", "Comparative Literature", "Journalism & Mass Communication"],
            "cluster_id": "translation_localization_publishing",
            "locations": ["Kolkata, West Bengal, India", "Remote", "Bengaluru, Karnataka, India"],
        },
        {
            "query": "sanskrit teacher translator indology researcher",
            "target_departments": ["Sanskrit", "History", "Linguistics", "Education"],
            "cluster_id": "translation_localization_publishing",
            "locations": ["Kolkata, West Bengal, India", "Delhi, India", "Bengaluru, Karnataka, India", "Remote"],
        },
        {
            "query": "instructional designer curriculum developer edtech",
            "target_departments": ["Education", "English", "History", "Economics", "Sociology"],
            "cluster_id": "edtech_pedagogy_curriculum",
            "locations": ["Bengaluru, Karnataka, India", "Delhi, India", "Kolkata, West Bengal, India", "Remote"],
        },
        {
            "query": "academic coordinator teaching fellow subject matter expert",
            "target_departments": ["Education", "English", "Economics", "History", "Physical Education & Sports Science", "Sanskrit"],
            "cluster_id": "edtech_pedagogy_curriculum",
            "locations": ["Kolkata, West Bengal, India", "Bengaluru, Karnataka, India", "Delhi, India", "Mumbai, Maharashtra, India"],
        },
        {
            "query": "scriptwriter screenwriter video editor fresher",
            "target_departments": ["Film Studies", "Journalism & Mass Communication", "Bengali", "Comparative Literature", "English"],
            "cluster_id": "media_film_script_production",
            "locations": ["Mumbai, Maharashtra, India", "Kolkata, West Bengal, India", "Bengaluru, Karnataka, India", "Delhi, India"],
        },
        {
            "query": "production coordinator film media ott content",
            "target_departments": ["Film Studies", "Journalism & Mass Communication", "Comparative Literature", "Bengali"],
            "cluster_id": "media_film_script_production",
            "locations": ["Mumbai, Maharashtra, India", "Kolkata, West Bengal, India", "Delhi, India", "Hyderabad, Telangana, India"],
        },
        {
            "query": "physical education teacher sports coach",
            "target_departments": ["Physical Education & Sports Science", "Education"],
            "cluster_id": "sports_coaching_wellness_analytics",
            "locations": ["Kolkata, West Bengal, India", "Bengaluru, Karnataka, India", "Delhi, India", "Mumbai, Maharashtra, India"],
        },
        {
            "query": "sports management sports operations wellness coordinator",
            "target_departments": ["Physical Education & Sports Science", "Sociology", "Journalism & Mass Communication", "Economics"],
            "cluster_id": "sports_coaching_wellness_analytics",
            "locations": ["Mumbai, Maharashtra, India", "Bengaluru, Karnataka, India", "Delhi, India", "Kolkata, West Bengal, India"],
        },
        {
            "query": "ai ethics esg compliance research analyst fresher",
            "target_departments": ["Philosophy", "International Relations", "Sociology", "Economics", "History"],
            "cluster_id": "policy_research_thinktanks",
            "locations": ["Bengaluru, Karnataka, India", "Mumbai, Maharashtra, India", "Delhi, India", "Pune, Maharashtra, India"],
        },
        {
            "query": "management trainee graduate trainee consulting fresher",
            "target_departments": ["Economics", "International Relations", "Sociology", "English", "Philosophy", "Journalism & Mass Communication"],
            "cluster_id": "consulting_ops_hr_grad_trainee",
            "locations": ["Kolkata, West Bengal, India", "Bengaluru, Karnataka, India", "Mumbai, Maharashtra, India", "Delhi, India"],
        },
    ]


def verify_outputs(skill_map: dict[str, Any]) -> None:
    expected_pairs = [(name, fk) for name, fk, _ in CANONICAL_DEPARTMENTS]
    actual_pairs = [(d["name"], d["filter_key"]) for d in skill_map["departments"]]
    assert actual_pairs == expected_pairs, f"Department mismatch: {actual_pairs}"

    # Verify non-empty fields & syllabus grounding
    for dept in skill_map["departments"]:
        for key in ("drive_url", "curriculum_source", "extracted_files", "core_skills", "tools_and_methods", "job_titles", "adjacent_functions"):
            assert dept.get(key), f"Empty {key} in {dept['name']}"
        st = dept["scoring_terms"]
        for sk in ("primary_titles", "strong_skills", "adjacent_skills"):
            assert len(st.get(sk, [])) >= 10, f"Too few {sk} in {dept['name']}"

        # Verify extracted text files exist & count real term hits
        combined_text = ""
        for rel in dept["extracted_files"]:
            p = BASE_DIR / rel
            assert p.exists() and p.stat().st_size > 200, f"Missing/tiny extracted file: {p}"
            combined_text += "\n" + p.read_text(encoding="utf-8").lower()
        hits = sum(
            1
            for term in set(st["strong_skills"] + st["adjacent_skills"])
            if term.lower() in combined_text
        )
        print(
            f"[AUDIT] {dept['name']:36s} ({dept['filter_key']:13s}) | "
            f"files={len(dept['extracted_files'])} | core={len(dept['core_skills']):2d} | "
            f"terms={len(st['primary_titles'])}/{len(st['strong_skills'])}/{len(st['adjacent_skills'])} | "
            f"text_evidence_hits={hits}"
        )

    # Verify Phys_Ed includes all 5 user-provided B.P.Ed./M.P.Ed. competencies
    pe = next(d for d in skill_map["departments"] if d["filter_key"] == "Phys_Ed")
    pe_blob = " ".join(pe["core_skills"]).lower()
    for phrase in (
        "basic teaching skills",
        "advanced pedagogical skills",
        "fundamental coaching",
        "advanced coaching and performance",
        "basic sports administration",
        "strategic sports management",
        "research design and statistical analysis",
    ):
        assert phrase in pe_blob, f"Missing Phys_Ed competency: {phrase}"

    # Verify cross-department clusters are genuinely multi-department and cover all 15 depts
    dept_cluster_counts = {name: 0 for name, _, _ in CANONICAL_DEPARTMENTS}
    for cluster in skill_map["cross_department_clusters"]:
        assert len(cluster["departments"]) >= 4, f"Cluster too narrow: {cluster['cluster_id']}"
        for dn in cluster["departments"]:
            assert dn in dept_cluster_counts, f"Unknown dept in cluster: {dn}"
            dept_cluster_counts[dn] += 1
    for dn, cnt in dept_cluster_counts.items():
        assert cnt >= 2, f"Department {dn} appears in fewer than 2 clusters ({cnt})"

    # Verify scrape_queries cover all 15 departments
    q_counts = {name: 0 for name, _, _ in CANONICAL_DEPARTMENTS}
    assert 25 <= len(skill_map["scrape_queries"]) <= 35, f"Unexpected query count: {len(skill_map['scrape_queries'])}"
    for q in skill_map["scrape_queries"]:
        assert q.get("query") and q.get("target_departments")
        for dn in q["target_departments"]:
            assert dn in q_counts, f"Unknown dept in query: {dn}"
            q_counts[dn] += 1
    for dn, cnt in q_counts.items():
        assert cnt >= 2, f"Department {dn} covered by fewer than 2 scrape queries ({cnt})"

    # Verify coordinators.json
    assert COORDINATORS_PATH.exists(), f"Missing {COORDINATORS_PATH}"
    coords_data = json.loads(COORDINATORS_PATH.read_text(encoding="utf-8"))
    coords = coords_data.get("coordinators", [])
    assert len(coords) == 46, f"Expected 46 coordinators, got {len(coords)}"
    canonical_set = {name for name, _, _ in CANONICAL_DEPARTMENTS}
    seen_emails = set()
    central_names = []
    for c in coords:
        assert c["department"] in canonical_set, f"Invalid coordinator dept: {c['department']}"
        assert "@" in c["email"], f"Invalid email: {c['email']}"
        assert c["email"].lower() not in seen_emails, f"Duplicate email: {c['email']}"
        seen_emails.add(c["email"].lower())
        assert c["phone"].strip(), f"Empty phone for {c['name']}"
        if c.get("is_central"):
            central_names.append(c["name"])
    assert sorted(central_names) == sorted(
        ["Sumedha Ghosh", "Sutanu Kapat", "Trinanjana Naskar", "Antariksha Chatterjee"]
    ), f"Unexpected central coordinators: {central_names}"
    print(f"[AUDIT] Coordinators verified: {len(coords)} entries, 4 Central Placement Coordinators OK.")
    print(
        f"[AUDIT] Skill map verified: {len(skill_map['departments'])} departments, "
        f"{len(skill_map['cross_department_clusters'])} cross-department clusters, "
        f"{len(skill_map['scrape_queries'])} scrape queries OK."
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract JU Arts curricula and build department_skill_map.json")
    parser.add_argument("--sync-drive", action="store_true", help="Re-sync curriculum PDFs from Google Drive first")
    args = parser.parse_args()

    if args.sync_drive or not MANIFEST_PATH.exists():
        manifest = sync_google_drive()
    else:
        manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))

    extracted_by_dept = extract_all_curricula(manifest)

    skill_map: dict[str, Any] = {
        "university": "Jadavpur University — Faculty of Arts",
        "brochure_url": BROCHURE_URL,
        "target_geographies": TARGET_GEOGRAPHIES,
        "brochure_metadata": {
            "nirf_ranks": {
                "state_public_university": 1,
                "university": 9,
                "overall": 18,
            },
            "placement_officer": "Mr. Subhendu Kundu",
            "placement_emails": [
                "officer.placement@jadavpuruniversity.in",
                "cpc.ju@jadavpuruniversity.in",
                "juafsu.placement@gmail.com",
            ],
            "previous_recruiters": [
                "Accenture",
                "Cognizant",
                "ABP Digital",
                "Teach For India",
                "Network18",
                "Infopro Learning",
                "Launched Global",
                "SACRED",
                "Transworld GLS",
            ],
        },
        "departments": build_department_profiles(manifest, extracted_by_dept),
        "cross_department_clusters": build_cross_department_clusters(),
        "scrape_queries": build_scrape_queries(),
    }

    SKILL_MAP_PATH.parent.mkdir(parents=True, exist_ok=True)
    SKILL_MAP_PATH.write_text(json.dumps(skill_map, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"\nWrote {SKILL_MAP_PATH} ({SKILL_MAP_PATH.stat().st_size:,} bytes)")

    verify_outputs(skill_map)


if __name__ == "__main__":
    main()
