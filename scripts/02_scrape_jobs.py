#!/usr/bin/env python3
"""
Step 2: Multi-Platform Job & Recruiter Scraper + Multi-Department Scoring Engine
Jadavpur University, Faculty of Arts — Campus Recruitment Pipeline

Platforms (Zero Paid APIs):
  1. python-jobspy: Naukri, Indeed, LinkedIn, Glassdoor (India + Remote, last 30 days)
  2. Custom polite public scraper: https://devnetjobsindia.org/ (NGO, Policy, CSR,
     Education, Research, M&E, Communications, Social Sector — with public HR emails)

Outputs:
  - data/raw_jobs_checkpoint.csv
  - data/scored_jobs.json
  - data/scored_jobs.csv
  - data/scrape_summary.json
"""

from __future__ import annotations

import argparse
import csv
import html
import json
import logging
import os
import random
import re
import sys
import time
import warnings
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple
from urllib.parse import parse_qsl, urlencode, urljoin, urlparse, urlunparse

import pandas as pd
import requests
from bs4 import BeautifulSoup

warnings.filterwarnings("ignore", category=FutureWarning)

# ---------------------------------------------------------------------------
# Paths & Canonical Department Order
# ---------------------------------------------------------------------------
PROJECT_ROOT = Path(__file__).resolve().parent.parent
CONFIG_SKILL_MAP_PATH = PROJECT_ROOT / "config" / "department_skill_map.json"
DATA_DIR = PROJECT_ROOT / "data"
RAW_CHECKPOINT_PATH = DATA_DIR / "raw_jobs_checkpoint.csv"
SCORED_JSON_PATH = DATA_DIR / "scored_jobs.json"
SCORED_CSV_PATH = DATA_DIR / "scored_jobs.csv"
SUMMARY_JSON_PATH = DATA_DIR / "scrape_summary.json"

CANONICAL_DEPARTMENTS: List[Tuple[str, str]] = [
    ("Bengali", "Bengali"),
    ("Comparative Literature", "Comp_Lit"),
    ("Economics", "Economics"),
    ("Education", "Education"),
    ("English", "English"),
    ("Film Studies", "Film_Studies"),
    ("History", "History"),
    ("International Relations", "IR"),
    ("Journalism & Mass Communication", "Journalism_MC"),
    ("Library & Information Science", "Lib_Info_Sci"),
    ("Linguistics", "Linguistics"),
    ("Philosophy", "Philosophy"),
    ("Physical Education & Sports Science", "Phys_Ed"),
    ("Sanskrit", "Sanskrit"),
    ("Sociology", "Sociology"),
]

CANONICAL_NAME_TO_KEY = dict(CANONICAL_DEPARTMENTS)
CANONICAL_KEY_TO_NAME = {k: v for v, k in CANONICAL_DEPARTMENTS}
FILTER_KEYS = [k for _, k in CANONICAL_DEPARTMENTS]

PLATFORM_DISPLAY_MAP = {
    "linkedin": "LinkedIn",
    "naukri": "Naukri",
    "indeed": "Indeed",
    "glassdoor": "Glassdoor",
    "devnetjobsindia": "DevNetJobsIndia",
    "manual": "Manual Lead",
}

USER_AGENT = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/128.0.0.0 Safari/537.36"
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("ju_arts_scraper")


# ---------------------------------------------------------------------------
# Curated Multi-Department Query Matrix (supplements department_skill_map.json)
# Covers Kolkata + Pan-India Metro Hubs + Remote across all 15 departments
# ---------------------------------------------------------------------------
# Each entry: (search_term, location, is_remote, target_hint)
BUILTIN_QUERY_SPECS: List[Tuple[str, str, bool, str]] = [
    # Kolkata priority across core & interdisciplinary Arts roles (crisp 1-2 word queries for high yield)
    ("content writer", "Kolkata, West Bengal", False, "English/Comp_Lit"),
    ("editorial assistant", "Kolkata, West Bengal", False, "English/Comp_Lit/Bengali"),
    ("research associate", "Kolkata, West Bengal", False, "Economics/Sociology/IR/History"),
    ("public relations", "Kolkata, West Bengal", False, "Journalism_MC/English"),
    ("Bengali", "Kolkata, West Bengal", False, "Bengali/Comp_Lit"),
    ("journalist", "Kolkata, West Bengal", False, "Journalism_MC/Bengali"),
    ("librarian", "Kolkata, West Bengal", False, "Lib_Info_Sci"),
    ("instructional designer", "Kolkata, West Bengal", False, "Education"),
    ("video editor", "Kolkata, West Bengal", False, "Film_Studies/Journalism_MC"),
    ("management trainee", "Kolkata, West Bengal", False, "General Arts"),
    ("physical education", "Kolkata, West Bengal", False, "Phys_Ed/Education"),
    ("CSR", "Kolkata, West Bengal", False, "Sociology/IR"),
    ("business analyst fresher", "Kolkata, West Bengal", False, "Economics"),
    ("HR executive fresher", "Kolkata, West Bengal", False, "Sociology/General Arts"),
    # Pan-India Metro Hubs & Remote covering all 15 departments incl. niche domains
    ("Bengali translator", "India", False, "Bengali/Linguistics"),
    ("Sanskrit", "India", False, "Sanskrit/History/Education"),
    ("linguist", "Bengaluru, Karnataka", False, "Linguistics/English"),
    ("AI trainer", "India", True, "Linguistics/Philosophy/English"),
    ("prompt engineer", "Bengaluru, Karnataka", False, "Philosophy/Linguistics/English"),
    ("public policy", "New Delhi, Delhi", False, "IR/Economics/History/Philosophy"),
    ("economic analyst", "Mumbai, Maharashtra", False, "Economics"),
    ("copy editor", "New Delhi, Delhi", False, "English/Comp_Lit"),
    ("librarian", "Bengaluru, Karnataka", False, "Lib_Info_Sci"),
    ("knowledge management", "Bengaluru, Karnataka", False, "Lib_Info_Sci/History"),
    ("archivist", "India", False, "History/Lib_Info_Sci/Sanskrit"),
    ("scriptwriter", "Mumbai, Maharashtra", False, "Film_Studies/Comp_Lit/English"),
    ("sports management", "Mumbai, Maharashtra", False, "Phys_Ed"),
    ("sports coach", "Bengaluru, Karnataka", False, "Phys_Ed"),
    ("curriculum developer", "Bengaluru, Karnataka", False, "Education"),
    ("monitoring evaluation", "New Delhi, Delhi", False, "Sociology/Economics/IR"),
    ("technical writer", "Hyderabad, Telangana", False, "English/Linguistics/Philosophy"),
    ("market research analyst", "Pune, Maharashtra", False, "Economics/Sociology"),
]

# High-priority subset for LinkedIn (with fetch_description=True) & Glassdoor
LINKEDIN_PRIORITY_QUERIES: List[Tuple[str, str, bool]] = [
    ("content writer", "Kolkata, West Bengal, India", False),
    ("research associate", "Delhi, India", False),
    ("public policy", "Delhi, India", False),
    ("editorial assistant", "India", False),
    ("librarian", "India", False),
    ("linguist", "Bengaluru, Karnataka, India", False),
    ("sports management", "India", False),
    ("instructional designer", "Bengaluru, Karnataka, India", False),
    ("CSR", "Mumbai, Maharashtra, India", False),
    ("video editor", "Mumbai, Maharashtra, India", False),
    ("public relations", "Kolkata, West Bengal, India", False),
    ("economic analyst", "Mumbai, Maharashtra, India", False),
]

GLASSDOOR_PRIORITY_QUERIES: List[Tuple[str, str, bool]] = [
    ("content writer", "Kolkata", False),
    ("research associate", "New Delhi", False),
    ("economic analyst", "Mumbai", False),
    ("instructional designer", "Bengaluru", False),
    ("librarian", "Bengaluru", False),
    ("public relations", "Mumbai", False),
    ("sports", "Bengaluru", False),
    ("translator", "Hyderabad", False),
]


# ---------------------------------------------------------------------------
# Senior-Role Filtering
# ---------------------------------------------------------------------------
HARD_SENIOR_TITLE_PATTERNS = [
    re.compile(r"\bsenior\b", re.I),
    re.compile(r"\bsr\.?\s", re.I),
    re.compile(r"\bsr\.$", re.I),
    re.compile(r"\blead\b", re.I),
    re.compile(r"\bprincipal\b", re.I),
    re.compile(r"\bdirector\b", re.I),
    re.compile(r"\bvice\s+president\b", re.I),
    re.compile(r"\b(?:evp|svp|avp|vp)\b", re.I),
    re.compile(r"\bhead\b(?!\s+(?:office|quarters))", re.I),
    re.compile(r"\bchief\b", re.I),
    re.compile(r"\b(?:ceo|cfo|cto|coo|cmo|cio|chro|cxo)\b", re.I),
    re.compile(r"\barchitect\b", re.I),
    re.compile(r"\bgeneral\s+manager\b", re.I),
    re.compile(r"\b(?:dgm|agm|gm)\b", re.I),
    re.compile(r"\bmanaging\s+partner\b", re.I),
    re.compile(r"\bpartner\b", re.I),
    re.compile(r"\bpresident\b", re.I),
    re.compile(r"\bstaff\s+(?:engineer|writer|researcher|analyst|editor|scientist)\b", re.I),
    re.compile(r"\bteam\s+leader\b", re.I),
    re.compile(r"\b(?:iii|iv|v)\b", re.I),
    re.compile(r"\bex[-\s]*ias\b", re.I),
    re.compile(r"\bretired\b", re.I),
    re.compile(r"\b(?:economy|economic|policy|strategic|senior|chief|principal)\s+advis[eo]r\b", re.I),
    re.compile(r"\b(?:5|6|7|8|9|10|11|12|15)\s*\+\s*(?:years?|yrs?)\b", re.I),
]

ALLOWED_MANAGER_TITLE_PATTERNS = [
    re.compile(r"\bassistant\s+manager\b", re.I),
    re.compile(r"\basst\.?\s+manager\b", re.I),
    re.compile(r"\bmanagement\s+trainee\b", re.I),
    re.compile(r"\btrainee\s+manager\b", re.I),
    re.compile(r"\bcommunity\s+manager\b", re.I),
    re.compile(r"\bsocial\s+media\s+manager\b", re.I),
    re.compile(r"\bprogram\s+manager\s*[-–(]?\s*(?:fresher|junior|entry|trainee|early)\b", re.I),
    re.compile(r"\b(?:junior|jr\.?|associate|entry[- ]level|fresher)\s+(?:\w+\s+)?manager\b", re.I),
]

DISALLOWED_MANAGER_MODIFIERS = re.compile(
    r"\b(?:senior|sr\.?|lead|group|regional|national|zonal|area|territory|deputy|general|chief|head|vp|avp|director|executive\s+manager)\b",
    re.I,
)

# Experience requirement patterns in JD demanding >=5 years minimum experience
HIGH_EXP_JD_PATTERNS = [
    # "minimum 5 years", "at least 6+ years", "min. 7 yrs"
    re.compile(
        r"\b(?:minimum|min\.?|at\s+least)\s+(?:of\s+)?(?:[5-9]|[1-2]\d)\s*\+?\s*(?:years?|yrs?)\b"
        r"(?:\s+(?:of\s+)?(?:relevant|work|professional|industry|total|hands[- ]on|post[- ]qualification|proven|prior|experience|exp))?",
        re.I,
    ),
    # "5+ years of experience", "8+ yrs relevant experience" (prefix checked in is_senior_or_ineligible)
    re.compile(
        r"(?<!-)(?<!–)\b(?:[5-9]|[1-2]\d)\s*\+\s*(?:years?|yrs?)\s+"
        r"(?:of\s+)?(?:relevant\s+|work\s+|professional\s+|industry\s+|post[- ]qualification\s+|"
        r"hands[- ]on\s+|proven\s+|direct\s+|progressive\s+|full[- ]time\s+|total\s+)?"
        r"(?:experience|exp\.?)\b",
        re.I,
    ),
    # "Experience: 5-8 years" or "Experience required: 6+ yrs"
    re.compile(
        r"\b(?:experience|exp\.?)\s*(?:required|needed|mandatory|criteria)?\s*[:\-–]\s*"
        r"(?:[5-9]|[1-2]\d)\s*(?:\+|[-–]\s*\d+|to\s+\d+)\s*(?:years?|yrs?)\b",
        re.I,
    ),
    # "5-8 years of relevant experience" / "4-7 years" / "4-10 years" / "3-8 years"
    re.compile(
        r"(?<!-)(?<!–)\b(?:[5-9]|[1-2]\d)\s*(?:[-–]|to)\s*(?:[6-9]|[1-3]\d)\s*(?:years?|yrs?)\s+"
        r"(?:of\s+)?(?:relevant\s+|work\s+|professional\s+|industry\s+|post[- ]qualification\s+|total\s+)?"
        r"(?:experience|exp\.?)\b",
        re.I,
    ),
    re.compile(
        r"\b(?:experience|exp\.?)\s*(?:required|needed|mandatory|criteria)?\s*[:\-–]\s*"
        r"(?:4\s*[-–]\s*(?:[7-9]|[1-2]\d)|3\s*[-–]\s*(?:[8-9]|[1-2]\d))\s*(?:years?|yrs?)\b",
        re.I,
    ),
    re.compile(
        r"\b(?:4\s*[-–]\s*(?:[7-9]|[1-2]\d)|3\s*[-–]\s*(?:[8-9]|[1-2]\d))\s*(?:years?|yrs?)\s+"
        r"(?:of\s+)?(?:relevant\s+|work\s+|professional\s+|industry\s+)?(?:experience|exp\.?)\b",
        re.I,
    ),
]

# Detect senior role declarations inside the opening of a JD body (e.g., "Position: Senior Content Writer")
# Carefully avoids false positives like "senior secondary school" or "report to senior management"
JD_SENIOR_ROLE_RE = re.compile(
    r"\b(?:senior|sr\.?)\s+(?:video|content|creative|technical|copy|research|policy|data|economic|"
    r"business|market|editorial|pr|media|communications|program|project|hr|social|applied|"
    r"scientist|analyst|associate|writer|editor|designer|producer|consultant|specialist|"
    r"coordinator|executive|officer|librarian|linguist|translator|copywriter|researcher)\b",
    re.I,
)
JD_SENIOR_SAFE_PREFIX_RE = re.compile(
    r"\b(?:report(?:s|ing)?\s+to|assist(?:ing)?|support(?:ing)?|work(?:ing)?\s+with|"
    r"collaborat(?:e|ing)\s+with|alongside|under\s+the\s+guidance\s+of|interview(?:s|ing)?\s+with|"
    r"shadow(?:ing)?|mentored\s+by)\s+(?:a\s+|the\s+|our\s+)?$",
    re.I,
)

# Non-Arts trade / unrelated hard-engineering / medical noise filter
EXCLUDED_NON_ARTS_TITLE_PATTERNS = [
    re.compile(
        r"\b(?:truck\s+driver|delivery\s+boy|delivery\s+executive|bike\s+rider|plumber|electrician|"
        r"carpenter|welder|fitter|machinist|cnc\s+operator|hvac|housekeeping|security\s+guard|"
        r"staff\s+nurse|registered\s+nurse|mbbs|md\s+doctor|dentist|pharmacist|physiotherapist|"
        r"phlebotomist|lab\s+technician|vlsi|embedded\s+firmware|mechanical\s+engineer|"
        r"civil\s+site\s+engineer|electrical\s+site\s+engineer|chemical\s+process\s+engineer|"
        r"devops\s+engineer|kubernetes\s+engineer|ios\s+developer|android\s+developer|"
        r"sap\s+abap|salesforce\s+developer|dotnet\s+developer|\.net\s+developer|"
        r"java\s+full\s*stack|mern\s+stack|react\s+native\s+developer|autocad\s+draftsman|"
        r"ward\s+boy|kitchen\s+appliances)\b",
        re.I,
    )
]


def is_senior_or_ineligible(title: str, description: str = "") -> Tuple[bool, str]:
    """Return (True, reason) if a role is senior-only or clearly non-Arts noise."""
    t = (title or "").strip()
    d = (description or "").strip()

    if not t:
        return True, "empty_title"

    for pat in HARD_SENIOR_TITLE_PATTERNS:
        if pat.search(t):
            return True, f"senior_title:{pat.pattern}"

    # Manager check with explicit early-career exceptions
    if re.search(r"\bmanager\b", t, re.I):
        if DISALLOWED_MANAGER_MODIFIERS.search(t):
            return True, "senior_manager_modifier"
        if not any(p.search(t) for p in ALLOWED_MANAGER_TITLE_PATTERNS):
            return True, "manager_without_junior_exception"

    # Non-Arts trade / pure core engineering / medical roles
    for pat in EXCLUDED_NON_ARTS_TITLE_PATTERNS:
        if pat.search(t):
            return True, f"non_arts_role:{pat.pattern}"

    # Check JD opening (first 380 chars) for explicit senior role declaration (e.g. "Position: Senior Content Writer")
    is_explicit_fresher_title = bool(
        re.search(r"\b(?:fresher|intern|internship|trainee|graduate|entry[- ]level|fellowship|junior|jr\.?)\b", t, re.I)
    )
    if d and not is_explicit_fresher_title:
        opening = d[:380]
        for m in JD_SENIOR_ROLE_RE.finditer(opening):
            prefix = opening[max(0, m.start() - 45) : m.start()]
            if JD_SENIOR_SAFE_PREFIX_RE.search(prefix):
                continue
            return True, f"senior_jd_role:{m.group(0)[:40]}"

    # Check JD for explicit high minimum experience requirement (>=5 yrs, or 4-7+/3-8+ ranges)
    if d and not is_explicit_fresher_title:
        for pat in HIGH_EXP_JD_PATTERNS:
            m = pat.search(d)
            if m:
                start = max(0, m.start() - 12)
                prefix = d[start : m.start()]
                if re.search(r"[0-4]\s*(?:[-–]|to)\s*$", prefix, re.I):
                    continue
                return True, f"high_experience_jd:{m.group(0)[:40]}"

    return False, ""


# ---------------------------------------------------------------------------
# Email, LinkedIn & Contact Name Extraction (Public Only)
# ---------------------------------------------------------------------------
STANDARD_EMAIL_RE = re.compile(r"\b([A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,15})\b")
OBFUSCATED_EMAIL_RE = re.compile(
    r"\b([A-Za-z0-9._%+\-]+)\s*(?:\[\s*at\s*\]|\(\s*at\s*\))\s*"
    r"([A-Za-z0-9.\-]+(?:\s*(?:\[\s*dot\s*\]|\(\s*dot\s*\)|\.)\s*[A-Za-z0-9\-]+)+)\b",
    re.I,
)
STRICT_VALID_EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,15}$")

VALID_COMMON_TLDS = {
    "com", "in", "org", "net", "edu", "gov", "co", "io", "ai", "ac", "info",
    "biz", "me", "us", "uk", "de", "fr", "ca", "au", "sg", "ae", "eu", "tv",
    "media", "news", "tech", "foundation", "academy", "school", "institute",
    "ngo", "agency", "digital", "global", "group", "world", "pro", "xyz",
    "online", "site", "store", "work", "jobs", "careers", "consulting", "int",
}

BLOCKED_EMAIL_LOCAL_PARTS = {
    "noreply", "no-reply", "no_reply", "donotreply", "do-not-reply", "do_not_reply",
    "privacy", "dataprotection", "dpo", "legal", "support", "help", "helpdesk",
    "abuse", "security", "postmaster", "webmaster", "mailer-daemon", "bounce",
    "unsubscribe", "feedback", "complaints", "billing", "accounts", "invoice",
    "sales", "newsletter", "grievance", "compliance", "scam", "fraud", "alerts",
    "notifications", "notification", "system", "test", "sample", "yourname",
    "email", "user", "example", "admin", "webadmin", "customercare", "customerservice",
    "enquiries", "enquiry", "inquiry", "queries", "press", "mediarelations",
    "us", "me", "you", "them", "him", "her", "it", "society", "actions", "team",
    "and", "or", "to", "for", "with", "the", "in", "on", "at", "of", "by",
    "accommodations", "accommodation", "application-assistance", "accessibility",
    "disability", "eeo", "diversity", "ethics", "whistleblower", "ethicsline",
}

BLOCKED_EMAIL_DOMAINS = {
    "example.com", "example.org", "example.net", "test.com", "domain.com",
    "company.com", "email.com", "yourdomain.com", "org.com", "ngo.org",
    "naukri.com", "infoedge.com", "indeed.com", "linkedin.com", "glassdoor.com",
    "devnetjobsindia.org", "devnetjobs.org", "sentry.io", "w3.org", "schema.org",
    "googleusercontent.com", "wixpress.com", "wordpress.com", "squarespace.com",
    "cloudflare.com", "amazonaws.com", "google.com", "facebook.com", "twitter.com",
    "instagram.com", "youtube.com", "x.com", "monsterindia.com", "shine.com",
    "foundit.in", "timesjobs.com", "internshala.com", "apna.co", "hirist.com",
}

BLOCKED_EMAIL_EXTENSIONS = (".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".css", ".js", ".pdf")

PREFERRED_HR_LOCAL_PATTERNS = re.compile(
    r"(?:^|[._\-])(?:hr|careers?|jobs?|recruit(?:ment|ing|er)?|talent|hiring|apply|applications?|people|placement|internships?|fellowship|vacancy|vacancies|workwithus|joinus)(?:$|[._\-0-9])",
    re.I,
)

APPLY_CONTEXT_RE = re.compile(
    r"(?:apply|send|submit|forward|share|mail|email|write|cv|resume|application|interested\s+candidates|drop\s+your)",
    re.I,
)

LINKEDIN_PROFILE_RE = re.compile(
    r"https?://(?:www\.|[a-z]{2}\.)?linkedin\.com/in/([A-Za-z0-9\-_%]{3,100})/?",
    re.I,
)

CONTACT_NAME_RE = re.compile(
    r"(?:contact\s+person|hr\s+contact|recruiter|hiring\s+manager|point\s+of\s+contact|attention|attn\.?|reach\s+out\s+to)\s*[:\-–]?\s*"
    r"(?:(?:Mr\.?|Ms\.?|Mrs\.?|Dr\.?)\s+)?([A-Z][a-z]{1,20}(?:\s+[A-Z][a-z]{1,20}){1,2})\b"
)

INVALID_CONTACT_WORDS = {
    "human", "resources", "talent", "acquisition", "team", "department", "office",
    "manager", "executive", "coordinator", "director", "head", "india", "kolkata",
    "delhi", "mumbai", "bengaluru", "bangalore", "hyderabad", "pune", "apply",
    "email", "resume", "please", "kindly", "recruitment", "placement", "careers",
    "jobs", "application", "company", "organization", "foundation", "institute",
    "private", "limited", "subject", "line", "position", "role", "candidate",
}


def is_valid_recruiter_email(email: str, context_text: str = "") -> bool:
    """Validate syntax and filter out noreply/support/jobboard/placeholder addresses."""
    e = email.strip().strip(".,;:()<>[]\"'").lower()
    if not e or len(e) > 100 or not STRICT_VALID_EMAIL_RE.match(e):
        return False
    if any(e.endswith(ext) for ext in BLOCKED_EMAIL_EXTENSIONS):
        return False

    local, domain = e.split("@", 1)
    if domain.startswith("www.") or ".." in domain:
        return False
    tld = domain.rsplit(".", 1)[-1]
    if tld not in VALID_COMMON_TLDS:
        return False
    if domain in BLOCKED_EMAIL_DOMAINS:
        return False
    if any(domain.endswith("." + bd) for bd in BLOCKED_EMAIL_DOMAINS):
        return False
    if local in BLOCKED_EMAIL_LOCAL_PARTS:
        return False
    if any(local.startswith(prefix) for prefix in ("noreply", "no-reply", "donotreply", "do-not-reply", "privacy", "support", "abuse", "bounce", "mailer")):
        return False

    # Allow generic info@/contact@ ONLY when explicitly mentioned in application context
    if local in {"info", "contact", "contactus", "hello", "office", "general", "mail", "connect"}:
        if not context_text:
            return False
        idx = context_text.lower().find(e)
        window = context_text[max(0, idx - 180) : idx + 140] if idx >= 0 else context_text[:400]
        return bool(APPLY_CONTEXT_RE.search(window))

    return True


def extract_emails_from_text(text: str, extra_emails: Any = None) -> str:
    """Extract the single best public recruiter email from text + structured email field."""
    candidates: List[str] = []

    if extra_emails:
        if isinstance(extra_emails, list):
            candidates.extend(str(x) for x in extra_emails if x)
        elif isinstance(extra_emails, str):
            for chunk in re.split(r"[,;\s]+", extra_emails):
                if "@" in chunk:
                    candidates.append(chunk)

    raw_text = text or ""
    # Standard emails
    for m in STANDARD_EMAIL_RE.finditer(raw_text):
        candidates.append(m.group(1))

    # Obfuscated emails like "hr [at] organization [dot] org"
    for m in OBFUSCATED_EMAIL_RE.finditer(raw_text):
        local = m.group(1).strip()
        dom = re.sub(r"\s*(?:\[\s*dot\s*\]|\(\s*dot\s*\))\s*", ".", m.group(2), flags=re.I)
        dom = re.sub(r"\s+", "", dom)
        candidates.append(f"{local}@{dom}")

    valid: List[str] = []
    seen: Set[str] = set()
    for c in candidates:
        cleaned = c.strip().strip(".,;:()<>[]\"'").lower()
        if cleaned in seen:
            continue
        if is_valid_recruiter_email(cleaned, raw_text):
            seen.add(cleaned)
            valid.append(cleaned)

    if not valid:
        return ""

    # Rank: explicit HR/careers/jobs/apply emails first, then personal emails, then contextual info@
    def _rank(addr: str) -> Tuple[int, int]:
        loc = addr.split("@", 1)[0]
        if PREFERRED_HR_LOCAL_PATTERNS.search(loc):
            return (0, len(addr))
        if loc in {"info", "contact", "contactus", "hello", "office", "mail", "connect"}:
            return (2, len(addr))
        return (1, len(addr))

    valid.sort(key=_rank)
    return valid[0]


def extract_linkedin_profile_url(text: str) -> str:
    if not text:
        return ""
    m = LINKEDIN_PROFILE_RE.search(text)
    if not m:
        return ""
    slug = m.group(1).strip("/")
    if not slug or slug.lower() in {"company", "jobs", "feed", "school"}:
        return ""
    return f"https://www.linkedin.com/in/{slug}"


def extract_hr_contact_name(text: str) -> str:
    if not text:
        return ""
    m = CONTACT_NAME_RE.search(text)
    if not m:
        return ""
    candidate = m.group(1).strip()
    tokens = candidate.split()
    if len(tokens) < 2 or len(tokens) > 3:
        return ""
    if any(tok.lower() in INVALID_CONTACT_WORDS for tok in tokens):
        return ""
    return candidate


# ---------------------------------------------------------------------------
# Text Cleaning, Summary Generation, URL & Location Normalization
# ---------------------------------------------------------------------------
def clean_raw_text(raw: Any) -> str:
    """Strip HTML, decode entities, remove markdown noise, collapse whitespace."""
    if raw is None or (isinstance(raw, float) and pd.isna(raw)):
        return ""
    text = str(raw)
    if not text.strip():
        return ""

    # Unescape HTML entities first in case tags are escaped (&lt;p&gt;)
    text = html.unescape(text)
    if "<" in text and ">" in text:
        soup = BeautifulSoup(text, "html.parser")
        for tag in soup(["script", "style", "noscript", "iframe", "svg"]):
            tag.decompose()
        text = soup.get_text(separator=" ")

    # Second pass regex to guarantee ZERO residual HTML tags
    text = re.sub(r"<[^>]+>", " ", text)
    text = html.unescape(text)

    # Strip markdown links [label](url) -> label, decorative banners (===, ---), formatting markers
    text = re.sub(r"\[([^\]]{1,120})\]\([^)]+\)", r"\1", text)
    text = re.sub(r"```[\s\S]*?```", " ", text)
    text = re.sub(r"[=\-_~]{3,}", " ", text)
    text = re.sub(r"[*_`~#]{1,}", " ", text)
    text = re.sub(r"[•●▪▫■□◆◇►▶❖✔✓➢➤]", " ", text)
    text = re.sub(r"https?://\S+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


BOILERPLATE_PREFIX_RE = re.compile(
    r"^(?:job\s+description|about\s+the\s+(?:role|job|position|opportunity)|"
    r"position\s+summary|role\s+overview|role\s+summary|overview|summary|"
    r"key\s+responsibilities|responsibilities|description)\s*[:\-–|]*\s*",
    re.I,
)


DEVNET_SECTOR_PHRASES = (
    "Agriculture, Livelihoods, Microfinance, Rural, Urban",
    "Capacity Building, Training, Advocacy",
    "Communications, IT, Media, Knowledge Management, Editor",
    "Social, Gender, Education, Youth, Child",
    "Administration, HR, Management, Accounting/Finance",
    "Monitoring, Evaluation, Policy, Research",
    "Health, Doctors, Nurses, HIV/AIDS, Nutrition",
    "Health, HIV/AIDS, Nutrition, WASH",
    "Health, Nutrition, HIV/AIDS, WASH",
    "Private Sector, Corporate Social Responsibility",
    "Human Rights, Law, Migration, Conflicts, Justice",
    "Environment, Climate Change, Energy",
    "Environment, Climate Change, Disaster Management",
    "Law, Human Rights, Governance",
    "Fundraising, CSR, Grants",
    "CSR, Fundraising, Grants",
    "Consulting, Advisory, Strategy",
    "Water, Sanitation, WASH",
    "Water, Environment, Climate Change",
    "Disaster Management, Humanitarian, Relief",
    "Education, Youth, Child, Gender",
    "Disability, Inclusion, Social Protection",
    "Public Health, Mental Health, Nutrition",
    "Engineering, Infrastructure, Shelter",
)

NARRATIVE_SECTION_RE = re.compile(
    r"\b(?:job\s+description|job\s+summary|about\s+the\s+(?:role|job|position|company|organization|organisation|opportunity)|"
    r"role\s*(?:&|and)\s*responsibilities|key\s+responsibilities|position\s+summary|role\s+overview|"
    r"role\s+summary|job\s+purpose|position\s+overview|about\s+us)\s*[:\-–|]*\s*",
    re.I,
)


def make_about_the_job(
    description_clean: str,
    title: str,
    company: str,
    location: str,
    sector: str,
    matched_skills: str,
) -> str:
    """Create a crisp 2-3 line plain-text summary (~220-340 chars, zero HTML, zero mid-word chops)."""
    text = (description_clean or "").strip()
    text = re.sub(r"[=\-_~]{3,}", " ", text)
    text = re.sub(r"\s+", " ", text).strip()

    # 1. Strip DevNetJobsIndia structured header banner cleanly without ever chopping words
    text = re.sub(
        r"^Job\s+ID\s*:\s*\d+\s+.*?Apply\s+by\s*:\s*\d{1,2}\s+[A-Za-z]{3,9}\s+20\d{2}\s*",
        "",
        text,
        flags=re.I,
    ).strip()

    # Strip DevNet "Relevant Sectors <category tags>" header cleanly
    if re.match(r"^Relevant\s+Sectors\b", text, re.I):
        remainder = re.sub(r"^Relevant\s+Sectors\s*[:\-–]?\s*", "", text, flags=re.I).strip()
        for phrase in DEVNET_SECTOR_PHRASES:
            remainder = re.sub(re.escape(phrase) + r"\s*[,;/|]*\s*", "", remainder, flags=re.I).strip()
        # If any short leftover DevNet sector tag precedes a clear narrative marker, jump cleanly to the marker
        dev_body_m = re.search(
            r"\b(?:About\s+[A-Z]|WE\s+ARE\s+HIRING|Qualification\s*:|Position\s*(?:Summary|Overview|Title)?\s*:|"
            r"Job\s+(?:Description|Summary|Purpose|Title|Profile)|Background\s*:|Overview\s*:|Role\s+(?:Summary|Overview|&|and)|"
            r"Key\s+Responsibilities|Responsibilities\s*:|Organisation\s*:|Organization\s*:|Summary\s*:|"
            r"Objective\s*:|Eligibility\s*:|Purpose\s*:|Scope\s+of\s+Work|Project\s+(?:Overview|Summary|Background)|"
            r"Vacancy\s*:|Terms\s+of\s+Reference|The\s+(?:organisation|organization|project|position|role|candidate)|"
            r"We\s+are\s+(?:looking|seeking|hiring)|Location\s*:)",
            remainder[:380],
        )
        if dev_body_m and dev_body_m.start() > 0:
            remainder = remainder[dev_body_m.start() :].strip()
        if len(remainder) >= 40:
            text = remainder

    # 2. If JD starts with structured metadata ("Job Title: ... Location: ... Job Description: ..."),
    #    jump cleanly to the start of the narrative section (never chop mid-word!)
    m_sec = NARRATIVE_SECTION_RE.search(text[:360])
    if m_sec and m_sec.start() <= 300:
        after = text[m_sec.end() :].strip(" :-–|")
        if len(after) >= 80:
            text = after

    # Strip clean leading section header label only (not arbitrary characters!)
    text = BOILERPLATE_PREFIX_RE.sub("", text).strip(" :-–|")

    if len(text) < 60:
        skills_part = matched_skills or "research, communication, and analytical skills"
        cap_title = (title[0].upper() + title[1:]) if title else "Role"
        fallback = (
            f"{cap_title} opportunity at {company} ({location}) in the {sector} sector. "
            f"Key competencies sought include {skills_part}."
        )
        return fallback[:340].strip()

    # Split into clean sentences
    sentences = [s.strip() for s in re.split(r"(?<=[.!?])\s+", text) if len(s.strip()) >= 20]
    chosen: List[str] = []
    total_len = 0

    for sent in sentences:
        # Skip boilerplate legal/EEO/cookie lines
        if re.search(r"\b(?:equal\s+opportunity\s+employer|do\s+not\s+discriminate|cookie\s+policy|privacy\s+policy)\b", sent, re.I):
            continue
        if total_len + len(sent) + (1 if chosen else 0) <= 335:
            chosen.append(sent)
            total_len += len(sent) + (1 if len(chosen) > 1 else 0)
            if total_len >= 220 or len(chosen) >= 3:
                break
        else:
            if not chosen:
                cut = sent[:325].rsplit(" ", 1)[0].rstrip(",;:- ")
                chosen.append(cut + "...")
            break

    summary = " ".join(chosen).strip()
    if len(summary) < 120:
        cut = text[:320].rsplit(" ", 1)[0].rstrip(",;:- ")
        summary = cut + ("..." if len(text) > 320 else "")

    # Final defensive strip of any angle brackets, divider bars, or excess spaces
    summary = re.sub(r"<[^>]+>", "", summary)
    summary = re.sub(r"[=\-_~]{3,}", " ", summary)
    summary = re.sub(r"\s+", " ", summary).strip()
    if len(summary) > 345:
        summary = summary[:335].rsplit(" ", 1)[0].rstrip(",;:- ") + "..."
    return summary


def canonicalize_url(url: str) -> str:
    """Normalize job URL by stripping tracking query parameters while keeping job ID params."""
    if not url or not isinstance(url, str):
        return ""
    u = url.strip()
    if not u.startswith(("http://", "https://")):
        return ""
    try:
        p = urlparse(u)
    except Exception:
        return u

    host = p.netloc.lower()
    path = p.path.rstrip("/") or "/"

    # Keep only essential identifying query parameters
    keep_keys = {"jk", "vjk", "job_id", "jobid", "id", "currentjobid", "joblistingid", "jl"}
    filtered_q = [
        (k, v)
        for k, v in parse_qsl(p.query, keep_blank_values=False)
        if k.lower() in keep_keys
    ]
    filtered_q.sort(key=lambda kv: kv[0].lower())
    query = urlencode(filtered_q)
    return urlunparse((p.scheme.lower(), host, path, "", query, ""))


def normalize_company_for_dedup(name: str) -> str:
    s = (name or "").lower().strip()
    s = re.sub(r"\b(?:private\s+limited|pvt\.?\s*ltd\.?|limited|ltd\.?|llp|inc\.?|corp\.?|india|technologies|solutions)\b", "", s)
    s = re.sub(r"[^a-z0-9]+", " ", s).strip()
    return s


def normalize_title_for_dedup(title: str) -> str:
    s = (title or "").lower().strip()
    s = re.sub(r"[^a-z0-9]+", " ", s).strip()
    return s


CITY_NORMALIZATION = [
    (re.compile(r"\b(?:kolkata|calcutta|salt\s*lake|new\s*town|howrah|west\s*bengal)\b", re.I), "Kolkata"),
    (re.compile(r"\b(?:bengaluru|bangalore)\b", re.I), "Bengaluru"),
    (re.compile(r"\b(?:new\s*delhi|delhi|gurgaon|gurugram|noida|faridabad|ghaziabad|ncr)\b", re.I), "Delhi NCR"),
    (re.compile(r"\b(?:mumbai|navi\s*mumbai|thane|bombay)\b", re.I), "Mumbai"),
    (re.compile(r"\b(?:hyderabad|secunderabad|telangana)\b", re.I), "Hyderabad"),
    (re.compile(r"\b(?:pune|pimpri)\b", re.I), "Pune"),
    (re.compile(r"\b(?:chennai|madras)\b", re.I), "Chennai"),
    (re.compile(r"\b(?:ahmedabad|gandhinagar|gujarat)\b", re.I), "Ahmedabad"),
    (re.compile(r"\b(?:jaipur|rajasthan)\b", re.I), "Jaipur"),
    (re.compile(r"\b(?:lucknow|uttar\s*pradesh)\b", re.I), "Lucknow"),
    (re.compile(r"\b(?:bhubaneswar|odisha)\b", re.I), "Bhubaneswar"),
    (re.compile(r"\b(?:guwahati|assam)\b", re.I), "Guwahati"),
    (re.compile(r"\b(?:patna|bihar)\b", re.I), "Patna"),
    (re.compile(r"\b(?:chandigarh|mohali)\b", re.I), "Chandigarh"),
    (re.compile(r"\b(?:kochi|cochin|thiruvananthapuram|kerala)\b", re.I), "Kochi"),
]


INDIAN_STATE_ABBREV = {
    "wb": "West Bengal",
    "ka": "Karnataka",
    "dl": "Delhi NCR",
    "mh": "Maharashtra",
    "tn": "Tamil Nadu",
    "ts": "Telangana",
    "tg": "Telangana",
    "hr": "Haryana",
    "up": "Uttar Pradesh",
    "br": "Bihar",
    "gj": "Gujarat",
    "rj": "Rajasthan",
    "kl": "Kerala",
    "pb": "Punjab",
    "or": "Odisha",
    "od": "Odisha",
    "jh": "Jharkhand",
    "mp": "Madhya Pradesh",
    "ap": "Andhra Pradesh",
    "as": "Assam",
    "cg": "Chhattisgarh",
    "ct": "Chhattisgarh",
    "uk": "Uttarakhand",
    "ut": "Uttarakhand",
    "ul": "Uttarakhand",
    "hp": "Himachal Pradesh",
    "ga": "Goa",
    "jk": "Jammu & Kashmir",
    "la": "Ladakh",
    "ch": "Chandigarh",
    "py": "Puducherry",
    "ar": "Arunachal Pradesh",
    "mn": "Manipur",
    "ml": "Meghalaya",
    "mz": "Mizoram",
    "nl": "Nagaland",
    "sk": "Sikkim",
    "tr": "Tripura",
    "an": "Andaman & Nicobar",
    "dn": "Dadra & Nagar Haveli",
    "dd": "Daman & Diu",
    "ld": "Lakshadweep",
}


def format_location_work_mode(
    raw_loc: Any, is_remote: Any, title: str, description: str, company: str = ""
) -> str:
    loc_str = "" if raw_loc is None or (isinstance(raw_loc, float) and pd.isna(raw_loc)) else str(raw_loc).strip()
    loc_str = re.sub(r"\s+", " ", loc_str).strip(" ,;-|/")

    combined = f"{loc_str} {title} {company} {(description or '')[:600]}"
    remote_flag = bool(is_remote) if not (isinstance(is_remote, float) and pd.isna(is_remote)) else False
    has_hybrid = bool(re.search(r"\bhybrid\b", combined, re.I))
    has_remote = remote_flag or bool(
        re.search(r"\b(?:remote|work\s+from\s+home|wfh|telecommute|anywhere\s+in\s+india)\b", combined, re.I)
    )

    city = ""
    # 1. Check raw_loc for major canonical cities
    for pat, canonical_city in CITY_NORMALIZATION:
        if pat.search(loc_str):
            city = canonical_city
            break

    # 2. If raw_loc is just a 2-letter state code (e.g. Indeed "WB", "KA", "DL") or generic "India",
    #    check title + company + description first for an explicit city (e.g. Saltlake -> Kolkata, Gurgaon -> Delhi NCR)
    loc_low = re.sub(r"[^a-z]", "", loc_str.lower())
    is_state_code = loc_low in INDIAN_STATE_ABBREV
    if not city and (not loc_str or loc_str.lower() == "india" or is_state_code):
        for pat, canonical_city in CITY_NORMALIZATION:
            if pat.search(f"{title} {company} {(description or '')[:500]}"):
                city = canonical_city
                break

    # 3. Expand 2-letter Indian state code cleanly if no specific city found
    if not city and is_state_code:
        city = INDIAN_STATE_ABBREV[loc_low]

    # 4. Clean fallback from raw_loc (stripping trailing punctuation & state abbrev suffixes)
    if not city:
        cleaned_loc = re.sub(r"\b(?:india|remote|hybrid|on-?site|work\s+from\s+home|wfh)\b", "", loc_str, flags=re.I)
        parts = [p.strip(" ,;-|/") for p in re.split(r"[,/|]+", cleaned_loc) if p.strip(" ,;-|/")]
        if parts:
            first_part = parts[0]
            if first_part.lower() in INDIAN_STATE_ABBREV:
                city = INDIAN_STATE_ABBREV[first_part.lower()]
            elif 2 <= len(first_part) <= 32:
                city = first_part.title()

    if has_hybrid:
        mode = "Hybrid"
    elif has_remote:
        mode = "Remote"
    else:
        mode = "On-site"

    if not city:
        return "Pan-India / Remote" if mode == "Remote" else f"Pan-India / {mode}"
    return f"{city} / {mode}"


def normalize_date_posted(raw_date: Any, fallback_date: str) -> str:
    if raw_date is None or (isinstance(raw_date, float) and pd.isna(raw_date)):
        return fallback_date
    if isinstance(raw_date, (datetime, date)):
        return raw_date.strftime("%Y-%m-%d")
    s = str(raw_date).strip()
    if not s or s.lower() in {"nan", "none", "nat", "null"}:
        return fallback_date

    # Direct YYYY-MM-DD
    m = re.search(r"\b(20\d{2}-\d{2}-\d{2})\b", s)
    if m:
        return m.group(1)

    for fmt in (
        "%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y", "%d %b %Y", "%d %B %Y",
        "%b %d, %Y", "%B %d, %Y", "%d-%b-%Y", "%Y/%m/%d", "%d %b, %Y",
    ):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue

    # Relative dates like "3 days ago", "Today", "Yesterday"
    today = date.today()
    sl = s.lower()
    if "today" in sl or "just now" in sl or "hour" in sl:
        return today.strftime("%Y-%m-%d")
    if "yesterday" in sl:
        return (today - timedelta(days=1)).strftime("%Y-%m-%d")
    m_days = re.search(r"(\d+)\s*\+?\s*day", sl)
    if m_days:
        return (today - timedelta(days=min(int(m_days.group(1)), 30))).strftime("%Y-%m-%d")
    m_weeks = re.search(r"(\d+)\s*\+?\s*week", sl)
    if m_weeks:
        return (today - timedelta(days=min(int(m_weeks.group(1)) * 7, 30))).strftime("%Y-%m-%d")

    return fallback_date


# ---------------------------------------------------------------------------
# Sector / Industry Classification
# ---------------------------------------------------------------------------
SECTOR_RULES: List[Tuple[str, re.Pattern]] = [
    (
        "NGO & Social Impact",
        re.compile(
            r"\b(?:ngo|non[- ]?profit|not[- ]for[- ]profit|foundation|trust|social\s+impact|"
            r"social\s+sector|csr|development\s+sector|livelihood|grassroots|rural\s+development|"
            r"unicef|undp|oxfam|pratham|cry\b|smile\s+foundation|piramal\s+foundation|azim\s+premji|"
            r"monitoring\s+(?:and|&)\s+evaluation|m&e|community\s+outreach|humanitarian|welfare)\b",
            re.I,
        ),
    ),
    (
        "Public Policy & Think Tanks",
        re.compile(
            r"\b(?:public\s+policy|think\s+tank|governance|geopolitical|international\s+relations|"
            r"diplomacy|foreign\s+policy|legislative|parliament|niti\s+aayog|policy\s+research|"
            r"advocacy|regulatory\s+affairs|government\s+advisory|political\s+risk)\b",
            re.I,
        ),
    ),
    (
        "Sports & Wellness",
        re.compile(
            r"\b(?:sports\s+management|sports\s+coordinator|physical\s+education|athletics|"
            r"fitness|wellness|sports\s+science|coaching|coach|stadium|tournament|league|"
            r"sports\s+analytics|sports\s+academy|olympic|khelo|gymnasium|yoga\s+instructor)\b",
            re.I,
        ),
    ),
    (
        "Libraries, Archives & KM",
        re.compile(
            r"\b(?:librarian|library|archivist|archive|archives|museum|curatorial|curator|"
            r"metadata|cataloging|cataloguing|knowledge\s+management|records\s+management|"
            r"information\s+science|manuscript|heritage|digital\s+repository|taxonomy|koha|dspace)\b",
            re.I,
        ),
    ),
    (
        "Film, OTT & Entertainment",
        re.compile(
            r"\b(?:film|cinema|ott|netflix|amazon\s+prime|hotstar|production\s+house|scriptwriter|"
            r"screenplay|video\s+editor|post[- ]production|vfx|documentary|animation|broadcast|"
            r"television|entertainment|podcast\s+producer|cinematography|storyboard)\b",
            re.I,
        ),
    ),
    (
        "AI, Data & Localization",
        re.compile(
            r"\b(?:ai\s+trainer|prompt\s+engineer|data\s+annotat|rlhf|llm|computational\s+linguist|"
            r"nlp|natural\s+language|localization|localisation|translation|translator|transcreation|"
            r"subtitling|linguist|speech\s+data|ai\s+ethics|language\s+specialist|bilingual)\b",
            re.I,
        ),
    ),
    (
        "EdTech & Education",
        re.compile(
            r"\b(?:edtech|education|curriculum|instructional\s+design|pedagogy|e-?learning|"
            r"academic\s+content|teacher|teaching|faculty|school|university|college|lms|"
            r"learning\s+and\s+development|subject\s+matter\s+expert|sme\b|byju|unacademy|"
            r"upgrad|coursera|physicswallah|vedantu|allen|pearson|oxford\s+university\s+press)\b",
            re.I,
        ),
    ),
    (
        "Media & Publishing",
        re.compile(
            r"\b(?:journalist|journalism|reporter|sub[- ]?editor|newsroom|newspaper|editorial|"
            r"publishing|publisher|book\s+editor|copyeditor|copy\s+editor|proofreader|magazine|"
            r"digital\s+media|fact[- ]?check|penguin|harpercollins|springer|elsevier|wiley|"
            r"sage\s+publishing|taylor\s*&\s*francis|times\s+of\s+india|hindu|telegraph|anandabazar)\b",
            re.I,
        ),
    ),
    (
        "PR, Advertising & Marketing",
        re.compile(
            r"\b(?:public\s+relations|\bpr\b|advertising|ad\s+agency|brand\s+communications|"
            r"corporate\s+communications|social\s+media|digital\s+marketing|copywriter|"
            r"seo\s+content|marketing\s+communications|media\s+relations|campaign|ogilvy|edelman|"
            r"ketchum|weber\s+shandwick|dentsu|publicis|wpp)\b",
            re.I,
        ),
    ),
    (
        "BFSI & Economic Analytics",
        re.compile(
            r"\b(?:economist|economic\s+research|macroeconomic|econometrics|banking|bfsi|"
            r"fintech|financial\s+research|equity\s+research|credit\s+rating|crisil|icra|"
            r"capital\s+markets|investment|insurance|actuarial|quantitative\s+analyst|microfinance)\b",
            re.I,
        ),
    ),
    (
        "IT & Consulting",
        re.compile(
            r"\b(?:consulting|consultancy|advisory|deloitte|ey\b|pwc|kpmg|mckinsey|bcg|bain|"
            r"accenture|tcs|infosys|wipro|cognizant|capgemini|tech\s+mahindra|saas|software|"
            r"technical\s+writer|ux\s+writer|it\s+services|analytics\s+consulting|business\s+analyst)\b",
            re.I,
        ),
    ),
]


def infer_sector_industry(
    title: str,
    company: str,
    description: str,
    source_platform: str,
    raw_industry: str = "",
) -> str:
    combined = f"{company} {title} {raw_industry} {(description or '')[:1200]}"
    # DevNetJobsIndia listings are primarily Social Impact / Policy / EdTech
    if source_platform == "DevNetJobsIndia":
        for sector_name in ("Public Policy & Think Tanks", "EdTech & Education", "NGO & Social Impact"):
            pat = dict(SECTOR_RULES)[sector_name]
            if pat.search(combined):
                return sector_name
        return "NGO & Social Impact"

    scores: List[Tuple[int, str]] = []
    title_co = f"{company} {title} {raw_industry}"
    for sector_name, pat in SECTOR_RULES:
        hits_title = len(pat.findall(title_co))
        hits_desc = len(pat.findall((description or "")[:1200]))
        score = hits_title * 3 + min(hits_desc, 5)
        if score > 0:
            scores.append((score, sector_name))

    if scores:
        scores.sort(key=lambda x: x[0], reverse=True)
        return scores[0][1]
    return "Corporate & Operations"


# ---------------------------------------------------------------------------
# Multi-Department Scoring Engine (Reads config/department_skill_map.json)
# ---------------------------------------------------------------------------
def _compile_term_regex(term: str) -> Optional[re.Pattern]:
    t = (term or "").strip()
    if len(t) < 2:
        return None
    escaped = re.escape(t)
    # Allow flexible whitespace/hyphens inside multi-word terms
    escaped = re.sub(r"\\ ", r"[\\s\\-/]+", escaped)
    # Guard boundaries carefully (especially for short acronyms like PR, IR, R, AI, UX, M&E)
    prefix = r"(?<![A-Za-z0-9])"
    suffix = r"(?![A-Za-z0-9])"
    try:
        return re.compile(f"{prefix}{escaped}{suffix}", re.I)
    except re.error:
        return None


def _normalize_dept_name(name: str) -> Optional[str]:
    if not name:
        return None
    s = name.strip()
    if s in CANONICAL_NAME_TO_KEY:
        return s
    if s in CANONICAL_KEY_TO_NAME:
        return CANONICAL_KEY_TO_NAME[s]
    sl = s.lower()
    for canon, fkey in CANONICAL_DEPARTMENTS:
        if sl == canon.lower() or sl == fkey.lower():
            return canon
    return None


class MultiDepartmentScorer:
    """Scores every job 0-100 across all 15 JU Faculty of Arts departments."""

    def __init__(self, skill_map: Dict[str, Any]):
        self.skill_map = skill_map
        self.dept_profiles: Dict[str, Dict[str, Any]] = {}
        self.compiled_depts: Dict[str, Dict[str, List[Tuple[str, re.Pattern]]]] = {}
        self.compiled_clusters: List[Dict[str, Any]] = []
        self._build_index()

    def _build_index(self) -> None:
        raw_depts = self.skill_map.get("departments", [])
        if isinstance(raw_depts, dict):
            raw_depts = list(raw_depts.values())

        for d in raw_depts:
            if not isinstance(d, dict):
                continue
            canon = _normalize_dept_name(d.get("name") or d.get("filter_key") or "")
            if not canon:
                continue
            self.dept_profiles[canon] = d

            scoring_terms = d.get("scoring_terms") or {}
            # Use crisp, curated scoring_terms (avoid splitting verbose core_skills sentences into generic words!)
            primary_titles = list(dict.fromkeys(
                (scoring_terms.get("primary_titles") or [])
                + [jt for jt in (d.get("job_titles") or []) if len(jt) <= 45]
            ))
            strong_skills = list(dict.fromkeys(
                (scoring_terms.get("strong_skills") or [])
                + [tm for tm in (d.get("tools_and_methods") or []) if len(tm) <= 32]
            ))
            adjacent_skills = list(dict.fromkeys(
                scoring_terms.get("adjacent_skills") or []
            ))

            self.compiled_depts[canon] = {
                "primary_titles": self._compile_list(primary_titles, split_compound=False),
                "strong_skills": self._compile_list(strong_skills, split_compound=False),
                "adjacent_skills": self._compile_list(adjacent_skills, split_compound=False),
            }

        # Ensure all 15 canonical departments exist in index even if config had any omission
        for canon, _ in CANONICAL_DEPARTMENTS:
            self.compiled_depts.setdefault(
                canon, {"primary_titles": [], "strong_skills": [], "adjacent_skills": []}
            )

        # Compile cross-department clusters
        for cl in self.skill_map.get("cross_department_clusters", []) or []:
            if not isinstance(cl, dict):
                continue
            cl_depts = []
            for dn in cl.get("departments", []) or []:
                norm = _normalize_dept_name(dn)
                if norm and norm not in cl_depts:
                    cl_depts.append(norm)
            if not cl_depts:
                continue
            self.compiled_clusters.append({
                "label": cl.get("label", ""),
                "departments": cl_depts,
                "role_patterns": self._compile_list(cl.get("role_patterns") or []),
                "skill_signals": self._compile_list(cl.get("skill_signals") or []),
            })

    @staticmethod
    def _compile_list(terms: Iterable[str], split_compound: bool = True) -> List[Tuple[str, re.Pattern]]:
        out: List[Tuple[str, re.Pattern]] = []
        seen: Set[str] = set()
        for raw in terms:
            if not raw or not isinstance(raw, str):
                continue
            clean = raw.strip()
            low = clean.lower()
            if low in seen or len(clean) < 2:
                continue
            seen.add(low)
            pat = _compile_term_regex(clean)
            if pat is not None:
                out.append((clean, pat))
                if split_compound and any(sep in clean for sep in (" & ", " / ", ", ")):
                    parts = re.split(r"\s*(?:&|/|,)\s*", clean)
                    for part in parts:
                        part = part.strip()
                        if len(part) >= 5 and part.lower() not in seen:
                            seen.add(part.lower())
                            sub_pat = _compile_term_regex(part)
                            if sub_pat is not None:
                                out.append((clean, sub_pat))
        return out

    def score_job(
        self,
        title: str,
        description: str,
        company: str = "",
        sector: str = "",
        source_platform: str = "",
    ) -> Dict[str, Any]:
        t_text = f"{title or ''}"
        d_text = f"{title or ''} {company or ''} {sector or ''} {description or ''}"

        raw_scores: Dict[str, float] = {canon: 0.0 for canon, _ in CANONICAL_DEPARTMENTS}
        dept_matched_skills: Dict[str, List[str]] = {canon: [] for canon, _ in CANONICAL_DEPARTMENTS}
        dept_title_hits: Dict[str, int] = {canon: 0 for canon, _ in CANONICAL_DEPARTMENTS}

        # 1. Per-department direct title, syllabus skill, and adjacent function scoring
        for canon, buckets in self.compiled_depts.items():
            title_score = 0.0
            skill_score = 0.0
            adj_score = 0.0
            matched_labels: List[str] = []
            seen_labels: Set[str] = set()

            # Primary titles
            title_hits = 0
            desc_title_hits = 0
            for label, pat in buckets["primary_titles"]:
                if pat.search(t_text):
                    title_hits += 1
                    if label.lower() not in seen_labels:
                        seen_labels.add(label.lower())
                elif pat.search(d_text):
                    desc_title_hits += 1
            if title_hits > 0:
                title_score += min(52.0, 30.0 + (title_hits - 1) * 11.0)
                dept_title_hits[canon] += title_hits
            if desc_title_hits > 0:
                title_score += min(18.0, desc_title_hits * 7.0)

            # Strong syllabus skills & tools
            strong_title_hits = 0
            strong_desc_hits = 0
            for label, pat in buckets["strong_skills"]:
                if pat.search(t_text):
                    strong_title_hits += 1
                    if label.lower() not in seen_labels:
                        seen_labels.add(label.lower())
                        matched_labels.append(label)
                elif pat.search(d_text):
                    strong_desc_hits += 1
                    if label.lower() not in seen_labels:
                        seen_labels.add(label.lower())
                        matched_labels.append(label)

            skill_score += min(24.0, strong_title_hits * 12.0)
            skill_score += min(34.0, strong_desc_hits * 6.5)

            # Adjacent skills / functions
            adj_title_hits = 0
            adj_desc_hits = 0
            for label, pat in buckets["adjacent_skills"]:
                if pat.search(t_text):
                    adj_title_hits += 1
                    if label.lower() not in seen_labels:
                        seen_labels.add(label.lower())
                        matched_labels.append(label)
                elif pat.search(d_text):
                    adj_desc_hits += 1
                    if label.lower() not in seen_labels:
                        seen_labels.add(label.lower())
                        matched_labels.append(label)

            adj_score += min(14.0, adj_title_hits * 7.0)
            adj_score += min(18.0, adj_desc_hits * 3.5)

            raw_scores[canon] += title_score + skill_score + adj_score
            dept_matched_skills[canon] = matched_labels

        # 2. Cross-department cluster synergy (prevents rigid 1-to-1 siloing!)
        cluster_skills_matched: List[str] = []
        for cl in self.compiled_clusters:
            role_title_hits = sum(1 for _, p in cl["role_patterns"] if p.search(t_text))
            role_desc_hits = sum(1 for _, p in cl["role_patterns"] if p.search(d_text))
            sig_hits = []
            for label, p in cl["skill_signals"]:
                if p.search(d_text):
                    sig_hits.append(label)

            cluster_strength = 0.0
            if role_title_hits > 0:
                cluster_strength += min(16.0, 10.0 + (role_title_hits - 1) * 4.0)
            elif role_desc_hits > 0:
                cluster_strength += min(9.0, role_desc_hits * 4.5)
            if len(sig_hits) >= 2:
                cluster_strength += min(12.0, len(sig_hits) * 3.5)
            elif len(sig_hits) == 1 and role_title_hits > 0:
                cluster_strength += 4.0

            if cluster_strength >= 8.0:
                cluster_skills_matched.extend(sig_hits[:3])
                # Grant cluster synergy to core cluster depts (top 3) AND any cluster dept with real direct evidence
                for idx, dn in enumerate(cl["departments"]):
                    if idx < 3 or raw_scores[dn] >= 12.0:
                        factor = 1.0 if idx == 0 else (0.88 if idx <= 2 else 0.72)
                        raw_scores[dn] += cluster_strength * factor

        # 3. Domain-specific linguistic / specialty precision boosts (prevents dilution of niche depts)
        low_title = t_text.lower()
        low_all = d_text.lower()
        if re.search(r"\b(?:bengali|bangla)\b", low_title):
            raw_scores["Bengali"] += 30.0
            raw_scores["Comparative Literature"] += 12.0
            raw_scores["Linguistics"] += 10.0
        elif re.search(r"\b(?:bengali|bangla)\b", low_all):
            raw_scores["Bengali"] += 16.0

        if re.search(r"\bsanskrit\b", low_title):
            raw_scores["Sanskrit"] += 32.0
            raw_scores["History"] += 10.0
            raw_scores["Philosophy"] += 10.0
        elif re.search(r"\b(?:sanskrit|indology|vedic|manuscript)\b", low_all):
            raw_scores["Sanskrit"] += 18.0

        if re.search(r"\b(?:comparative\s+literature|literary|publishing|book\s+editor|book\s+publish|editorial\s+assistant|editorial\s+associate|editorial\s+coordinator|proofread|copy\s*editor|subtitl|transcreation|cultural\s+curator|arts\s+curator|multilingual\s+content|bilingual\s+editor)\b", low_title):
            raw_scores["Comparative Literature"] += 28.0
            raw_scores["English"] += 10.0
        elif re.search(r"\b(?:publishing\s+house|literary|subtitl|transcreation|translation|book\s+production|cross[- ]cultural|cultural\s+criticism|comparative\s+literature)\b", low_all):
            raw_scores["Comparative Literature"] += 14.0

        if re.search(r"\b(?:history|historian|historical|archivist|museum|heritage|curatorial|curator|fact[- ]?check|epigraphy|numismatics|archaeolog)\b", low_title):
            raw_scores["History"] += 30.0
            raw_scores["Library & Information Science"] += 8.0
        elif re.search(r"\b(?:archival\s+research|historical\s+research|museum|heritage\s+conservation|historiography|primary\s+source)\b", low_all):
            raw_scores["History"] += 16.0

        if re.search(r"\b(?:physical\s+education|sports|athletic|coach|coaching|fitness|wellness|khelo|pe\s+teacher|b\.?p\.?ed|m\.?p\.?ed)\b", low_title):
            raw_scores["Physical Education & Sports Science"] += 28.0
            raw_scores["Education"] += 8.0

        if re.search(r"\b(?:librarian|library|catalogu|cataloging|metadata|koha|dspace|blisc|mlisc)\b", low_title):
            raw_scores["Library & Information Science"] += 28.0
            raw_scores["History"] += 8.0

        if re.search(r"\b(?:film|cinema|ott|video\s+editor|scriptwriter|screenplay|documentary|vfx|cinematograph)\b", low_title):
            raw_scores["Film Studies"] += 26.0
            raw_scores["Journalism & Mass Communication"] += 10.0

        if re.search(r"\b(?:linguist|computational\s+linguist|phonetics|nlp|localization|localisation|translator|translation|annotation|prompt\s+engineer)\b", low_title):
            raw_scores["Linguistics"] += 24.0
            raw_scores["Comparative Literature"] += 12.0

        if re.search(r"\b(?:ai\s+ethics|ethics|philosoph|logic|critical\s+reasoning|argumentation|rlhf|ai\s+trainer)\b", low_title):
            raw_scores["Philosophy"] += 24.0

        if re.search(r"\b(?:economist|economic|econometric|macroeconomic|microeconomic)\b", low_title):
            raw_scores["Economics"] += 26.0

        if re.search(r"\b(?:international\s+relations|geopolitic|diploma|foreign\s+policy|public\s+policy|policy\s+analyst|policy\s+research)\b", low_title):
            raw_scores["International Relations"] += 24.0

        if re.search(r"\b(?:journalist|reporter|sub[- ]?editor|newsroom|news\s+anchor|public\s+relations|\bpr\b|mass\s+comm)\b", low_title):
            raw_scores["Journalism & Mass Communication"] += 26.0

        if re.search(r"\b(?:curriculum|instructional\s+design|pedagog|edtech|teaching\s+fellow|academic\s+counsel|b\.?ed|m\.?ed)\b", low_title):
            raw_scores["Education"] += 22.0

        if re.search(r"\b(?:sociolog|social\s+research|ethnograph|csr|monitoring\s+(?:and|&)\s+evaluation|m&e|community\s+outreach|livelihood|ngo|mobiliser|social\s+worker)\b", low_title):
            raw_scores["Sociology"] += 22.0

        if source_platform == "DevNetJobsIndia":
            # Social/dev sector postings have inherent multi-dept resonance across Social Sciences & Education
            for dn in ("Sociology", "International Relations", "Economics", "Education"):
                if raw_scores[dn] > 8:
                    raw_scores[dn] += 6.0

        # 4. Normalize scores to 0-98 range with realistic spread
        norm_scores: Dict[str, int] = {}
        for canon, val in raw_scores.items():
            if val <= 0:
                norm_scores[canon] = 0
            else:
                # Smooth saturation curve: 45 raw -> ~58, 75 raw -> ~82, 110+ raw -> 95-98
                scaled = int(round(min(98.0, (val / (val + 38.0)) * 116.0)))
                norm_scores[canon] = max(1, min(98, scaled))

        # Rank departments: score desc, title hits desc, canonical order
        ranked = sorted(
            CANONICAL_DEPARTMENTS,
            key=lambda item: (norm_scores[item[0]], dept_title_hits[item[0]], raw_scores[item[0]]),
            reverse=True,
        )
        primary_dept, _ = ranked[0]
        primary_score = norm_scores[primary_dept]

        # Select cross-eligible secondary departments (non-rigid, thoughtful threshold)
        elig_floor = max(36, int(primary_score * 0.56))
        secondary_list: List[str] = []
        for canon, _ in ranked[1:]:
            sc = norm_scores[canon]
            if sc >= elig_floor and raw_scores[canon] >= 16.0:
                secondary_list.append(canon)
            if len(secondary_list) >= 5:
                break

        # Build exact 15-key department_tiers dict
        dept_tiers: Dict[str, str] = {}
        secondary_set = set(secondary_list)
        for canon, fkey in CANONICAL_DEPARTMENTS:
            if canon == primary_dept:
                dept_tiers[fkey] = "Primary"
            elif canon in secondary_set:
                dept_tiers[fkey] = "Eligible"
            else:
                dept_tiers[fkey] = ""

        # Build matched_syllabus_skills (3-6 clean specific skills)
        skills_out: List[str] = []
        seen_sk: Set[str] = set()

        def _add_skill(sk: str) -> None:
            s = (sk or "").strip()
            if not s or len(s) < 3:
                return
            low = s.lower()
            if low in seen_sk:
                return
            seen_sk.add(low)
            # Title-case cleanly if lowercase
            display = s if any(c.isupper() for c in s) else s.title()
            skills_out.append(display)

        # Priority 1: Directly matched skills from primary department
        for sk in dept_matched_skills.get(primary_dept, []):
            _add_skill(sk)
            if len(skills_out) >= 4:
                break

        # Priority 2: Directly matched skills from top secondary departments
        for sec in secondary_list[:2]:
            for sk in dept_matched_skills.get(sec, []):
                _add_skill(sk)
                if len(skills_out) >= 5:
                    break
            if len(skills_out) >= 5:
                break

        # Priority 3: Matched cluster skill signals
        for sk in cluster_skills_matched:
            _add_skill(sk)
            if len(skills_out) >= 6:
                break

        # Priority 4: If fewer than 3 skills matched (e.g. terse JD), add primary dept's core skills
        if len(skills_out) < 3:
            prof = self.dept_profiles.get(primary_dept, {})
            for sk in (prof.get("core_skills") or []) + (prof.get("tools_and_methods") or []):
                _add_skill(sk)
                if len(skills_out) >= 4:
                    break

        return {
            "primary_department": primary_dept,
            "secondary_departments": ", ".join(secondary_list),
            "relevance_score_primary": primary_score,
            "matched_syllabus_skills": ", ".join(skills_out[:6]),
            "department_tiers": dept_tiers,
            "all_dept_scores": norm_scores,
        }


# ---------------------------------------------------------------------------
# DevNetJobsIndia Public Scraper (Zero Paid APIs, Polite Requests)
# ---------------------------------------------------------------------------
DEVNET_BASE_URL = "https://devnetjobsindia.org/"
CAPTCHA_MARKERS = (
    "captcha", "cf-turnstile", "g-recaptcha", "hcaptcha",
    "verify you are human", "access denied", "attention required! | cloudflare",
)


def _has_captcha_or_block(resp: requests.Response) -> bool:
    if resp.status_code in (403, 429, 503):
        return True
    low = (resp.text or "")[:6000].lower()
    return any(m in low for m in CAPTCHA_MARKERS)


def scrape_devnetjobsindia(max_details: int = 45) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    """Politely scrape public NGO/Policy/CSR/Education/Research jobs from devnetjobsindia.org."""
    logger.info("Starting polite public scrape of %s (max %d details)...", DEVNET_BASE_URL, max_details)
    session = requests.Session()
    session.headers.update({
        "User-Agent": USER_AGENT,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-IN,en-US;q=0.9,en;q=0.8",
    })

    meta: Dict[str, Any] = {
        "discovered_links": 0,
        "detail_pages_fetched": 0,
        "jobs_extracted": 0,
        "skipped_senior_prefilter": 0,
        "errors": [],
    }
    listings: List[Dict[str, Any]] = []
    seen_urls: Set[str] = set()

    # Fetch public index pages (homepage + standard ASP.NET job list pages if reachable)
    index_urls = [
        DEVNET_BASE_URL,
        urljoin(DEVNET_BASE_URL, "Default.aspx"),
        urljoin(DEVNET_BASE_URL, "JobList.aspx"),
        urljoin(DEVNET_BASE_URL, "search_jobs.aspx"),
    ]
    fetched_index = False
    for idx_url in index_urls:
        try:
            resp = session.get(idx_url, timeout=20)
            if _has_captcha_or_block(resp):
                logger.warning("DevNetJobsIndia %s returned status %s / gate; stopping politely.", idx_url, resp.status_code)
                meta["errors"].append(f"{idx_url}: HTTP {resp.status_code} or anti-bot gate")
                break
            if resp.status_code != 200:
                continue
            fetched_index = True
            soup = BeautifulSoup(resp.text, "html.parser")

            # Discover job detail anchors (JobDescription.aspx?Job_Id=... or similar)
            for a in soup.find_all("a", href=True):
                href = a["href"].strip()
                if not re.search(r"(?:JobDescription|job_description|jobdetail|Job_Id=|JobId=|/jobs?/\d)", href, re.I):
                    continue
                full_url = urljoin(idx_url, href)
                canon = canonicalize_url(full_url)
                if not canon or canon in seen_urls:
                    continue
                seen_urls.add(canon)

                title_text = clean_raw_text(a.get_text(" ", strip=True))
                # Try extracting sibling org/location/closing date from enclosing table row or div
                parent_row = a.find_parent(["tr", "div", "li"])
                row_text = clean_raw_text(parent_row.get_text(" | ", strip=True)) if parent_row else ""

                org_hint = ""
                loc_hint = ""
                date_hint = ""
                if parent_row and parent_row.name == "tr":
                    tds = [clean_raw_text(td.get_text(" ", strip=True)) for td in parent_row.find_all("td")]
                    if len(tds) >= 2:
                        if not title_text:
                            title_text = tds[0]
                        for td_val in tds[1:]:
                            if re.search(r"\b20\d{2}\b", td_val) and not date_hint:
                                date_hint = td_val
                            elif not org_hint and td_val != title_text and len(td_val) > 2:
                                org_hint = td_val
                            elif not loc_hint and td_val != title_text and td_val != org_hint:
                                loc_hint = td_val

                listings.append({
                    "url": full_url,
                    "title_hint": title_text,
                    "org_hint": org_hint,
                    "loc_hint": loc_hint,
                    "date_hint": date_hint,
                    "row_text": row_text,
                })

            time.sleep(random.uniform(1.0, 1.8))
            if len(listings) >= max_details * 2:
                break
        except Exception as exc:
            logger.warning("DevNetJobsIndia index %s error: %s", idx_url, exc)
            meta["errors"].append(f"{idx_url}: {exc}")

    meta["discovered_links"] = len(listings)
    logger.info("DevNetJobsIndia discovered %d candidate job links.", len(listings))
    if not fetched_index or not listings:
        return [], meta

    # Pre-filter obvious senior titles so our 45 detail fetches go to junior/associate/fellowship roles
    filtered_candidates: List[Dict[str, Any]] = []
    for item in listings:
        th = item["title_hint"]
        if th:
            is_sen, _ = is_senior_or_ineligible(th, "")
            if is_sen:
                meta["skipped_senior_prefilter"] += 1
                continue
        filtered_candidates.append(item)

    results: List[Dict[str, Any]] = []
    consecutive_errors = 0
    for item in filtered_candidates[:max_details]:
        if consecutive_errors >= 5:
            logger.warning("DevNetJobsIndia hit 5 consecutive detail errors; stopping politely.")
            break
        url = item["url"]
        try:
            time.sleep(random.uniform(1.0, 1.9))
            resp = session.get(url, timeout=20)
            if _has_captcha_or_block(resp):
                logger.warning("DevNetJobsIndia detail page blocked (%s); stopping politely.", resp.status_code)
                meta["errors"].append(f"detail block HTTP {resp.status_code}")
                break
            if resp.status_code != 200:
                consecutive_errors += 1
                continue

            consecutive_errors = 0
            meta["detail_pages_fetched"] += 1
            soup = BeautifulSoup(resp.text, "html.parser")

            # Collect mailto links BEFORE stripping tags
            mailto_emails: List[str] = []
            for ma in soup.find_all("a", href=True):
                mh = ma["href"].strip()
                if mh.lower().startswith("mailto:"):
                    addr = mh[7:].split("?", 1)[0].strip()
                    if addr:
                        mailto_emails.append(addr)

            # Extract structured fields by common ASP.NET span IDs or label patterns
            def _find_by_id_hint(hints: Tuple[str, ...]) -> str:
                for h in hints:
                    el = soup.find(id=re.compile(h, re.I))
                    if el:
                        val = clean_raw_text(el.get_text(" ", strip=True))
                        if val:
                            return val
                return ""

            title = (
                _find_by_id_hint(("lblJobTitle", "JobTitle", "lblTitle", "Title"))
                or (clean_raw_text(soup.find("h1").get_text(" ", strip=True)) if soup.find("h1") else "")
                or (clean_raw_text(soup.find("h2").get_text(" ", strip=True)) if soup.find("h2") else "")
                or item["title_hint"]
            )
            company = (
                _find_by_id_hint(("lblOrg", "Organization", "Company", "lblEmployer"))
                or item["org_hint"]
            )
            location = (
                _find_by_id_hint(("lblLocation", "Location", "City", "Place"))
                or item["loc_hint"]
            )
            posted = (
                _find_by_id_hint(("lblPosted", "PostedDate", "PostDate", "DatePosted"))
                or item["date_hint"]
            )
            desc_el = (
                soup.find(id=re.compile(r"(?:lblJobDesc|JobDesc|Description|lblDetails|divJob|pnlJob|ContentPlaceHolder)", re.I))
                or soup.find("main")
                or soup.find("article")
                or soup.body
            )
            raw_desc = desc_el.get_text(" ", strip=True) if desc_el else soup.get_text(" ", strip=True)
            desc_clean = clean_raw_text(raw_desc)

            # Fallback regex parsing of labels from full page text if ASP.NET IDs differed
            if not company:
                m_org = re.search(r"(?:Organization|Organisation|Company|Employer)\s*[:\-]\s*([^\n|]{2,90}?)(?:\s{2,}|Location|City|Apply|Last\s+Date|Job\s+Description|$)", desc_clean, re.I)
                if m_org:
                    company = m_org.group(1).strip(" :-|")
            if not location:
                m_loc = re.search(r"(?:Location|Duty\s+Station|City|Place\s+of\s+Posting)\s*[:\-]\s*([^\n|]{2,70}?)(?:\s{2,}|Apply|Last\s+Date|Closing|Job\s+Description|Organization|$)", desc_clean, re.I)
                if m_loc:
                    location = m_loc.group(1).strip(" :-|")
            if not posted:
                m_dt = re.search(r"(?:Posted\s+On|Date\s+Posted|Published)\s*[:\-]\s*([0-9A-Za-z,\-\/\s]{6,22})", desc_clean, re.I)
                if m_dt:
                    posted = m_dt.group(1).strip()

            # Clean title/company fallbacks
            title = re.sub(r"^(?:Job\s+Title|Position)\s*[:\-]\s*", "", title, flags=re.I).strip()
            if not title or len(title) < 3:
                title = item["title_hint"]
            if not company or len(company) < 2:
                company = "Development Sector Organization (DevNetJobsIndia)"
            if not location:
                location = "India"

            # Keep raw HTML text for email extraction too (in case email is in text outside desc_el)
            full_page_text = clean_raw_text(soup.get_text(" ", strip=True))
            hr_email = extract_emails_from_text(full_page_text, extra_emails=mailto_emails)

            results.append({
                "company_name": company[:120],
                "job_title": title[:160],
                "description": desc_clean[:6000],
                "job_url": url,
                "source_platform": "DevNetJobsIndia",
                "location": location[:100],
                "is_remote": bool(re.search(r"\b(?:remote|work\s+from\s+home|wfh)\b", f"{location} {title}", re.I)),
                "date_posted": posted,
                "emails": hr_email,
                "company_url": "",
                "company_industry": "NGO & Social Impact",
                "query_used": "devnetjobsindia_public_listings",
            })
        except Exception as exc:
            consecutive_errors += 1
            meta["errors"].append(f"{url}: {exc}")
            logger.debug("DevNetJobsIndia detail error %s: %s", url, exc)

    meta["jobs_extracted"] = len(results)
    logger.info("DevNetJobsIndia extracted %d jobs (%d with HR email).",
                len(results), sum(1 for r in results if r.get("emails")))
    return results, meta


# ---------------------------------------------------------------------------
# python-jobspy Multi-Platform Scraper
# ---------------------------------------------------------------------------
def load_skill_map() -> Dict[str, Any]:
    if not CONFIG_SKILL_MAP_PATH.exists():
        raise FileNotFoundError(
            f"Missing {CONFIG_SKILL_MAP_PATH}. Ensure Step 1 (@curriculum) has completed first."
        )
    with open(CONFIG_SKILL_MAP_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


def build_query_plan(skill_map: Dict[str, Any]) -> List[Tuple[str, str, bool]]:
    """Merge curated queries from department_skill_map.json with built-in 15-dept queries."""
    plan: List[Tuple[str, str, bool]] = []
    seen: Set[Tuple[str, str, bool]] = set()

    hubs = [
        ("Kolkata, West Bengal", False),
        ("Bengaluru, Karnataka", False),
        ("New Delhi, Delhi", False),
        ("Mumbai, Maharashtra", False),
        ("Hyderabad, Telangana", False),
        ("Pune, Maharashtra", False),
        ("India", True),
    ]

    # 1. Start with built-in matrix (guarantees every one of 15 depts + Kolkata priority)
    for term, loc, is_rem, _ in BUILTIN_QUERY_SPECS:
        key = (term.lower().strip(), loc.lower().strip(), is_rem)
        if key not in seen:
            seen.add(key)
            plan.append((term, loc, is_rem))

    # 2. Add unique queries from department_skill_map.json['scrape_queries']
    raw_queries = skill_map.get("scrape_queries") or []
    hub_idx = 0
    for q in raw_queries:
        term = ""
        loc = ""
        is_rem = False
        if isinstance(q, str):
            term = q.strip()
        elif isinstance(q, dict):
            term = str(q.get("query") or q.get("search_term") or q.get("keywords") or "").strip()
            loc_val = q.get("locations") or q.get("location") or ""
            if isinstance(loc_val, list) and loc_val:
                loc = str(loc_val[0]).strip()
            elif isinstance(loc_val, str):
                loc = loc_val.strip()
            is_rem = bool(q.get("is_remote", False))

        if not term:
            continue
        if not loc:
            loc, is_rem = hubs[hub_idx % len(hubs)]
            hub_idx += 1
        elif loc.lower() == "remote":
            loc, is_rem = "India", True

        key = (term.lower(), loc.lower(), is_rem)
        if key not in seen and len(plan) < 44:
            seen.add(key)
            plan.append((term, loc, is_rem))

    return plan


def _df_to_raw_records(df: pd.DataFrame, platform_override: str, query_used: str) -> List[Dict[str, Any]]:
    records: List[Dict[str, Any]] = []
    if df is None or df.empty:
        return records

    for _, row in df.iterrows():
        site_val = str(row.get("site") or platform_override or "").strip().lower()
        platform = PLATFORM_DISPLAY_MAP.get(site_val, platform_override.title())

        title = clean_raw_text(row.get("title", ""))
        company = clean_raw_text(row.get("company", ""))
        if not title or not company:
            continue

        job_url = str(row.get("job_url_direct") or row.get("job_url") or "").strip()
        if not job_url or job_url.lower() == "nan":
            job_url = str(row.get("job_url") or "").strip()
        if not job_url.startswith(("http://", "https://")):
            continue

        raw_desc = row.get("description", "")
        desc_clean = clean_raw_text(raw_desc)
        raw_emails = row.get("emails", None)
        extracted_email = extract_emails_from_text(
            f"{raw_desc if isinstance(raw_desc, str) else ''} {desc_clean}",
            extra_emails=raw_emails,
        )

        raw_loc = row.get("location", "")
        is_rem = row.get("is_remote", False)
        if isinstance(is_rem, float) and pd.isna(is_rem):
            is_rem = False

        comp_url = str(row.get("company_url_direct") or row.get("company_url") or "").strip()
        if comp_url.lower() == "nan":
            comp_url = ""

        comp_ind = str(row.get("company_industry") or "").strip()
        if comp_ind.lower() == "nan":
            comp_ind = ""

        records.append({
            "company_name": company[:120],
            "job_title": title[:160],
            "description": desc_clean[:6000],
            "job_url": job_url,
            "source_platform": platform,
            "location": "" if (isinstance(raw_loc, float) and pd.isna(raw_loc)) else str(raw_loc)[:100],
            "is_remote": bool(is_rem),
            "date_posted": "" if pd.isna(row.get("date_posted", None)) else str(row.get("date_posted", "")),
            "emails": extracted_email,
            "company_url": comp_url,
            "company_industry": comp_ind,
            "query_used": query_used,
        })
    return records


def save_raw_checkpoint(records: List[Dict[str, Any]], path: Path = RAW_CHECKPOINT_PATH) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [
        "company_name", "job_title", "description", "job_url", "source_platform",
        "location", "is_remote", "date_posted", "emails", "company_url",
        "company_industry", "query_used",
    ]
    with open(path, "w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        for r in records:
            writer.writerow(r)


def load_raw_checkpoint(path: Path = RAW_CHECKPOINT_PATH) -> List[Dict[str, Any]]:
    if not path.exists():
        return []
    records: List[Dict[str, Any]] = []
    with open(path, "r", encoding="utf-8", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            row["is_remote"] = str(row.get("is_remote", "")).lower() in ("true", "1", "yes")
            records.append(row)
    return records


def scrape_jobspy_platform(
    site: str,
    queries: List[Tuple[str, str, bool]],
    results_wanted: int,
    hours_old: int,
    existing_records: List[Dict[str, Any]],
    max_consecutive_errors: int = 4,
    fetch_linkedin_desc: bool = True,
) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    """Run batched JobSpy queries for one platform with jittered delays & circuit-breaking."""
    try:
        from jobspy import scrape_jobs
    except ImportError as exc:
        logger.error("python-jobspy is not installed: %s", exc)
        return [], {"queries_attempted": 0, "jobs_raw": 0, "errors": [str(exc)]}

    logger.info("=== Scraping platform '%s' (%d queries, results_wanted=%d, hours_old=%d) ===",
                site, len(queries), results_wanted, hours_old)

    platform_records: List[Dict[str, Any]] = []
    meta: Dict[str, Any] = {
        "queries_attempted": 0,
        "queries_succeeded": 0,
        "jobs_raw": 0,
        "errors": [],
        "throttled_early_stop": False,
    }
    consecutive_errors = 0
    zero_streak = 0

    for idx, (term, loc, is_rem) in enumerate(queries, 1):
        if consecutive_errors >= max_consecutive_errors:
            logger.warning("[%s] Stopping early after %d consecutive errors (throttle/block protection).",
                           site, consecutive_errors)
            meta["throttled_early_stop"] = True
            break

        meta["queries_attempted"] += 1
        kwargs: Dict[str, Any] = {
            "site_name": [site],
            "search_term": term,
            "location": loc,
            "results_wanted": results_wanted,
            "hours_old": hours_old,
            "country_indeed": "India",
            "verbose": 0,
        }
        if is_rem:
            kwargs["is_remote"] = True
        if site == "linkedin" and fetch_linkedin_desc:
            kwargs["fetch_description"] = True
        # Naukri handles simple city names better than full "City, State"
        if site == "naukri":
            kwargs["location"] = loc.split(",")[0].strip()

        try:
            df = scrape_jobs(**kwargs)
            recs = _df_to_raw_records(df, site, f"{site}:{term}@{loc}")
            platform_records.extend(recs)
            meta["queries_succeeded"] += 1
            consecutive_errors = 0
            if recs:
                zero_streak = 0
                logger.info("[%s %d/%d] '%s' (%s) -> %d jobs", site, idx, len(queries), term, loc, len(recs))
            else:
                zero_streak += 1
                logger.info("[%s %d/%d] '%s' (%s) -> 0 jobs", site, idx, len(queries), term, loc)
                streak_limit = 4 if site == "glassdoor" else 7
                if zero_streak >= streak_limit and len(platform_records) == 0:
                    logger.warning("[%s] %d consecutive empty queries with 0 total results; moving on cleanly.", site, zero_streak)
                    meta["throttled_early_stop"] = True
                    break
        except Exception as exc:
            consecutive_errors += 1
            err_msg = f"{term}@{loc}: {type(exc).__name__}: {str(exc)[:140]}"
            meta["errors"].append(err_msg)
            logger.warning("[%s %d/%d] Error: %s", site, idx, len(queries), err_msg)

        # Save incremental checkpoint every 4 queries
        if idx % 4 == 0:
            save_raw_checkpoint(existing_records + platform_records)

        # Polite jittered delay (2-5s per spec; slightly longer on LinkedIn)
        if idx < len(queries):
            delay = random.uniform(2.5, 4.8) if site in ("linkedin", "glassdoor") else random.uniform(1.8, 3.6)
            time.sleep(delay)

    meta["jobs_raw"] = len(platform_records)
    save_raw_checkpoint(existing_records + platform_records)
    logger.info("=== Finished '%s': %d raw jobs from %d/%d queries ===",
                site, len(platform_records), meta["queries_succeeded"], meta["queries_attempted"])
    return platform_records, meta


# ---------------------------------------------------------------------------
# Optional Polite Public Company /careers Email Lookup (Bounded, 5s Timeout)
# ---------------------------------------------------------------------------
JOB_BOARD_HOSTS = (
    "linkedin.com", "indeed.com", "naukri.com", "glassdoor.com", "glassdoor.co.in",
    "devnetjobsindia.org", "foundit.in", "shine.com", "internshala.com", "ambitionbox.com",
)


def enrich_emails_from_company_careers(
    scored_jobs: List[Dict[str, Any]],
    url_map: Dict[str, str],
    max_lookups: int = 20,
) -> int:
    """Politely check up to max_lookups public company /careers pages (5s timeout) for HR emails."""
    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT})
    checked_domains: Dict[str, str] = {}
    found_count = 0
    lookups_done = 0

    for job in scored_jobs:
        if job.get("hr_email"):
            continue
        comp_url = url_map.get(job["job_url"], "")
        if not comp_url or not comp_url.startswith(("http://", "https://")):
            continue
        try:
            parsed = urlparse(comp_url)
            host = parsed.netloc.lower()
            if not host or any(jb in host for jb in JOB_BOARD_HOSTS):
                continue
        except Exception:
            continue

        if host in checked_domains:
            if checked_domains[host]:
                job["hr_email"] = checked_domains[host]
                found_count += 1
            continue

        if lookups_done >= max_lookups:
            continue

        lookups_done += 1
        checked_domains[host] = ""
        base = f"{parsed.scheme}://{host}"
        for path in ("/careers", "/contact", "/contact-us"):
            try:
                resp = session.get(base + path, timeout=5)
                if resp.status_code != 200 or _has_captcha_or_block(resp):
                    continue
                soup = BeautifulSoup(resp.text, "html.parser")
                mailtos = [
                    a["href"][7:].split("?", 1)[0].strip()
                    for a in soup.find_all("a", href=True)
                    if a["href"].lower().startswith("mailto:")
                ]
                page_txt = clean_raw_text(soup.get_text(" ", strip=True))
                email = extract_emails_from_text(page_txt, extra_emails=mailtos)
                # Only accept explicit HR/careers/jobs/talent emails from public company pages
                if email and PREFERRED_HR_LOCAL_PATTERNS.search(email.split("@", 1)[0]):
                    checked_domains[host] = email
                    job["hr_email"] = email
                    found_count += 1
                    break
            except Exception:
                continue
        time.sleep(0.5)

    if found_count:
        logger.info("Polite company /careers enrichment discovered %d additional HR emails.", found_count)
    return found_count


# ---------------------------------------------------------------------------
# Processing Pipeline: Clean, Filter, Deduplicate, Score, Export
# ---------------------------------------------------------------------------
def process_and_score_records(
    raw_records: List[Dict[str, Any]],
    skill_map: Dict[str, Any],
    min_relevance_score: int = 30,
    enrich_careers: bool = True,
) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    """Clean, senior-filter, deduplicate, enrich, and score raw job records."""
    scorer = MultiDepartmentScorer(skill_map)
    fallback_date = date.today().strftime("%Y-%m-%d")

    stats_filter = Counter()
    candidates: List[Tuple[Dict[str, Any], str]] = []  # (job_dict, company_url)

    # First pass: inspect real dates to safely avoid local-clock drift issues when filtering stale dates
    parsed_dates: List[date] = []
    today_dt = date.today()
    for rec in raw_records:
        ds = normalize_date_posted(rec.get("date_posted"), "")
        if ds:
            try:
                d_val = datetime.strptime(ds, "%Y-%m-%d").date()
                if d_val <= today_dt:
                    parsed_dates.append(d_val)
            except ValueError:
                pass
    ref_date = max(parsed_dates) if parsed_dates else today_dt
    if abs((today_dt - ref_date).days) <= 10:
        ref_date = today_dt
    fallback_date = ref_date.strftime("%Y-%m-%d")

    for rec in raw_records:
        title = clean_raw_text(rec.get("job_title", ""))
        company = clean_raw_text(rec.get("company_name", ""))
        desc = clean_raw_text(rec.get("description", ""))
        job_url_raw = str(rec.get("job_url", "")).strip()
        job_url = canonicalize_url(job_url_raw)
        platform_raw = str(rec.get("source_platform", "")).strip()
        platform = PLATFORM_DISPLAY_MAP.get(platform_raw.lower(), platform_raw or "Unknown")

        if not title or not company or not job_url:
            stats_filter["missing_required_fields"] += 1
            continue

        # Senior-role & non-Arts filter
        is_sen, reason = is_senior_or_ineligible(title, desc)
        if is_sen:
            stats_filter[f"excluded:{reason.split(':')[0]}"] += 1
            continue

        # Date normalization & future-closing-date / 45-day staleness guard
        date_posted = normalize_date_posted(rec.get("date_posted"), fallback_date)
        try:
            dt_obj = datetime.strptime(date_posted, "%Y-%m-%d").date()
            if dt_obj > ref_date:
                # Closing deadline (e.g. DevNetJobsIndia "Apply by") -> stamp as active today
                date_posted = fallback_date
            elif (ref_date - dt_obj).days > 45:
                stats_filter["excluded:older_than_45d"] += 1
                continue
        except ValueError:
            date_posted = fallback_date

        location_work_mode = format_location_work_mode(
            rec.get("location", ""), rec.get("is_remote", False), title, desc, company=company
        )
        sector = infer_sector_industry(
            title, company, desc, platform, str(rec.get("company_industry", ""))
        )

        score_res = scorer.score_job(
            title=title,
            description=desc,
            company=company,
            sector=sector,
            source_platform=platform,
        )
        if score_res["relevance_score_primary"] < min_relevance_score:
            stats_filter["excluded:low_relevance"] += 1
            continue

        hr_email = extract_emails_from_text(desc, extra_emails=rec.get("emails"))
        contact_li = extract_linkedin_profile_url(desc)
        hr_name = extract_hr_contact_name(desc)

        about_the_job = make_about_the_job(
            desc,
            title=title,
            company=company,
            location=location_work_mode,
            sector=sector,
            matched_skills=score_res["matched_syllabus_skills"],
        )

        job_obj = {
            "job_id": "",
            "company_name": company,
            "sector_industry": sector,
            "job_title": title,
            "about_the_job": about_the_job,
            "job_url": job_url,
            "source_platform": platform,
            "location_work_mode": location_work_mode,
            "date_posted": date_posted,
            "primary_department": score_res["primary_department"],
            "secondary_departments": score_res["secondary_departments"],
            "relevance_score_primary": int(score_res["relevance_score_primary"]),
            "matched_syllabus_skills": score_res["matched_syllabus_skills"],
            "department_tiers": score_res["department_tiers"],
            "hr_contact_name": hr_name,
            "hr_email": hr_email,
            "contact_linkedin_url": contact_li,
            "_desc_len": len(desc),
        }
        candidates.append((job_obj, str(rec.get("company_url", "")).strip()))

    # Deduplicate on canonical job_url AND normalized (company_name, job_title, location_work_mode)
    # AND normalized (company_name, job_title, city)
    def _richness_key(item: Tuple[Dict[str, Any], str]) -> Tuple[int, int, int, int]:
        j = item[0]
        return (
            1 if j["hr_email"] else 0,
            1 if j["source_platform"] == "DevNetJobsIndia" else 0,
            j["relevance_score_primary"],
            j["_desc_len"],
        )

    candidates.sort(key=_richness_key, reverse=True)

    deduped: List[Dict[str, Any]] = []
    company_url_map: Dict[str, str] = {}
    seen_urls: Set[str] = set()
    seen_triples_exact: Set[Tuple[str, str, str]] = set()
    seen_triples_norm: Set[Tuple[str, str, str]] = set()

    for job_obj, comp_url in candidates:
        u = job_obj["job_url"]
        exact_triple = (
            job_obj["company_name"].lower().strip(),
            job_obj["job_title"].lower().strip(),
            job_obj["location_work_mode"].lower().strip(),
        )
        city_part = job_obj["location_work_mode"].split("/")[0].strip().lower()
        norm_triple = (
            normalize_company_for_dedup(job_obj["company_name"]),
            normalize_title_for_dedup(job_obj["job_title"]),
            city_part,
        )

        if u in seen_urls or exact_triple in seen_triples_exact or norm_triple in seen_triples_norm:
            stats_filter["deduplicated"] += 1
            continue

        seen_urls.add(u)
        seen_triples_exact.add(exact_triple)
        seen_triples_norm.add(norm_triple)
        job_obj.pop("_desc_len", None)
        deduped.append(job_obj)
        if comp_url:
            company_url_map[u] = comp_url

    # Optional polite company /careers email lookup (bounded to 20 domains, 5s timeout)
    if enrich_careers and company_url_map:
        enrich_emails_from_company_careers(deduped, company_url_map, max_lookups=20)

    # Sort by relevance_score_primary desc, date_posted desc, company_name asc
    deduped.sort(
        key=lambda j: (
            -j["relevance_score_primary"],
            j["date_posted"],  # will invert below via custom tuple
        )
    )
    # Proper multi-key sort: score desc, date_posted desc, has_hr_email desc, company asc
    deduped.sort(key=lambda j: j["company_name"].lower())
    deduped.sort(key=lambda j: j["date_posted"], reverse=True)
    deduped.sort(key=lambda j: 1 if j["hr_email"] else 0, reverse=True)
    deduped.sort(key=lambda j: j["relevance_score_primary"], reverse=True)

    # Assign sequential REC-001, REC-002, ...
    for idx, job_obj in enumerate(deduped, 1):
        job_obj["job_id"] = f"REC-{idx:03d}"

    return deduped, dict(stats_filter)


def compute_stats(
    jobs: List[Dict[str, Any]],
    total_raw: int,
) -> Dict[str, Any]:
    by_platform = dict(Counter(j["source_platform"] for j in jobs))
    by_primary = {canon: 0 for canon, _ in CANONICAL_DEPARTMENTS}
    by_accessible = {canon: 0 for canon, _ in CANONICAL_DEPARTMENTS}
    with_hr_email = 0
    with_secondary = 0

    for j in jobs:
        pd_name = j["primary_department"]
        if pd_name in by_primary:
            by_primary[pd_name] += 1
        tiers = j.get("department_tiers", {})
        for canon, fkey in CANONICAL_DEPARTMENTS:
            if tiers.get(fkey) in ("Primary", "Eligible"):
                by_accessible[canon] += 1
        if j.get("hr_email"):
            with_hr_email += 1
        if j.get("secondary_departments"):
            with_secondary += 1

    return {
        "total_raw": total_raw,
        "total_deduped": len(jobs),
        "by_platform": by_platform,
        "by_primary_department": by_primary,
        "by_accessible_department": by_accessible,
        "with_hr_email": with_hr_email,
        "with_secondary_departments": with_secondary,
    }


def export_outputs(
    jobs: List[Dict[str, Any]],
    total_raw: int,
    platform_diagnostics: Dict[str, Any],
    filter_stats: Dict[str, Any],
    json_path: Path = SCORED_JSON_PATH,
    csv_path: Path = SCORED_CSV_PATH,
    summary_path: Path = SUMMARY_JSON_PATH,
) -> Dict[str, Any]:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    generated_at = datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
    full_stats = compute_stats(jobs, total_raw)

    # Exact required top-level schema for data/scored_jobs.json
    scored_payload = {
        "generated_at": generated_at,
        "stats": {
            "total_raw": full_stats["total_raw"],
            "total_deduped": full_stats["total_deduped"],
            "by_platform": full_stats["by_platform"],
            "by_primary_department": full_stats["by_primary_department"],
            "with_hr_email": full_stats["with_hr_email"],
        },
        "jobs": jobs,
    }
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(scored_payload, f, indent=2, ensure_ascii=False)

    # Export flat CSV with all 15 department_tiers columns
    csv_fields = [
        "job_id", "company_name", "sector_industry", "job_title", "about_the_job",
        "job_url", "source_platform", "location_work_mode", "date_posted",
        "primary_department", "secondary_departments", "relevance_score_primary",
        "matched_syllabus_skills",
        *FILTER_KEYS,
        "hr_contact_name", "hr_email", "contact_linkedin_url",
    ]
    with open(csv_path, "w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=csv_fields)
        writer.writeheader()
        for j in jobs:
            row = {k: j.get(k, "") for k in csv_fields if k not in FILTER_KEYS}
            tiers = j.get("department_tiers", {})
            for fk in FILTER_KEYS:
                row[fk] = tiers.get(fk, "")
            writer.writerow(row)

    # Export comprehensive scrape_summary.json
    emails_by_platform = dict(Counter(j["source_platform"] for j in jobs if j.get("hr_email")))
    summary_payload = {
        "generated_at": generated_at,
        "stats": full_stats,
        "emails_by_platform": emails_by_platform,
        "multi_department_pct": round((full_stats["with_secondary_departments"] / len(jobs) * 100.0), 1) if jobs else 0.0,
        "filter_and_dedup_breakdown": filter_stats,
        "platform_diagnostics": platform_diagnostics,
    }
    with open(summary_path, "w", encoding="utf-8") as f:
        json.dump(summary_payload, f, indent=2, ensure_ascii=False)

    logger.info("Exported %d jobs -> %s, %s, %s", len(jobs), json_path, csv_path, summary_path)
    return summary_payload


# ---------------------------------------------------------------------------
# Main CLI Entry Point
# ---------------------------------------------------------------------------
NICHE_TOPUP_QUERIES: List[Tuple[str, str, bool]] = [
    ("editorial assistant", "India", False),
    ("book publishing", "India", False),
    ("proofreader", "India", False),
    ("translator", "India", False),
    ("localization", "India", False),
    ("subtitling", "India", False),
    ("history teacher", "India", False),
    ("museum", "India", False),
    ("heritage", "India", False),
    ("art curator", "India", False),
]


def main() -> None:
    parser = argparse.ArgumentParser(description="JU Faculty of Arts Multi-Platform Job Scraper & Scorer")
    parser.add_argument(
        "--platforms",
        default="devnet,indeed,naukri,linkedin,glassdoor",
        help="Comma-separated platforms to scrape: devnet,indeed,naukri,linkedin,glassdoor",
    )
    parser.add_argument("--hours-old", type=int, default=720, help="Max posting age in hours (default 720 = 30 days)")
    parser.add_argument("--results-per-query", type=int, default=14, help="Results wanted per JobSpy query")
    parser.add_argument("--devnet-max", type=int, default=45, help="Max DevNetJobsIndia detail pages to visit")
    parser.add_argument("--rescore-only", action="store_true", help="Skip live scraping; rescore raw_jobs_checkpoint.csv")
    parser.add_argument("--append-checkpoint", action="store_true", help="Keep existing raw_jobs_checkpoint.csv and append new scrapes")
    parser.add_argument("--no-careers-enrich", action="store_true", help="Skip polite company /careers email enrichment")
    parser.add_argument("--niche-topup", action="store_true", help="Run targeted Pan-India top-up queries for Comp Lit / History / Publishing / Heritage")
    parser.add_argument("--min-score", type=int, default=30, help="Minimum primary relevance score to retain")
    args = parser.parse_args()

    skill_map = load_skill_map()
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    raw_records: List[Dict[str, Any]] = []
    platform_diagnostics: Dict[str, Any] = {}

    if args.rescore_only:
        raw_records = load_raw_checkpoint()
        logger.info("Rescore-only mode: loaded %d raw records from %s", len(raw_records), RAW_CHECKPOINT_PATH)
    else:
        if args.append_checkpoint and RAW_CHECKPOINT_PATH.exists():
            raw_records = load_raw_checkpoint()
            logger.info("Append mode: loaded %d existing checkpoint records.", len(raw_records))

        requested_platforms = [p.strip().lower() for p in args.platforms.split(",") if p.strip()]
        query_plan = build_query_plan(skill_map)
        logger.info("Prepared query plan with %d curated queries across all 15 departments.", len(query_plan))

        if args.niche_topup:
            logger.info("Running targeted Pan-India niche top-up queries (%d queries)...", len(NICHE_TOPUP_QUERIES))
            for site in ("indeed", "naukri"):
                top_recs, top_meta = scrape_jobspy_platform(
                    site=site,
                    queries=NICHE_TOPUP_QUERIES,
                    results_wanted=10,
                    hours_old=args.hours_old,
                    existing_records=raw_records,
                    max_consecutive_errors=4,
                )
                raw_records.extend(top_recs)
                platform_diagnostics[f"{site.title()}_NicheTopUp"] = top_meta
            save_raw_checkpoint(raw_records)
        else:
            if "devnet" in requested_platforms:
                dev_recs, dev_meta = scrape_devnetjobsindia(max_details=args.devnet_max)
                raw_records.extend(dev_recs)
                platform_diagnostics["DevNetJobsIndia"] = dev_meta
                save_raw_checkpoint(raw_records)

            if "indeed" in requested_platforms:
                ind_recs, ind_meta = scrape_jobspy_platform(
                    site="indeed",
                    queries=query_plan[:32],
                    results_wanted=args.results_per_query,
                    hours_old=args.hours_old,
                    existing_records=raw_records,
                    max_consecutive_errors=5,
                )
                raw_records.extend(ind_recs)
                platform_diagnostics["Indeed"] = ind_meta

            if "naukri" in requested_platforms:
                # Naukri is India's largest portal — run full Kolkata + Pan-India query coverage
                nauk_recs, nauk_meta = scrape_jobspy_platform(
                    site="naukri",
                    queries=query_plan[:32],
                    results_wanted=args.results_per_query,
                    hours_old=args.hours_old,
                    existing_records=raw_records,
                    max_consecutive_errors=5,
                )
                raw_records.extend(nauk_recs)
                platform_diagnostics["Naukri"] = nauk_meta

            if "linkedin" in requested_platforms:
                li_recs, li_meta = scrape_jobspy_platform(
                    site="linkedin",
                    queries=LINKEDIN_PRIORITY_QUERIES,
                    results_wanted=8,
                    hours_old=args.hours_old,
                    existing_records=raw_records,
                    max_consecutive_errors=3,
                    fetch_linkedin_desc=True,
                )
                raw_records.extend(li_recs)
                platform_diagnostics["LinkedIn"] = li_meta

            if "glassdoor" in requested_platforms:
                gd_recs, gd_meta = scrape_jobspy_platform(
                    site="glassdoor",
                    queries=GLASSDOOR_PRIORITY_QUERIES,
                    results_wanted=10,
                    hours_old=args.hours_old,
                    existing_records=raw_records,
                    max_consecutive_errors=3,
                )
                raw_records.extend(gd_recs)
                platform_diagnostics["Glassdoor"] = gd_meta

        save_raw_checkpoint(raw_records)

    logger.info("Total raw records collected: %d. Running cleaning, filtering, deduplication & 15-dept scoring...",
                len(raw_records))

    scored_jobs, filter_stats = process_and_score_records(
        raw_records=raw_records,
        skill_map=skill_map,
        min_relevance_score=args.min_score,
        enrich_careers=(not args.no_careers_enrich and not args.rescore_only),
    )

    summary = export_outputs(
        jobs=scored_jobs,
        total_raw=len(raw_records),
        platform_diagnostics=platform_diagnostics,
        filter_stats=filter_stats,
    )

    print("\n" + "=" * 72)
    print("SCRAPE & SCORING SUMMARY — JADAVPUR UNIVERSITY FACULTY OF ARTS")
    print("=" * 72)
    print(f"Total Raw Collected : {summary['stats']['total_raw']}")
    print(f"Total Deduped Final : {summary['stats']['total_deduped']}")
    print(f"Verified HR Emails  : {summary['stats']['with_hr_email']} ({summary['emails_by_platform']})")
    print(f"Multi-Dept Tagged   : {summary['stats']['with_secondary_departments']} ({summary['multi_department_pct']}%)")
    print(f"By Platform         : {summary['stats']['by_platform']}")
    print("\nDepartment Coverage (Primary | Total Accessible [Primary+Eligible]):")
    for canon, _ in CANONICAL_DEPARTMENTS:
        p_cnt = summary["stats"]["by_primary_department"].get(canon, 0)
        a_cnt = summary["stats"]["by_accessible_department"].get(canon, 0)
        print(f"  - {canon:<38}: Primary={p_cnt:>3} | Accessible={a_cnt:>3}")
    print("=" * 72)


if __name__ == "__main__":
    main()
