#!/usr/bin/env python3
"""
Build the Jadavpur University Faculty of Arts Campus Recruitment Master Workbook
(`University_Recruiters_Master.xlsx`).

100% compatible with BOTH Microsoft Excel AND Google Sheets upload:
- Uses classic spreadsheet formulas (VLOOKUP, COUNTIF, COUNTIFS, COUNTA, IFERROR, SUM)
  over padded ranges ($2:$2000) — zero XLOOKUP or Excel-only structured table refs.
- Single-quotes sheet names containing '&' ('Config_&_Lists') everywhere.
- Builds 3 tabs:
    1. Master_Tracker (37 columns A..AK, freeze panes E2, AutoFilter, hyperlinks,
       VLOOKUP Dept_Google_Doc_Link, Data Validation to row 2000, Conditional Formatting)
    2. Department_Matrix (Executive KPI banner, Dept Pipeline Summary,
       Master Department Brochure/Drive URL Table, Coordinator_Workload Summary —
       zero hardcoded numbers!)
    3. Config_&_Lists (Coordinator Directory A1:E75 with Unassigned + 46 coordinators +
       spare rows, plus Dropdown Source Lists G:K)
"""

from __future__ import annotations

import argparse
import datetime
import json
import math
import re
import sys
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------------------
# Paths & Constants
# ---------------------------------------------------------------------------
ROOT_DIR = Path(__file__).resolve().parent.parent
DEFAULT_SKILL_MAP = ROOT_DIR / "config" / "department_skill_map.json"
DEFAULT_COORDINATORS = ROOT_DIR / "config" / "coordinators.json"
DEFAULT_SCORED_JOBS = ROOT_DIR / "data" / "scored_jobs.json"
DEFAULT_OUTPUT = ROOT_DIR / "University_Recruiters_Master.xlsx"

DEFAULT_BROCHURE_URL = (
    "https://drive.google.com/file/d/1NrrrjrBipnxgJlXFYegf845CYBSmXtHa/view"
)

# Canonical 15 Departments & Exact Filter Column Keys (exact order, cols N..AB)
CANONICAL_DEPARTMENTS: list[tuple[str, str]] = [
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

CANONICAL_BY_NAME = {name: key for name, key in CANONICAL_DEPARTMENTS}
CANONICAL_BY_KEY = {key: name for name, key in CANONICAL_DEPARTMENTS}

# Exact 37 Headers for Tab 1: Master_Tracker (A through AK)
MASTER_HEADERS: list[str] = [
    "Job_ID",                    # A  (1)
    "Company_Name",              # B  (2)
    "Sector_Industry",           # C  (3)
    "Job_Title",                 # D  (4)
    "About_the_Job",             # E  (5)
    "Job_URL",                   # F  (6)
    "Source_Platform",           # G  (7)
    "Location_Work_Mode",        # H  (8)
    "Primary_Department",        # I  (9)
    "Secondary_Departments",     # J  (10)
    "Relevance_Score_Primary",   # K  (11)
    "Matched_Syllabus_Skills",   # L  (12)
    "Dept_Google_Doc_Link",      # M  (13)
    # N..AB (14..28): 15 Department Filter Columns
    *[key for _, key in CANONICAL_DEPARTMENTS],
    "HR_Contact_Name",           # AC (29)
    "HR_Email",                  # AD (30)
    "Contact_LinkedIn_URL",      # AE (31)
    "Email_Draft_Status",        # AF (32)
    "Outreach_Stage",            # AG (33)
    "Assigned_Coordinator",      # AH (34)
    "Last_Updated_Date",         # AI (35)
    "Next_Follow_Up_Date",       # AJ (36)
    "Human_Notes",               # AK (37)
]

# Dropdown lists for Config_&_Lists (Cols G..K)
EMAIL_DRAFT_STATUSES = [
    "Not Drafted",
    "Draft Ready",
    "Draft Created in Gmail",
    "Sent",
]

OUTREACH_STAGES = [
    "New Lead",
    "Contacted",
    "Brochure Shared",
    "Follow-Up 1",
    "Follow-Up 2",
    "Drive Scheduled",
    "On Hold",
    "Rejected",
]

RELEVANCE_TIERS = ["High", "Medium", "Low"]
DEPT_FILTER_TIERS = ["Primary", "Eligible"]

# Sheet Names
SHEET_MASTER = "Master_Tracker"
SHEET_MATRIX = "Department_Matrix"
SHEET_CONFIG = "Config_&_Lists"
SHEET_CONFIG_REF = "'Config_&_Lists'"

# Department_Matrix Table Coordinates (kept explicit & unified across formulas)
KPI_LABEL_ROW = 4
KPI_VALUE_ROW = 5

T1_BANNER_ROW = 7
T1_HEADER_ROW = 8
T1_START_ROW = 9
T1_END_ROW = T1_START_ROW + len(CANONICAL_DEPARTMENTS) - 1  # Row 23
T1_TOTAL_ROW = T1_END_ROW + 1                                # Row 24

T2_BANNER_ROW = 26
T2_NOTE_ROW = 27
T2_HEADER_ROW = 28
T2_URL_START_ROW = 29
T2_URL_END_ROW = T2_URL_START_ROW + len(CANONICAL_DEPARTMENTS) - 1  # Row 43

T3_BANNER_ROW = 45
T3_HEADER_ROW = 46
T3_START_ROW = 47

CONFIG_COORD_START_ROW = 2    # A2 = Unassigned, A3..A48 = 46 coordinators
CONFIG_COORD_MAX_ROW = 75     # Validation range 'Config_&_Lists'!$A$2:$A$75
DASHBOARD_COORD_SRC_END = 55  # Config_&_Lists rows 2..55 shown dynamically on Dashboard

# Illegal XML control characters rejected by openpyxl / Excel
ILLEGAL_XML_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

# ---------------------------------------------------------------------------
# Styling Palette
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"

FILL_NAVY_PRIMARY = PatternFill("solid", fgColor="1B365D")
FILL_NAVY_MATRIX = PatternFill("solid", fgColor="244062")
FILL_NAVY_CRM = PatternFill("solid", fgColor="1F4E79")
FILL_SECTION_BANNER = PatternFill("solid", fgColor="2F5597")
FILL_SUBTITLE = PatternFill("solid", fgColor="EEF2F8")
FILL_NOTE_AMBER = PatternFill("solid", fgColor="FFF8E1")
FILL_TOTAL_ROW = PatternFill("solid", fgColor="D9E1F2")
FILL_ZEBRA = PatternFill("solid", fgColor="F8FAFD")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_KPI_LABEL = PatternFill("solid", fgColor="E9EFF8")
FILL_KPI_VALUE = PatternFill("solid", fgColor="F7FAFE")
FILL_SPARE_SLOT = PatternFill("solid", fgColor="FAFAFC")

FONT_TITLE = Font(name=FONT_FAMILY, size=15, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1B365D")
FONT_SECTION = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
FONT_NOTE = Font(name=FONT_FAMILY, size=9.5, italic=True, color="6D4C00")
FONT_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_BODY = Font(name=FONT_FAMILY, size=10, bold=False, color="1F2937")
FONT_BODY_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="1B365D")
FONT_TOTAL = Font(name=FONT_FAMILY, size=10, bold=True, color="1B365D")
FONT_LINK = Font(name=FONT_FAMILY, size=10, underline="single", color="0563C1")
FONT_KPI_LABEL = Font(name=FONT_FAMILY, size=9.5, bold=True, color="1B365D")
FONT_KPI_VALUE = Font(name=FONT_FAMILY, size=16, bold=True, color="1B365D")

THIN_BORDER_SIDE = Side(style="thin", color="D9E1F2")
MED_NAVY_SIDE = Side(style="medium", color="1B365D")
DOUBLE_BOTTOM_SIDE = Side(style="double", color="1B365D")

BORDER_DATA = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=THIN_BORDER_SIDE,
    bottom=THIN_BORDER_SIDE,
)
BORDER_HEADER = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=MED_NAVY_SIDE,
    bottom=MED_NAVY_SIDE,
)
BORDER_TOTAL = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=MED_NAVY_SIDE,
    bottom=DOUBLE_BOTTOM_SIDE,
)
BORDER_KPI_LABEL = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=MED_NAVY_SIDE,
    bottom=THIN_BORDER_SIDE,
)
BORDER_KPI_VALUE = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=THIN_BORDER_SIDE,
    bottom=MED_NAVY_SIDE,
)

ALIGN_HEADER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT_WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True)
ALIGN_LEFT_MID = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_LEFT_NOWRAP = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_CENTER_MID = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_CENTER_TOP = Alignment(horizontal="center", vertical="top", wrap_text=True)
ALIGN_RIGHT_MID = Alignment(horizontal="right", vertical="center", wrap_text=False)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def clean_text(value: Any, *, prevent_formula: bool = True) -> str:
    """Clean strings for safe Excel XML writing and strip accidental leading '='."""
    if value is None:
        return ""
    if isinstance(value, list):
        text = ", ".join(str(item).strip() for item in value if str(item).strip())
    else:
        text = str(value)
    text = ILLEGAL_XML_CHARS_RE.sub("", text).strip()
    if prevent_formula and text.startswith("="):
        text = text.lstrip("=").strip()
    return text


def is_valid_http_url(url: str) -> bool:
    return bool(url) and (url.startswith("http://") or url.startswith("https://"))


def estimate_row_height(texts_and_widths: list[tuple[str, int]]) -> float:
    """Compute comfortable row height (points) for wrapped text cells."""
    max_lines = 1
    for text, width in texts_and_widths:
        if not text:
            continue
        effective_chars = max(10, int(width * 0.92))
        lines = 0
        for paragraph in text.splitlines() or [""]:
            lines += max(1, math.ceil(len(paragraph) / effective_chars))
        if lines > max_lines:
            max_lines = lines
    return float(max(24, min(118, max_lines * 14.5 + 9)))


def load_json(path: Path) -> Any:
    if not path.exists():
        raise FileNotFoundError(f"Required input file not found: {path}")
    with path.open("r", encoding="utf-8") as fh:
        return json.load(fh)


def normalize_departments(skill_map: dict[str, Any]) -> list[dict[str, str]]:
    """Return all 15 canonical departments in exact canonical order with URLs & sources."""
    brochure_url = clean_text(skill_map.get("brochure_url")) or DEFAULT_BROCHURE_URL
    raw_depts = skill_map.get("departments", [])
    by_name: dict[str, dict[str, Any]] = {}
    by_key: dict[str, dict[str, Any]] = {}
    for entry in raw_depts:
        if not isinstance(entry, dict):
            continue
        name = clean_text(entry.get("name"))
        fkey = clean_text(entry.get("filter_key"))
        if name:
            by_name[name] = entry
        if fkey:
            by_key[fkey] = entry

    result: list[dict[str, str]] = []
    for canonical_name, canonical_key in CANONICAL_DEPARTMENTS:
        src = by_name.get(canonical_name) or by_key.get(canonical_key) or {}
        drive_url = clean_text(src.get("drive_url")) or brochure_url
        curriculum_source = clean_text(src.get("curriculum_source"))
        if not curriculum_source:
            extracted_files = src.get("extracted_files") or []
            if extracted_files:
                curriculum_source = (
                    f"JU Dept Curriculum PDF ({len(extracted_files)} file"
                    f"{'s' if len(extracted_files) != 1 else ''})"
                )
            elif drive_url == brochure_url:
                curriculum_source = "Faculty Placement Brochure + Starter Profile"
            else:
                curriculum_source = "JU Department Drive Folder"
        result.append(
            {
                "name": canonical_name,
                "filter_key": canonical_key,
                "drive_url": drive_url,
                "curriculum_source": curriculum_source,
            }
        )
    return result


def normalize_coordinators(coord_payload: Any) -> list[dict[str, str]]:
    """Extract ordered list of coordinators from config/coordinators.json."""
    if isinstance(coord_payload, dict):
        items = coord_payload.get("coordinators", [])
    elif isinstance(coord_payload, list):
        items = coord_payload
    else:
        items = []

    cleaned: list[dict[str, str]] = []
    for item in items:
        if not isinstance(item, dict):
            continue
        name = clean_text(item.get("name"))
        if not name:
            continue
        cleaned.append(
            {
                "name": name,
                "department": clean_text(item.get("department")),
                "role": clean_text(item.get("role")),
                "email": clean_text(item.get("email")),
                "phone": clean_text(item.get("phone"), prevent_formula=True),
            }
        )
    return cleaned


def normalize_jobs(jobs_payload: Any) -> list[dict[str, Any]]:
    """Extract jobs list from data/scored_jobs.json."""
    if isinstance(jobs_payload, dict):
        items = jobs_payload.get("jobs", [])
    elif isinstance(jobs_payload, list):
        items = jobs_payload
    else:
        items = []
    return [item for item in items if isinstance(item, dict)]


def resolve_department_tiers(job: dict[str, Any], primary_dept: str, secondary_str: str) -> dict[str, str]:
    """
    Build clean mapping {filter_key: 'Primary' | 'Eligible' | ''} for all 15 departments,
    ensuring primary_department consistency with the filter matrix.
    """
    raw_tiers = job.get("department_tiers") or {}
    secondary_names = {
        part.strip() for part in secondary_str.split(",") if part.strip()
    }
    resolved: dict[str, str] = {}
    for canonical_name, filter_key in CANONICAL_DEPARTMENTS:
        raw_val = ""
        if isinstance(raw_tiers, dict):
            raw_val = clean_text(
                raw_tiers.get(filter_key) or raw_tiers.get(canonical_name)
            )
        norm_val = raw_val.lower()
        if norm_val == "primary":
            tier = "Primary"
        elif norm_val == "eligible":
            tier = "Eligible"
        else:
            tier = ""

        # Enforce consistency with primary_department & secondary_departments
        if primary_dept == canonical_name:
            tier = "Primary"
        elif tier == "Primary" and primary_dept and primary_dept != canonical_name:
            tier = "Eligible"
        elif not tier and canonical_name in secondary_names:
            tier = "Eligible"

        resolved[filter_key] = tier
    return resolved


def parse_score(raw_score: Any) -> int:
    try:
        val = int(round(float(raw_score)))
    except (TypeError, ValueError):
        val = 50
    return max(1, min(100, val))


def set_cell_text(ws, row: int, col: int, value: str | None) -> Any:
    """Write a non-formula text value (or None for genuinely blank cells)."""
    cell = ws.cell(row=row, column=col)
    if value is None or value == "":
        cell.value = None
    else:
        cell.value = value
        cell.data_type = "s"
    return cell


# ---------------------------------------------------------------------------
# Tab 3 Builder: Config_&_Lists
# ---------------------------------------------------------------------------
def build_config_sheet(
    ws,
    coordinators: list[dict[str, str]],
) -> dict[str, Any]:
    ws.title = SHEET_CONFIG
    ws.sheet_properties.tabColor = "546E7A"
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A2"

    # Coordinator Directory Headers (A1:E1)
    coord_headers = ["Coordinator_Name", "Department", "Role", "Email", "Phone"]
    for idx, header in enumerate(coord_headers, start=1):
        c = ws.cell(row=1, column=idx, value=header)
        c.font = FONT_HEADER
        c.fill = FILL_NAVY_PRIMARY
        c.alignment = ALIGN_HEADER
        c.border = BORDER_HEADER

    # Row 2: Unassigned default
    unassigned_row = ["Unassigned", "Placement Cell / General", "Default / Unassigned", "", ""]
    for idx, val in enumerate(unassigned_row, start=1):
        c = set_cell_text(ws, 2, idx, val or None)
        c.font = FONT_BODY_BOLD if idx == 1 else FONT_BODY
        c.fill = FILL_SUBTITLE
        c.alignment = ALIGN_LEFT_MID
        c.border = BORDER_DATA
        if idx == 5:
            c.number_format = "@"

    # Rows 3..(2 + len(coordinators)): Official coordinators (A3:E48 for 46 entries)
    max_coord_slots = max(CONFIG_COORD_MAX_ROW, 2 + len(coordinators))
    for offset, coord in enumerate(coordinators, start=3):
        fill = FILL_ZEBRA if offset % 2 == 0 else FILL_WHITE
        vals = [
            coord["name"],
            coord["department"],
            coord["role"],
            coord["email"],
            coord["phone"],
        ]
        for col_idx, val in enumerate(vals, start=1):
            c = set_cell_text(ws, offset, col_idx, val or None)
            c.font = FONT_BODY_BOLD if col_idx == 1 else FONT_BODY
            c.fill = fill
            c.alignment = ALIGN_LEFT_MID
            c.border = BORDER_DATA
            if col_idx == 5:
                c.number_format = "@"

    # Spare rows up to row 75 (A49:E75) neatly formatted for future additions
    first_spare_row = 3 + len(coordinators)
    for row_idx in range(first_spare_row, max_coord_slots + 1):
        for col_idx in range(1, 6):
            c = ws.cell(row=row_idx, column=col_idx, value=None)
            c.font = FONT_BODY
            c.fill = FILL_SPARE_SLOT
            c.alignment = ALIGN_LEFT_MID
            c.border = BORDER_DATA
            if col_idx == 5:
                c.number_format = "@"

    # Dropdown Source Lists (Columns G..K)
    dropdown_columns: list[tuple[int, str, list[str]]] = [
        (7, "Email_Draft_Status", EMAIL_DRAFT_STATUSES),        # G1:G5
        (8, "Outreach_Stage", OUTREACH_STAGES),                 # H1:H9
        (9, "Relevance_Tier", RELEVANCE_TIERS),                 # I1:I4
        (10, "Dept_Filter_Tier", DEPT_FILTER_TIERS),            # J1:J3
        (11, "Departments_Master", [n for n, _ in CANONICAL_DEPARTMENTS]),  # K1:K16
    ]

    for col_idx, title, items in dropdown_columns:
        hdr = ws.cell(row=1, column=col_idx, value=title)
        hdr.font = FONT_HEADER
        hdr.fill = FILL_NAVY_CRM
        hdr.alignment = ALIGN_HEADER
        hdr.border = BORDER_HEADER

        for item_offset, item_val in enumerate(items, start=2):
            c = set_cell_text(ws, item_offset, col_idx, item_val)
            c.font = FONT_BODY
            c.fill = FILL_ZEBRA if item_offset % 2 == 0 else FILL_WHITE
            c.alignment = ALIGN_LEFT_MID
            c.border = BORDER_DATA

    ws.row_dimensions[1].height = 28
    for r in range(2, max_coord_slots + 1):
        ws.row_dimensions[r].height = 21

    # Column widths
    widths = {
        "A": 28,
        "B": 34,
        "C": 44,
        "D": 36,
        "E": 18,
        "F": 4,
        "G": 24,
        "H": 20,
        "I": 16,
        "J": 18,
        "K": 36,
    }
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width

    return {
        "coordinator_count": len(coordinators),
        "coord_last_populated_row": 2 + len(coordinators),
        "coord_validation_end_row": max_coord_slots,
    }


# ---------------------------------------------------------------------------
# Tab 1 Builder: Master_Tracker
# ---------------------------------------------------------------------------
def build_master_tracker(
    ws,
    jobs: list[dict[str, Any]],
    *,
    max_formula_row: int,
    coord_validation_end_row: int,
    stamp_date: datetime.date,
) -> dict[str, Any]:
    ws.title = SHEET_MASTER
    ws.sheet_properties.tabColor = "1B365D"
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "E2"
    ws.print_title_rows = "1:1"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    # Header Row (Row 1, Columns A..AK)
    ws.row_dimensions[1].height = 34
    for col_idx, header in enumerate(MASTER_HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = FONT_HEADER
        if col_idx <= 13:
            cell.fill = FILL_NAVY_PRIMARY
        elif col_idx <= 28:
            cell.fill = FILL_NAVY_MATRIX
        else:
            cell.fill = FILL_NAVY_CRM
        cell.alignment = ALIGN_HEADER
        cell.border = BORDER_HEADER

    # Column widths (37 columns A..AK)
    col_widths: dict[int, float] = {
        1: 12,   # A  Job_ID
        2: 24,   # B  Company_Name
        3: 24,   # C  Sector_Industry
        4: 30,   # D  Job_Title
        5: 48,   # E  About_the_Job
        6: 34,   # F  Job_URL
        7: 18,   # G  Source_Platform
        8: 24,   # H  Location_Work_Mode
        9: 28,   # I  Primary_Department
        10: 34,  # J  Secondary_Departments
        11: 15,  # K  Relevance_Score_Primary
        12: 36,  # L  Matched_Syllabus_Skills
        13: 36,  # M  Dept_Google_Doc_Link
        # N..AB (14..28): 15 Department Filter Columns
        14: 13,  # N  Bengali
        15: 13,  # O  Comp_Lit
        16: 13,  # P  Economics
        17: 13,  # Q  Education
        18: 13,  # R  English
        19: 14,  # S  Film_Studies
        20: 13,  # T  History
        21: 12,  # U  IR
        22: 15,  # V  Journalism_MC
        23: 14,  # W  Lib_Info_Sci
        24: 13,  # X  Linguistics
        25: 13,  # Y  Philosophy
        26: 13,  # Z  Phys_Ed
        27: 13,  # AA Sanskrit
        28: 13,  # AB Sociology
        29: 22,  # AC HR_Contact_Name
        30: 28,  # AD HR_Email
        31: 30,  # AE Contact_LinkedIn_URL
        32: 23,  # AF Email_Draft_Status
        33: 19,  # AG Outreach_Stage
        34: 24,  # AH Assigned_Coordinator
        35: 16,  # AI Last_Updated_Date
        36: 18,  # AJ Next_Follow_Up_Date
        37: 34,  # AK Human_Notes
    }
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # Populate job rows starting at row 2
    hr_email_count = 0
    hyperlink_count = 0

    for idx, job in enumerate(jobs):
        r = idx + 2
        row_fill = FILL_ZEBRA if r % 2 == 0 else FILL_WHITE

        job_id = clean_text(job.get("job_id")) or f"REC-{idx + 1:03d}"
        company = clean_text(job.get("company_name"))
        sector = clean_text(job.get("sector_industry"))
        title = clean_text(job.get("job_title"))
        about = clean_text(job.get("about_the_job"))
        job_url = clean_text(job.get("job_url"), prevent_formula=False)
        platform = clean_text(job.get("source_platform"))
        location = clean_text(job.get("location_work_mode"))
        primary_dept = clean_text(job.get("primary_department"))
        secondary_depts = clean_text(job.get("secondary_departments"))
        score = parse_score(job.get("relevance_score_primary"))
        matched_skills = clean_text(job.get("matched_syllabus_skills"))
        hr_name = clean_text(job.get("hr_contact_name"))
        hr_email = clean_text(job.get("hr_email"))
        linkedin_url = clean_text(job.get("contact_linkedin_url"), prevent_formula=False)

        if "@" in hr_email:
            hr_email_count += 1

        tiers = resolve_department_tiers(job, primary_dept, secondary_depts)

        # A: Job_ID
        c = set_cell_text(ws, r, 1, job_id)
        c.font = FONT_BODY_BOLD
        c.alignment = ALIGN_CENTER_TOP

        # B: Company_Name
        c = set_cell_text(ws, r, 2, company)
        c.font = FONT_BODY_BOLD
        c.alignment = ALIGN_LEFT_WRAP

        # C: Sector_Industry
        c = set_cell_text(ws, r, 3, sector)
        c.font = FONT_BODY
        c.alignment = ALIGN_LEFT_WRAP

        # D: Job_Title
        c = set_cell_text(ws, r, 4, title)
        c.font = FONT_BODY_BOLD
        c.alignment = ALIGN_LEFT_WRAP

        # E: About_the_Job
        c = set_cell_text(ws, r, 5, about)
        c.font = FONT_BODY
        c.alignment = ALIGN_LEFT_WRAP

        # F: Job_URL (clickable hyperlink + blue underlined styling)
        c = set_cell_text(ws, r, 6, job_url or None)
        if is_valid_http_url(job_url):
            c.hyperlink = job_url
            c.font = FONT_LINK
            hyperlink_count += 1
        else:
            c.font = FONT_BODY
        c.alignment = ALIGN_LEFT_WRAP

        # G: Source_Platform
        c = set_cell_text(ws, r, 7, platform)
        c.font = FONT_BODY
        c.alignment = ALIGN_CENTER_TOP

        # H: Location_Work_Mode
        c = set_cell_text(ws, r, 8, location)
        c.font = FONT_BODY
        c.alignment = ALIGN_LEFT_WRAP

        # I: Primary_Department
        c = set_cell_text(ws, r, 9, primary_dept)
        c.font = FONT_BODY_BOLD
        c.alignment = ALIGN_LEFT_WRAP

        # J: Secondary_Departments
        c = set_cell_text(ws, r, 10, secondary_depts or None)
        c.font = FONT_BODY
        c.alignment = ALIGN_LEFT_WRAP

        # K: Relevance_Score_Primary (int 1-100)
        c = ws.cell(row=r, column=11, value=score)
        c.font = FONT_BODY_BOLD
        c.number_format = "0"
        c.alignment = ALIGN_CENTER_TOP

        # L: Matched_Syllabus_Skills
        c = set_cell_text(ws, r, 12, matched_skills or None)
        c.font = FONT_BODY
        c.alignment = ALIGN_LEFT_WRAP

        # M: Dept_Google_Doc_Link (Dynamic VLOOKUP into Department_Matrix Table 2)
        vlookup_formula = (
            f'=IF(I{r}="","",IFERROR(VLOOKUP(I{r},'
            f'{SHEET_MATRIX}!$A${T2_URL_START_ROW}:$B${T2_URL_END_ROW},2,FALSE),""))'
        )
        c = ws.cell(row=r, column=13, value=vlookup_formula)
        c.font = FONT_LINK
        c.alignment = ALIGN_LEFT_WRAP

        # N..AB (14..28): 15 Department Filter Columns ("Primary", "Eligible", or blank None)
        for dept_offset, (_, filter_key) in enumerate(CANONICAL_DEPARTMENTS):
            col_idx = 14 + dept_offset
            tier_val = tiers[filter_key]
            c = set_cell_text(ws, r, col_idx, tier_val or None)
            c.font = FONT_BODY
            c.alignment = ALIGN_CENTER_TOP

        # AC: HR_Contact_Name
        c = set_cell_text(ws, r, 29, hr_name or None)
        c.font = FONT_BODY
        c.alignment = ALIGN_LEFT_WRAP

        # AD: HR_Email
        c = set_cell_text(ws, r, 30, hr_email or None)
        c.font = FONT_BODY
        c.alignment = ALIGN_LEFT_WRAP

        # AE: Contact_LinkedIn_URL (clickable hyperlink if non-empty URL)
        c = set_cell_text(ws, r, 31, linkedin_url or None)
        if is_valid_http_url(linkedin_url):
            c.hyperlink = linkedin_url
            c.font = FONT_LINK
        else:
            c.font = FONT_BODY
        c.alignment = ALIGN_LEFT_WRAP

        # AF: Email_Draft_Status (default "Not Drafted")
        c = set_cell_text(ws, r, 32, "Not Drafted")
        c.font = FONT_BODY
        c.alignment = ALIGN_CENTER_TOP

        # AG: Outreach_Stage (default "New Lead")
        c = set_cell_text(ws, r, 33, "New Lead")
        c.font = FONT_BODY
        c.alignment = ALIGN_CENTER_TOP

        # AH: Assigned_Coordinator (default "Unassigned")
        c = set_cell_text(ws, r, 34, "Unassigned")
        c.font = FONT_BODY
        c.alignment = ALIGN_LEFT_WRAP

        # AI: Last_Updated_Date (YYYY-MM-DD)
        c = ws.cell(row=r, column=35, value=stamp_date)
        c.font = FONT_BODY
        c.number_format = "YYYY-MM-DD"
        c.alignment = ALIGN_CENTER_TOP

        # AJ: Next_Follow_Up_Date (blank, formatted YYYY-MM-DD)
        c = ws.cell(row=r, column=36, value=None)
        c.font = FONT_BODY
        c.number_format = "YYYY-MM-DD"
        c.alignment = ALIGN_CENTER_TOP

        # AK: Human_Notes (blank, wrapped)
        c = ws.cell(row=r, column=37, value=None)
        c.font = FONT_BODY
        c.alignment = ALIGN_LEFT_WRAP

        # Apply consistent row fill & crisp borders across all 37 columns
        for col_idx in range(1, 38):
            cell = ws.cell(row=r, column=col_idx)
            cell.fill = row_fill
            cell.border = BORDER_DATA

        # Dynamic readable row height based on wrapped columns
        ws.row_dimensions[r].height = estimate_row_height(
            [
                (about, 48),
                (matched_skills, 36),
                (secondary_depts, 34),
                (title, 30),
                (company, 24),
                (location, 24),
            ]
        )

    last_job_row = max(2, len(jobs) + 1)

    # Excel AutoFilter across A1:AK<last_row>
    ws.auto_filter.ref = f"A1:AK{last_job_row}"

    # -----------------------------------------------------------------------
    # Data Validations (down to row 2000, referencing single-quoted 'Config_&_Lists')
    # -----------------------------------------------------------------------
    dv_draft = DataValidation(
        type="list",
        formula1=f"={SHEET_CONFIG_REF}!$G$2:$G$5",
        allow_blank=True,
    )
    dv_draft.errorTitle = "Invalid Draft Status"
    dv_draft.error = "Choose a status from Config_&_Lists (G2:G5)."
    ws.add_data_validation(dv_draft)
    dv_draft.add(f"AF2:AF{max_formula_row}")

    dv_stage = DataValidation(
        type="list",
        formula1=f"={SHEET_CONFIG_REF}!$H$2:$H$9",
        allow_blank=True,
    )
    dv_stage.errorTitle = "Invalid Outreach Stage"
    dv_stage.error = "Choose an outreach stage from Config_&_Lists (H2:H9)."
    ws.add_data_validation(dv_stage)
    dv_stage.add(f"AG2:AG{max_formula_row}")

    dv_coord = DataValidation(
        type="list",
        formula1=f"={SHEET_CONFIG_REF}!$A$2:$A${coord_validation_end_row}",
        allow_blank=True,
    )
    dv_coord.errorTitle = "Invalid Coordinator"
    dv_coord.error = "Choose a coordinator from Config_&_Lists (A2:A75)."
    ws.add_data_validation(dv_coord)
    dv_coord.add(f"AH2:AH{max_formula_row}")

    # -----------------------------------------------------------------------
    # Conditional Formatting (Excel & Google Sheets compatible CellIsRule)
    # -----------------------------------------------------------------------
    # 1. Outreach_Stage (AG2:AG2000)
    stage_styles = [
        ("Drive Scheduled", "D4EDDA", "155724", True),
        ("Contacted", "D6EAF8", "1B4F72", False),
        ("Brochure Shared", "D1F2EB", "0E6251", False),
        ("Follow-Up 1", "FCF3CF", "7D6608", False),
        ("Follow-Up 2", "FDEBD0", "7E5109", False),
        ("On Hold", "E8DAEF", "4A235A", False),
        ("New Lead", "EBEDEF", "34495E", False),
        ("Rejected", "FADBD8", "78281F", True),
    ]
    stage_range = f"AG2:AG{max_formula_row}"
    for label, bg_hex, fg_hex, is_bold in stage_styles:
        ws.conditional_formatting.add(
            stage_range,
            CellIsRule(
                operator="equal",
                formula=[f'"{label}"'],
                stopIfTrue=True,
                fill=PatternFill("solid", fgColor=bg_hex),
                font=Font(name=FONT_FAMILY, size=10, bold=is_bold, color=fg_hex),
            ),
        )

    # 2. Email_Draft_Status (AF2:AF2000)
    draft_styles = [
        ("Not Drafted", "EBEDEF", "34495E", False),
        ("Draft Ready", "D6EAF8", "1B4F72", False),
        ("Draft Created in Gmail", "D1F2EB", "0E6251", True),
        ("Sent", "D4EDDA", "155724", True),
    ]
    draft_range = f"AF2:AF{max_formula_row}"
    for label, bg_hex, fg_hex, is_bold in draft_styles:
        ws.conditional_formatting.add(
            draft_range,
            CellIsRule(
                operator="equal",
                formula=[f'"{label}"'],
                stopIfTrue=True,
                fill=PatternFill("solid", fgColor=bg_hex),
                font=Font(name=FONT_FAMILY, size=10, bold=is_bold, color=fg_hex),
            ),
        )

    # 3. 15 Department Filter Columns (N2:AB2000)
    dept_range = f"N2:AB{max_formula_row}"
    ws.conditional_formatting.add(
        dept_range,
        CellIsRule(
            operator="equal",
            formula=['"Primary"'],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="D9E2F3"),
            font=Font(name=FONT_FAMILY, size=10, bold=True, color="1B365D"),
        ),
    )
    ws.conditional_formatting.add(
        dept_range,
        CellIsRule(
            operator="equal",
            formula=['"Eligible"'],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="E8F6F3"),
            font=Font(name=FONT_FAMILY, size=10, bold=False, color="117864"),
        ),
    )

    # 4. Relevance_Score_Primary (K2:K2000): >=80 green, 60-79 amber, 1-59 light gray
    score_range = f"K2:K{max_formula_row}"
    ws.conditional_formatting.add(
        score_range,
        CellIsRule(
            operator="greaterThanOrEqual",
            formula=["80"],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="D4EDDA"),
            font=Font(name=FONT_FAMILY, size=10, bold=True, color="155724"),
        ),
    )
    ws.conditional_formatting.add(
        score_range,
        CellIsRule(
            operator="between",
            formula=["60", "79"],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="FCF3CF"),
            font=Font(name=FONT_FAMILY, size=10, bold=True, color="7D6608"),
        ),
    )
    ws.conditional_formatting.add(
        score_range,
        CellIsRule(
            operator="between",
            formula=["1", "59"],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="EBEDEF"),
            font=Font(name=FONT_FAMILY, size=10, bold=False, color="34495E"),
        ),
    )

    return {
        "job_rows": len(jobs),
        "last_job_row": last_job_row,
        "hr_email_count": hr_email_count,
        "hyperlink_count": hyperlink_count,
    }


# ---------------------------------------------------------------------------
# Tab 2 Builder: Department_Matrix (ZERO Hardcoded Numbers!)
# ---------------------------------------------------------------------------
def build_department_matrix(
    ws,
    departments: list[dict[str, str]],
    *,
    max_formula_row: int,
    coordinator_count: int,
    coord_validation_end_row: int,
) -> dict[str, Any]:
    ws.title = SHEET_MATRIX
    ws.sheet_properties.tabColor = "2E7D32"
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A9"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    mr = max_formula_row
    mt = SHEET_MASTER

    # -----------------------------------------------------------------------
    # Executive KPI Banner (Rows 1..5)
    # -----------------------------------------------------------------------
    ws.merge_cells("A1:I1")
    c_title = ws.cell(
        row=1,
        column=1,
        value="Jadavpur University, Faculty of Arts — Campus Recruitment Dashboard",
    )
    c_title.font = FONT_TITLE
    c_title.fill = FILL_NAVY_PRIMARY
    c_title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 36

    ws.merge_cells("A2:I2")
    c_sub = ws.cell(
        row=2,
        column=1,
        value=(
            "Live Formula-Driven Pipeline Analytics (100% Excel & Google Sheets Compatible"
            " — Zero Hardcoded Numbers)"
        ),
    )
    c_sub.font = FONT_SUBTITLE
    c_sub.fill = FILL_SUBTITLE
    c_sub.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 8

    # 9 Unmerged KPI cells across A4:I5 (every metric cell starts with '=')
    kpis: list[tuple[str, str]] = [
        ("Total Unique Jobs", f"=COUNTA({mt}!$A$2:$A${mr})"),
        ("Verified HR Emails", f'=COUNTIF({mt}!$AD$2:$AD${mr},"*@*")'),
        ("Drafts Created", f'=COUNTIF({mt}!$AF$2:$AF${mr},"Draft Created in Gmail")'),
        ("Emails Sent", f'=COUNTIF({mt}!$AF$2:$AF${mr},"Sent")'),
        (
            "Active Conversations & Drives",
            f'=COUNTIF({mt}!$AG$2:$AG${mr},"Contacted")'
            f'+COUNTIF({mt}!$AG$2:$AG${mr},"Brochure Shared")'
            f'+COUNTIF({mt}!$AG$2:$AG${mr},"Follow-Up 1")'
            f'+COUNTIF({mt}!$AG$2:$AG${mr},"Follow-Up 2")'
            f'+COUNTIF({mt}!$AG$2:$AG${mr},"Drive Scheduled")',
        ),
        ("Drives Scheduled", f'=COUNTIF({mt}!$AG$2:$AG${mr},"Drive Scheduled")'),
        (
            "Assigned Leads",
            f'=COUNTIFS({mt}!$A$2:$A${mr},"<>",'
            f'{mt}!$AH$2:$AH${mr},"<>Unassigned",'
            f'{mt}!$AH$2:$AH${mr},"<>")',
        ),
        ("Depts w/ Primary Roles", f'=COUNTIF($C${T1_START_ROW}:$C${T1_END_ROW},">0")'),
        ("Total Cross-Eligible Tags", f"=SUM($D${T1_START_ROW}:$D${T1_END_ROW})"),
    ]

    ws.row_dimensions[KPI_LABEL_ROW].height = 26
    ws.row_dimensions[KPI_VALUE_ROW].height = 30
    for idx, (label, formula) in enumerate(kpis, start=1):
        lbl = ws.cell(row=KPI_LABEL_ROW, column=idx, value=label)
        lbl.font = FONT_KPI_LABEL
        lbl.fill = FILL_KPI_LABEL
        lbl.alignment = ALIGN_CENTER_MID
        lbl.border = BORDER_KPI_LABEL

        val = ws.cell(row=KPI_VALUE_ROW, column=idx, value=formula)
        val.font = FONT_KPI_VALUE
        val.fill = FILL_KPI_VALUE
        val.alignment = ALIGN_CENTER_MID
        val.number_format = "#,##0"
        val.border = BORDER_KPI_VALUE

    ws.row_dimensions[6].height = 12

    # -----------------------------------------------------------------------
    # Table 1: Department Recruitment Pipeline Summary (Rows 7..24)
    # -----------------------------------------------------------------------
    ws.merge_cells(f"A{T1_BANNER_ROW}:I{T1_BANNER_ROW}")
    c_b1 = ws.cell(
        row=T1_BANNER_ROW,
        column=1,
        value="Table 1 — Department Recruitment Pipeline Summary (All 15 Faculty of Arts Departments)",
    )
    c_b1.font = FONT_SECTION
    c_b1.fill = FILL_SECTION_BANNER
    c_b1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[T1_BANNER_ROW].height = 26

    t1_headers = [
        "Department",
        "Filter_Column",
        "Total_Primary_Matches",
        "Total_Eligible_Cross_Matches",
        "Total_Accessible_Jobs",
        "Verified_HR_Emails",
        "Drafts_Created",
        "Active_Conversations_&_Drives",
        "Drives_Scheduled",
    ]
    ws.row_dimensions[T1_HEADER_ROW].height = 32
    for col_idx, header in enumerate(t1_headers, start=1):
        c = ws.cell(row=T1_HEADER_ROW, column=col_idx, value=header)
        c.font = FONT_HEADER
        c.fill = FILL_NAVY_PRIMARY
        c.alignment = ALIGN_HEADER
        c.border = BORDER_HEADER

    for dept_idx, dept in enumerate(departments):
        r = T1_START_ROW + dept_idx
        dept_col = get_column_letter(14 + dept_idx)  # N through AB
        fill = FILL_ZEBRA if r % 2 == 0 else FILL_WHITE
        ws.row_dimensions[r].height = 22

        c_name = set_cell_text(ws, r, 1, dept["name"])
        c_name.font = FONT_BODY_BOLD
        c_name.alignment = ALIGN_LEFT_MID

        c_key = set_cell_text(ws, r, 2, dept["filter_key"])
        c_key.font = FONT_BODY
        c_key.alignment = ALIGN_CENTER_MID

        # C: Total_Primary_Matches
        f_primary = f"=COUNTIF({mt}!$I$2:$I${mr},A{r})"
        # D: Total_Eligible_Cross_Matches
        f_eligible = f'=COUNTIF({mt}!${dept_col}$2:${dept_col}${mr},"Eligible")'
        # E: Total_Accessible_Jobs
        f_accessible = f"=C{r}+D{r}"
        # F: Verified_HR_Emails
        f_emails = (
            f'=COUNTIFS({mt}!${dept_col}$2:${dept_col}${mr},"<>",'
            f'{mt}!$AD$2:$AD${mr},"*@*")'
        )
        # G: Drafts_Created
        f_drafts = (
            f'=COUNTIFS({mt}!${dept_col}$2:${dept_col}${mr},"<>",'
            f'{mt}!$AF$2:$AF${mr},"Draft Created in Gmail")'
        )
        # H: Active_Conversations_&_Drives
        f_active = (
            f'=COUNTIFS({mt}!${dept_col}$2:${dept_col}${mr},"<>",{mt}!$AG$2:$AG${mr},"Contacted")'
            f'+COUNTIFS({mt}!${dept_col}$2:${dept_col}${mr},"<>",{mt}!$AG$2:$AG${mr},"Brochure Shared")'
            f'+COUNTIFS({mt}!${dept_col}$2:${dept_col}${mr},"<>",{mt}!$AG$2:$AG${mr},"Follow-Up 1")'
            f'+COUNTIFS({mt}!${dept_col}$2:${dept_col}${mr},"<>",{mt}!$AG$2:$AG${mr},"Follow-Up 2")'
            f'+COUNTIFS({mt}!${dept_col}$2:${dept_col}${mr},"<>",{mt}!$AG$2:$AG${mr},"Drive Scheduled")'
        )
        # I: Drives_Scheduled
        f_drives = (
            f'=COUNTIFS({mt}!${dept_col}$2:${dept_col}${mr},"<>",'
            f'{mt}!$AG$2:$AG${mr},"Drive Scheduled")'
        )

        formulas = [f_primary, f_eligible, f_accessible, f_emails, f_drafts, f_active, f_drives]
        for offset, formula in enumerate(formulas, start=3):
            cell = ws.cell(row=r, column=offset, value=formula)
            cell.font = FONT_BODY_BOLD if offset == 5 else FONT_BODY
            cell.alignment = ALIGN_RIGHT_MID
            cell.number_format = "#,##0"

        for col_idx in range(1, 10):
            cell = ws.cell(row=r, column=col_idx)
            cell.fill = fill
            cell.border = BORDER_DATA

    # Table 1 Totals Row (Row 24)
    ws.row_dimensions[T1_TOTAL_ROW].height = 25
    c_tot_lbl = set_cell_text(ws, T1_TOTAL_ROW, 1, "Total (All Departments)")
    c_tot_lbl.alignment = ALIGN_LEFT_MID
    ws.cell(row=T1_TOTAL_ROW, column=2, value=None)
    for col_idx in range(3, 10):
        col_l = get_column_letter(col_idx)
        c_sum = ws.cell(
            row=T1_TOTAL_ROW,
            column=col_idx,
            value=f"=SUM({col_l}{T1_START_ROW}:{col_l}{T1_END_ROW})",
        )
        c_sum.alignment = ALIGN_RIGHT_MID
        c_sum.number_format = "#,##0"
    for col_idx in range(1, 10):
        cell = ws.cell(row=T1_TOTAL_ROW, column=col_idx)
        cell.font = FONT_TOTAL
        cell.fill = FILL_TOTAL_ROW
        cell.border = BORDER_TOTAL

    ws.row_dimensions[25].height = 14

    # -----------------------------------------------------------------------
    # Table 2: Master Department Brochure / Google Doc Link Mapping (Rows 26..43)
    # Single source of truth referenced by Master_Tracker!M2:M via VLOOKUP!
    # -----------------------------------------------------------------------
    ws.merge_cells(f"A{T2_BANNER_ROW}:I{T2_BANNER_ROW}")
    c_b2 = ws.cell(
        row=T2_BANNER_ROW,
        column=1,
        value="Table 2 — Master Department Brochure / Google Doc Link Mapping (Single Source of Truth)",
    )
    c_b2.font = FONT_SECTION
    c_b2.fill = FILL_SECTION_BANNER
    c_b2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[T2_BANNER_ROW].height = 26

    ws.merge_cells(f"A{T2_NOTE_ROW}:I{T2_NOTE_ROW}")
    c_note = ws.cell(
        row=T2_NOTE_ROW,
        column=1,
        value=(
            "HOW THIS WORKS: Editing any Google Drive / Doc URL in Column B below automatically"
            " updates Dept_Google_Doc_Link (Column M) across every matching row on Master_Tracker"
            " via live VLOOKUP."
        ),
    )
    c_note.font = FONT_NOTE
    c_note.fill = FILL_NOTE_AMBER
    c_note.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[T2_NOTE_ROW].height = 22

    t2_headers = ["Department", "Google_Doc_or_Drive_URL", "Curriculum_Source"]
    ws.row_dimensions[T2_HEADER_ROW].height = 26
    for col_idx, header in enumerate(t2_headers, start=1):
        c = ws.cell(row=T2_HEADER_ROW, column=col_idx, value=header)
        c.font = FONT_HEADER
        c.fill = FILL_NAVY_PRIMARY
        c.alignment = ALIGN_HEADER
        c.border = BORDER_HEADER

    for dept_idx, dept in enumerate(departments):
        r = T2_URL_START_ROW + dept_idx
        fill = FILL_ZEBRA if r % 2 == 0 else FILL_WHITE
        ws.row_dimensions[r].height = max(
            24, estimate_row_height([(dept["curriculum_source"], 48)])
        )

        c_dept = set_cell_text(ws, r, 1, dept["name"])
        c_dept.font = FONT_BODY_BOLD
        c_dept.alignment = ALIGN_LEFT_MID
        c_dept.fill = fill
        c_dept.border = BORDER_DATA

        url = dept["drive_url"]
        c_url = set_cell_text(ws, r, 2, url)
        if is_valid_http_url(url):
            c_url.hyperlink = url
            c_url.font = FONT_LINK
        else:
            c_url.font = FONT_BODY
        c_url.alignment = ALIGN_LEFT_NOWRAP
        c_url.fill = fill
        c_url.border = BORDER_DATA

        c_src = set_cell_text(ws, r, 3, dept["curriculum_source"])
        c_src.font = FONT_BODY
        c_src.alignment = ALIGN_LEFT_MID
        c_src.fill = fill
        c_src.border = BORDER_DATA

    ws.row_dimensions[44].height = 14

    # -----------------------------------------------------------------------
    # Table 3: Coordinator_Workload Summary Table (Rows 45..101)
    # Pulls dynamically from 'Config_&_Lists'!A2:A55 (+ spare rows up to 55+)
    # -----------------------------------------------------------------------
    coord_src_end = max(DASHBOARD_COORD_SRC_END, 2 + coordinator_count + 7)
    coord_src_end = min(coord_src_end, coord_validation_end_row)
    t3_row_count = coord_src_end - CONFIG_COORD_START_ROW + 1
    t3_end_row = T3_START_ROW + t3_row_count - 1
    t3_total_row = t3_end_row + 1

    ws.merge_cells(f"A{T3_BANNER_ROW}:H{T3_BANNER_ROW}")
    c_b3 = ws.cell(
        row=T3_BANNER_ROW,
        column=1,
        value=(
            "Table 3 — Coordinator_Workload Summary (Live from Config_&_Lists A2:A"
            f"{coord_src_end} & Master_Tracker)"
        ),
    )
    c_b3.font = FONT_SECTION
    c_b3.fill = FILL_SECTION_BANNER
    c_b3.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[T3_BANNER_ROW].height = 26

    t3_headers = [
        "Coordinator_Name",
        "Department",
        "Role",
        "Total_Assigned",
        "Drafts_Created",
        "Emails_Sent",
        "Active_FollowUps",
        "Drives_Scheduled",
    ]
    ws.row_dimensions[T3_HEADER_ROW].height = 30
    for col_idx, header in enumerate(t3_headers, start=1):
        c = ws.cell(row=T3_HEADER_ROW, column=col_idx, value=header)
        c.font = FONT_HEADER
        c.fill = FILL_NAVY_CRM
        c.alignment = ALIGN_HEADER
        c.border = BORDER_HEADER

    populated_src_end = 2 + coordinator_count
    for offset in range(t3_row_count):
        src_row = CONFIG_COORD_START_ROW + offset
        r = T3_START_ROW + offset
        is_spare = src_row > populated_src_end
        fill = FILL_SPARE_SLOT if is_spare else (FILL_ZEBRA if r % 2 == 0 else FILL_WHITE)
        ws.row_dimensions[r].height = 21

        # A: Coordinator_Name (safe IF wrapper prevents 0 on blank spare slots)
        f_name = (
            f'=IF({SHEET_CONFIG_REF}!A{src_row}="","",{SHEET_CONFIG_REF}!A{src_row})'
        )
        # B: Department
        f_dept = (
            f'=IF(A{r}="","",IFERROR(VLOOKUP(A{r},'
            f'{SHEET_CONFIG_REF}!$A$2:$E${coord_validation_end_row},2,FALSE),""))'
        )
        # C: Role
        f_role = (
            f'=IF(A{r}="","",IFERROR(VLOOKUP(A{r},'
            f'{SHEET_CONFIG_REF}!$A$2:$E${coord_validation_end_row},3,FALSE),""))'
        )
        # D: Total_Assigned
        f_assigned = f'=IF(A{r}="","",COUNTIF({mt}!$AH$2:$AH${mr},A{r}))'
        # E: Drafts_Created
        f_drafts = (
            f'=IF(A{r}="","",COUNTIFS({mt}!$AH$2:$AH${mr},A{r},'
            f'{mt}!$AF$2:$AF${mr},"Draft Created in Gmail"))'
        )
        # F: Emails_Sent
        f_sent = (
            f'=IF(A{r}="","",COUNTIFS({mt}!$AH$2:$AH${mr},A{r},'
            f'{mt}!$AF$2:$AF${mr},"Sent"))'
        )
        # G: Active_FollowUps
        f_followups = (
            f'=IF(A{r}="","",'
            f'COUNTIFS({mt}!$AH$2:$AH${mr},A{r},{mt}!$AG$2:$AG${mr},"Contacted")'
            f'+COUNTIFS({mt}!$AH$2:$AH${mr},A{r},{mt}!$AG$2:$AG${mr},"Brochure Shared")'
            f'+COUNTIFS({mt}!$AH$2:$AH${mr},A{r},{mt}!$AG$2:$AG${mr},"Follow-Up 1")'
            f'+COUNTIFS({mt}!$AH$2:$AH${mr},A{r},{mt}!$AG$2:$AG${mr},"Follow-Up 2"))'
        )
        # H: Drives_Scheduled
        f_drives = (
            f'=IF(A{r}="","",COUNTIFS({mt}!$AH$2:$AH${mr},A{r},'
            f'{mt}!$AG$2:$AG${mr},"Drive Scheduled"))'
        )

        row_formulas = [
            f_name,
            f_dept,
            f_role,
            f_assigned,
            f_drafts,
            f_sent,
            f_followups,
            f_drives,
        ]
        for col_idx, formula in enumerate(row_formulas, start=1):
            c = ws.cell(row=r, column=col_idx, value=formula)
            c.fill = fill
            c.border = BORDER_DATA
            if col_idx == 1:
                c.font = FONT_BODY_BOLD
                c.alignment = ALIGN_LEFT_MID
            elif col_idx in (2, 3):
                c.font = FONT_BODY
                c.alignment = ALIGN_LEFT_MID
            else:
                c.font = FONT_BODY_BOLD if col_idx == 4 else FONT_BODY
                c.alignment = ALIGN_RIGHT_MID
                c.number_format = "#,##0"

    # Table 3 Totals Row
    ws.row_dimensions[t3_total_row].height = 25
    c_t3_lbl = set_cell_text(ws, t3_total_row, 1, "Total")
    c_t3_lbl.alignment = ALIGN_LEFT_MID
    ws.cell(row=t3_total_row, column=2, value=None)
    ws.cell(row=t3_total_row, column=3, value=None)
    for col_idx in range(4, 9):
        col_l = get_column_letter(col_idx)
        c_sum = ws.cell(
            row=t3_total_row,
            column=col_idx,
            value=f"=SUM({col_l}{T3_START_ROW}:{col_l}{t3_end_row})",
        )
        c_sum.alignment = ALIGN_RIGHT_MID
        c_sum.number_format = "#,##0"
    for col_idx in range(1, 9):
        cell = ws.cell(row=t3_total_row, column=col_idx)
        cell.font = FONT_TOTAL
        cell.fill = FILL_TOTAL_ROW
        cell.border = BORDER_TOTAL

    # Column widths for Department_Matrix (sized to prevent any ### or URL truncation)
    matrix_widths = {
        "A": 38,  # Department / Coordinator_Name
        "B": 72,  # Filter_Column / Google_Doc_or_Drive_URL / Coordinator Department
        "C": 48,  # Total_Primary_Matches / Curriculum_Source / Coordinator Role
        "D": 22,  # Total_Eligible_Cross_Matches / Total_Assigned
        "E": 22,  # Total_Accessible_Jobs / Drafts_Created
        "F": 20,  # Verified_HR_Emails / Emails_Sent
        "G": 20,  # Drafts_Created / Active_FollowUps
        "H": 24,  # Active_Conversations_&_Drives / Drives_Scheduled
        "I": 22,  # Drives_Scheduled / Cross-Eligible KPI
    }
    for col_letter, width in matrix_widths.items():
        ws.column_dimensions[col_letter].width = width

    return {
        "kpi_row": KPI_VALUE_ROW,
        "table1_range": f"A{T1_HEADER_ROW}:I{T1_TOTAL_ROW}",
        "table2_url_range": f"A{T2_URL_START_ROW}:B{T2_URL_END_ROW}",
        "table3_range": f"A{T3_HEADER_ROW}:H{t3_total_row}",
        "table3_src_end": coord_src_end,
    }


# ---------------------------------------------------------------------------
# Main Orchestration
# ---------------------------------------------------------------------------
def build_workbook(
    skill_map_path: Path,
    coordinators_path: Path,
    scored_jobs_path: Path,
    output_path: Path,
) -> dict[str, Any]:
    skill_map = load_json(skill_map_path)
    coord_payload = load_json(coordinators_path)
    jobs_payload = load_json(scored_jobs_path)

    departments = normalize_departments(skill_map)
    coordinators = normalize_coordinators(coord_payload)
    jobs = normalize_jobs(jobs_payload)

    if len(departments) != 15:
        raise ValueError(f"Expected 15 canonical departments, got {len(departments)}")
    if not coordinators:
        raise ValueError("No coordinators loaded from coordinators.json")
    if not jobs:
        raise ValueError("No jobs loaded from scored_jobs.json")

    max_formula_row = max(2000, len(jobs) + 200)
    stamp_date = datetime.date.today()

    wb = Workbook()
    # Tab order: 1. Master_Tracker, 2. Department_Matrix, 3. Config_&_Lists
    ws_master = wb.active
    ws_matrix = wb.create_sheet(title=SHEET_MATRIX)
    ws_config = wb.create_sheet(title=SHEET_CONFIG)

    config_info = build_config_sheet(ws_config, coordinators)
    master_info = build_master_tracker(
        ws_master,
        jobs,
        max_formula_row=max_formula_row,
        coord_validation_end_row=config_info["coord_validation_end_row"],
        stamp_date=stamp_date,
    )
    matrix_info = build_department_matrix(
        ws_matrix,
        departments,
        max_formula_row=max_formula_row,
        coordinator_count=config_info["coordinator_count"],
        coord_validation_end_row=config_info["coord_validation_end_row"],
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)

    return {
        "output_path": str(output_path),
        "sheets": wb.sheetnames,
        "max_formula_row": max_formula_row,
        "stamp_date": stamp_date.isoformat(),
        "master": master_info,
        "matrix": matrix_info,
        "config": config_info,
    }


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Build University_Recruiters_Master.xlsx from pipeline JSON outputs."
    )
    parser.add_argument("--skill-map", type=Path, default=DEFAULT_SKILL_MAP)
    parser.add_argument("--coordinators", type=Path, default=DEFAULT_COORDINATORS)
    parser.add_argument("--jobs", type=Path, default=DEFAULT_SCORED_JOBS)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    summary = build_workbook(
        skill_map_path=args.skill_map,
        coordinators_path=args.coordinators,
        scored_jobs_path=args.jobs,
        output_path=args.output,
    )
    print(json.dumps(summary, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
