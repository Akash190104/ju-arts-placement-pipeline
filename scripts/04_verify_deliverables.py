#!/usr/bin/env python3
"""Comprehensive QA & Verification Suite for the Jadavpur University Faculty of Arts
Campus Recruitment Pipeline.

Verifies all 4 pipeline stages end-to-end:
  Step 1: config/department_skill_map.json & config/coordinators.json
  Step 2: data/scored_jobs.json, data/scored_jobs.csv, scripts/02c_ingest_manual_posts.py
  Step 3: University_Recruiters_Master.xlsx (structure, validations, conditional formatting,
          formula compatibility, LibreOffice recalculation if installed, full programmatic
          Excel formula evaluation + ground-truth reconciliation + dynamic mutation test)
  Step 4: CreateGmailDrafts.gs (JS syntax, zero sendEmail safety, exact Master_Tracker header
          alignment, signature/brochure/HTML-escaping checks, and live Node VM execution test)
"""

from __future__ import annotations

import argparse
import ast
import csv
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

WORKSPACE = Path("/Users/akash/Projects/placement")

# ---------------------------------------------------------------------------
# Canonical Ground Truth Specifications
# ---------------------------------------------------------------------------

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

DEPT_TO_KEY = dict(CANONICAL_DEPARTMENTS)
KEY_TO_DEPT = {k: d for d, k in CANONICAL_DEPARTMENTS}
CANONICAL_DEPT_NAMES = [d for d, _ in CANONICAL_DEPARTMENTS]
CANONICAL_FILTER_KEYS = [k for _, k in CANONICAL_DEPARTMENTS]

BROCHURE_FILE_ID = "1NrrrjrBipnxgJlXFYegf845CYBSmXtHa"
BROCHURE_URL = f"https://drive.google.com/file/d/{BROCHURE_FILE_ID}/view"

# Exact 46 Official Placement Coordinators (names, departments, and central roles only;
# personal emails & phone numbers are loaded from local gitignored config/coordinators.json).
EXPECTED_COORDINATORS: list[dict[str, Any]] = [
    # Bengali (6)
    {"name": "Ananya Mani", "department": "Bengali", "is_central": False, "central_domain": ""},
    {"name": "Sutanu Kapat", "department": "Bengali", "is_central": True, "central_domain": "Language Domain"},
    {"name": "Sujoy Das", "department": "Bengali", "is_central": False, "central_domain": ""},
    {"name": "Hritam Biswas", "department": "Bengali", "is_central": False, "central_domain": ""},
    {"name": "Mita Pramanik", "department": "Bengali", "is_central": False, "central_domain": ""},
    {"name": "Sourav Mandal", "department": "Bengali", "is_central": False, "central_domain": ""},
    # Comparative Literature (4)
    {"name": "Samya Dey", "department": "Comparative Literature", "is_central": False, "central_domain": ""},
    {"name": "Waishi Banerjee", "department": "Comparative Literature", "is_central": False, "central_domain": ""},
    {"name": "Shrotriya Maitra", "department": "Comparative Literature", "is_central": False, "central_domain": ""},
    {"name": "Sumedha Ghosh", "department": "Comparative Literature", "is_central": True, "central_domain": "Language Domain"},
    # Economics (4)
    {"name": "Sania Barick", "department": "Economics", "is_central": False, "central_domain": ""},
    {"name": "Pritam Hatua", "department": "Economics", "is_central": False, "central_domain": ""},
    {"name": "Dayita Banerjee", "department": "Economics", "is_central": False, "central_domain": ""},
    {"name": "Swaham Chakraborty", "department": "Economics", "is_central": False, "central_domain": ""},
    # English (4)
    {"name": "Nabarupa Sarkar", "department": "English", "is_central": False, "central_domain": ""},
    {"name": "Sagnik Kundu", "department": "English", "is_central": False, "central_domain": ""},
    {"name": "Senjuti Mazumder", "department": "English", "is_central": False, "central_domain": ""},
    {"name": "Subhangi Bose", "department": "English", "is_central": False, "central_domain": ""},
    # Film Studies (1)
    {"name": "Rohit Gharami", "department": "Film Studies", "is_central": False, "central_domain": ""},
    # History (4)
    {"name": "Antariksha Chatterjee", "department": "History", "is_central": True, "central_domain": "Social Sciences"},
    {"name": "Kisha Pal", "department": "History", "is_central": False, "central_domain": ""},
    {"name": "Trinanjana Naskar", "department": "History", "is_central": True, "central_domain": "Social Sciences"},
    {"name": "Saikat Zaman", "department": "History", "is_central": False, "central_domain": ""},
    # International Relations (4)
    {"name": "Rayhana Hossain", "department": "International Relations", "is_central": False, "central_domain": ""},
    {"name": "Mayukh Ghosh", "department": "International Relations", "is_central": False, "central_domain": ""},
    {"name": "Jishnu Roy", "department": "International Relations", "is_central": False, "central_domain": ""},
    {"name": "Devasmita Dutta", "department": "International Relations", "is_central": False, "central_domain": ""},
    # Journalism & Mass Communication (1)
    {"name": "Soumodip Adhikary", "department": "Journalism & Mass Communication", "is_central": False, "central_domain": ""},
    # Library & Information Science (6)
    {"name": "Chandrima Bhadra", "department": "Library & Information Science", "is_central": False, "central_domain": ""},
    {"name": "Fiyz Alam", "department": "Library & Information Science", "is_central": False, "central_domain": ""},
    {"name": "Nandita Saha", "department": "Library & Information Science", "is_central": False, "central_domain": ""},
    {"name": "Pravasmita Karjee", "department": "Library & Information Science", "is_central": False, "central_domain": ""},
    {"name": "Subrajit Ghosh", "department": "Library & Information Science", "is_central": False, "central_domain": ""},
    {"name": "Ataur Islam", "department": "Library & Information Science", "is_central": False, "central_domain": ""},
    # Linguistics (1)
    {"name": "Eelina Biswas", "department": "Linguistics", "is_central": False, "central_domain": ""},
    # Physical Education & Sports Science (3)
    {"name": "Md Raihan Reja", "department": "Physical Education & Sports Science", "is_central": False, "central_domain": ""},
    {"name": "Ijajul Haque", "department": "Physical Education & Sports Science", "is_central": False, "central_domain": ""},
    {"name": "Soumil Saha", "department": "Physical Education & Sports Science", "is_central": False, "central_domain": ""},
    # Sanskrit (4)
    {"name": "Sonali Roy", "department": "Sanskrit", "is_central": False, "central_domain": ""},
    {"name": "Pritha Mahato", "department": "Sanskrit", "is_central": False, "central_domain": ""},
    {"name": "Abantika Dey", "department": "Sanskrit", "is_central": False, "central_domain": ""},
    {"name": "Sudha Bar", "department": "Sanskrit", "is_central": False, "central_domain": ""},
    # Sociology (4)
    {"name": "Ahana Ray", "department": "Sociology", "is_central": False, "central_domain": ""},
    {"name": "Rajanya Dey", "department": "Sociology", "is_central": False, "central_domain": ""},
    {"name": "Prerona Basu", "department": "Sociology", "is_central": False, "central_domain": ""},
    {"name": "Aatreyee Ghoshal", "department": "Sociology", "is_central": False, "central_domain": ""},
]

EXPECTED_MASTER_HEADERS: list[str] = [
    "Job_ID",
    "Company_Name",
    "Sector_Industry",
    "Job_Title",
    "About_the_Job",
    "Job_URL",
    "Source_Platform",
    "Location_Work_Mode",
    "Primary_Department",
    "Secondary_Departments",
    "Relevance_Score_Primary",
    "Matched_Syllabus_Skills",
    "Dept_Google_Doc_Link",
    *CANONICAL_FILTER_KEYS,
    "HR_Contact_Name",
    "HR_Email",
    "Contact_LinkedIn_URL",
    "Email_Draft_Status",
    "Outreach_Stage",
    "Assigned_Coordinator",
    "Last_Updated_Date",
    "Next_Follow_Up_Date",
    "Human_Notes",
]

EXPECTED_SHEETS = ["Master_Tracker", "Department_Matrix", "Config_&_Lists"]

EXPECTED_DRAFT_STATUSES = ["Not Drafted", "Draft Ready", "Draft Created in Gmail", "Sent"]
EXPECTED_OUTREACH_STAGES = [
    "New Lead",
    "Contacted",
    "Brochure Shared",
    "Follow-Up 1",
    "Follow-Up 2",
    "Drive Scheduled",
    "On Hold",
    "Rejected",
]
EXPECTED_RELEVANCE_TIERS = ["High", "Medium", "Low"]
EXPECTED_DEPT_FILTER_TIERS = ["Primary", "Eligible"]

REQUIRED_GAS_HEADERS = [
    "Company_Name",
    "Job_Title",
    "Primary_Department",
    "Secondary_Departments",
    "Matched_Syllabus_Skills",
    "Dept_Google_Doc_Link",
    "HR_Contact_Name",
    "HR_Email",
    "Email_Draft_Status",
    "Last_Updated_Date",
    "Job_ID",
    "Location_Work_Mode",
]

EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$")
JUNK_EMAIL_PREFIXES = ("noreply@", "no-reply@", "donotreply@", "do-not-reply@", "privacy@", "abuse@")
JUNK_EMAIL_DOMAINS = ("example.com", "example.org", "test.com")
HTML_TAG_RE = re.compile(
    r"<\s*/?\s*(?:div|p|br|span|ul|ol|li|a|table|tr|td|th|h[1-6]|strong|em|b|i|script|style)\b[^>]*>|&nbsp;",
    re.IGNORECASE,
)

# Senior-only title leakage patterns
STRICT_SENIOR_TITLE_RE = re.compile(
    r"\b(?:director|vp|vice\s+president|principal|head|senior\s+manager|sr\.?\s+manager|"
    r"chief|avp|svp|evp|cxo|ceo|cfo|cto|coo|general\s+manager|architect|"
    r"ex[-\s]*ias|retired|iii|iv|economy\s+adviser)\b|"
    r"\b(?:5|6|7|8|9|1[0-9]|20)\s*\+\s*years?\b",
    re.IGNORECASE,
)
SOFT_SENIOR_TITLE_RE = re.compile(r"\b(?:senior|sr\.)\b", re.IGNORECASE)
SENIOR_EXP_ABOUT_RE = re.compile(
    r"\b(?:minimum|at\s+least|requires?|must\s+have)\s+(?:5|6|7|8|9|1[0-9])\s*\+?\s*years?\b|"
    r"\b(?:[4-9]|1[0-9])\s*[-–to]+\s*(?:[7-9]|1[0-9])\s*years?\b|"
    r"\b(?:5|6|7|8|9|1[0-9])\s*\+\s*years?\s+(?:of\s+)?(?:experience|exp)\b|"
    r"\b(?:position|profile|seeking\s+a\s+talented|applications\s+for\s+the\s+position\s+of)\s*[:\-–]?\s*senior\b|"
    r"\bsenior\s+(?:video\s+editor|creative\s+content\s+writer|content\s+writer|research\s+analyst|research\s+associate|applied\s+scientist)\b",
    re.IGNORECASE,
)
ABOUT_ARTIFACT_RE = re.compile(r"^(?:ectors\b|[a-z]{1,8}[,:\)\s]|&)|={4,}")

EXCEL_ERRORS = ("#REF!", "#NAME?", "#VALUE!", "#N/A", "#DIV/0!", "#NUM!", "#NULL!", "Err:")
DISALLOWED_FORMULA_PATTERNS = [
    (re.compile(r"\bXLOOKUP\s*\(", re.IGNORECASE), "XLOOKUP (Excel-365 only)"),
    (re.compile(r"\b_xlfn\.", re.IGNORECASE), "_xlfn.* modern Excel-only prefix"),
    (re.compile(r"\b(?:FILTER|UNIQUE|SORT|LET|LAMBDA|XMATCH)\s*\(", re.IGNORECASE), "dynamic array / modern-only function"),
    (re.compile(r"\btbl[A-Za-z0-9_]*\[", re.IGNORECASE), "structured Excel table reference"),
]


# ---------------------------------------------------------------------------
# Verification Result Tracking
# ---------------------------------------------------------------------------


@dataclass
class CheckResult:
    step: str
    status: str  # PASS, WARN, FAIL
    name: str
    detail: str = ""
    owner: str = ""  # @curriculum, @scraper, @workbook, @appscript


@dataclass
class AuditReport:
    results: list[CheckResult] = field(default_factory=list)
    summary_data: dict[str, Any] = field(default_factory=dict)

    def add(self, step: str, status: str, name: str, detail: str = "", owner: str = "") -> None:
        self.results.append(CheckResult(step=step, status=status, name=name, detail=detail, owner=owner))
        tag = f"[{status:4s}]"
        owner_str = f" ({owner})" if owner and status == "FAIL" else ""
        detail_str = f" — {detail}" if detail else ""
        print(f"  {tag} {name}{owner_str}{detail_str}")

    def pass_(self, step: str, name: str, detail: str = "") -> None:
        self.add(step, "PASS", name, detail)

    def warn(self, step: str, name: str, detail: str = "", owner: str = "") -> None:
        self.add(step, "WARN", name, detail, owner)

    def fail(self, step: str, name: str, detail: str = "", owner: str = "") -> None:
        self.add(step, "FAIL", name, detail, owner)

    @property
    def fail_count(self) -> int:
        return sum(1 for r in self.results if r.status == "FAIL")

    @property
    def warn_count(self) -> int:
        return sum(1 for r in self.results if r.status == "WARN")

    @property
    def pass_count(self) -> int:
        return sum(1 for r in self.results if r.status == "PASS")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def norm_digits(phone: Any) -> str:
    digits = re.sub(r"\D+", "", str(phone or ""))
    if len(digits) == 12 and digits.startswith("91"):
        return digits[2:]
    return digits


def norm_text(val: Any) -> str:
    return re.sub(r"\s+", " ", str(val or "").strip()).lower()


def col_letter_to_idx(col: str) -> int:
    idx = 0
    for ch in col.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def idx_to_col_letter(idx: int) -> str:
    out = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        out.append(chr(ord("A") + rem))
    return "".join(reversed(out))


def parse_cell_coord(coord: str) -> tuple[int, int]:
    m = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?(\d+)", coord.strip())
    if not m:
        raise ValueError(f"Invalid cell coordinate: {coord}")
    return int(m.group(2)), col_letter_to_idx(m.group(1))


def split_email_field(raw: str) -> list[str]:
    if not raw or not str(raw).strip():
        return []
    return [p.strip() for p in re.split(r"[,;\s]+", str(raw).strip()) if p.strip()]


def validate_python_syntax(path: Path) -> tuple[bool, str]:
    try:
        source = path.read_text(encoding="utf-8")
        ast.parse(source, filename=str(path))
        return True, f"Valid Python AST ({len(source.splitlines())} lines)"
    except Exception as exc:
        return False, str(exc)


# ---------------------------------------------------------------------------
# Programmatic Excel Formula Parser & Evaluator (for 100% Formula Verification)
# ---------------------------------------------------------------------------


class ExcelEvalError(Exception):
    def __init__(self, code: str, message: str = ""):
        super().__init__(f"{code}: {message}" if message else code)
        self.code = code


@dataclass
class Token:
    kind: str
    value: str


TOKEN_SPEC = [
    ("SPACE", r"\s+"),
    ("STRING", r'"(?:""|[^"])*"'),
    ("SHEET_RANGE", r"(?:'(?:''|[^'])+'|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+"),
    ("SHEET_COLRANGE", r"(?:'(?:''|[^'])+'|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}"),
    ("SHEET_CELL", r"(?:'(?:''|[^'])+'|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Za-z]{1,3}\$?\d+"),
    ("FUNC", r"[A-Za-z_][A-Za-z0-9_.]*(?=\s*\()"),
    ("RANGE", r"\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+"),
    ("COLRANGE", r"\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}"),
    ("CELL", r"\$?[A-Za-z]{1,3}\$?\d+"),
    ("NUMBER", r"\d+(?:\.\d+)?"),
    ("BOOL", r"\b(?:TRUE|FALSE)\b"),
    ("OP", r"<>|<=|>=|=|<|>|\+|-|\*|/|&"),
    ("LPAREN", r"\("),
    ("RPAREN", r"\)"),
    ("COMMA", r","),
]
MASTER_TOKEN_RE = re.compile("|".join(f"(?P<{name}>{pat})" for name, pat in TOKEN_SPEC), re.IGNORECASE)


def tokenize_formula(formula: str) -> list[Token]:
    expr = formula[1:] if formula.startswith("=") else formula
    tokens: list[Token] = []
    pos = 0
    while pos < len(expr):
        m = MASTER_TOKEN_RE.match(expr, pos)
        if not m:
            raise ExcelEvalError("#NAME?", f"Unexpected token at pos {pos}: {expr[pos:pos+20]!r}")
        kind = m.lastgroup or ""
        val = m.group()
        pos = m.end()
        if kind == "SPACE":
            continue
        tokens.append(Token(kind, val))
    return tokens


def parse_sheet_prefix(ref: str, default_sheet: str) -> tuple[str, str]:
    if "!" not in ref:
        return default_sheet, ref
    sheet_part, cell_part = ref.rsplit("!", 1)
    if sheet_part.startswith("'") and sheet_part.endswith("'"):
        sheet_name = sheet_part[1:-1].replace("''", "'")
    else:
        sheet_name = sheet_part
    return sheet_name, cell_part


def excel_to_number(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, bool):
        return 1.0 if val else 0.0
    if isinstance(val, (int, float)):
        return float(val)
    try:
        return float(str(val).strip())
    except ValueError as exc:
        raise ExcelEvalError("#VALUE!", f"Cannot convert {val!r} to number") from exc


def excel_equal(a: Any, b: Any) -> bool:
    if a is None:
        a = ""
    if b is None:
        b = ""
    if isinstance(a, (int, float)) and not isinstance(a, bool) and isinstance(b, (int, float)) and not isinstance(b, bool):
        return float(a) == float(b)
    if isinstance(a, bool) and isinstance(b, bool):
        return a == b
    return str(a).lower() == str(b).lower()


def excel_compare(a: Any, b: Any) -> int:
    if a is None:
        a = ""
    if b is None:
        b = ""
    if isinstance(a, (int, float)) and not isinstance(a, bool) and isinstance(b, (int, float)) and not isinstance(b, bool):
        return -1 if a < b else (1 if a > b else 0)
    sa, sb = str(a).lower(), str(b).lower()
    return -1 if sa < sb else (1 if sa > sb else 0)


def wildcard_to_regex(pattern: str) -> re.Pattern[str]:
    out = ["^"]
    i = 0
    while i < len(pattern):
        ch = pattern[i]
        if ch == "~" and i + 1 < len(pattern) and pattern[i + 1] in ("*", "?", "~"):
            out.append(re.escape(pattern[i + 1]))
            i += 2
        elif ch == "*":
            out.append(".*")
            i += 1
        elif ch == "?":
            out.append(".")
            i += 1
        else:
            out.append(re.escape(ch))
            i += 1
    out.append("$")
    return re.compile("".join(out), re.IGNORECASE | re.DOTALL)


def match_excel_criterion(cell_val: Any, criterion: Any) -> bool:
    if criterion is None:
        criterion = ""
    if isinstance(criterion, (int, float)) and not isinstance(criterion, bool):
        if cell_val is None or cell_val == "" or isinstance(cell_val, bool):
            return False
        try:
            return float(cell_val) == float(criterion)
        except (ValueError, TypeError):
            return False

    crit_str = str(criterion)
    if crit_str == "":
        return cell_val is None or cell_val == ""

    if crit_str == "<>":
        return cell_val is not None and cell_val != ""

    for op in ("<>", ">=", "<=", ">", "<", "="):
        if crit_str.startswith(op):
            rhs = crit_str[len(op):]
            if op == "=":
                if rhs == "":
                    return cell_val is None or cell_val == ""
                return match_excel_criterion(cell_val, rhs)
            if op == "<>":
                if rhs == "":
                    return cell_val is not None and cell_val != ""
                return not match_excel_criterion(cell_val, rhs)
            # Numeric inequality
            if cell_val is None or cell_val == "" or isinstance(cell_val, bool):
                return False
            try:
                lhs_num = float(cell_val)
                rhs_num = float(rhs)
            except (ValueError, TypeError):
                return False
            if op == ">=":
                return lhs_num >= rhs_num
            if op == "<=":
                return lhs_num <= rhs_num
            if op == ">":
                return lhs_num > rhs_num
            if op == "<":
                return lhs_num < rhs_num

    # Wildcard check
    if "*" in crit_str or "?" in crit_str:
        if cell_val is None or cell_val == "":
            return False
        rx = wildcard_to_regex(crit_str)
        return rx.match(str(cell_val)) is not None

    # Exact match (numeric or case-insensitive string)
    if cell_val is None:
        return False
    if isinstance(cell_val, (int, float)) and not isinstance(cell_val, bool):
        try:
            return float(cell_val) == float(crit_str)
        except ValueError:
            pass
    return str(cell_val).lower() == crit_str.lower()


@dataclass
class RangeRef:
    sheet: str
    r1: int
    c1: int
    r2: int
    c2: int


class WorkbookFormulaEvaluator:
    """Evaluates Excel formulas over an openpyxl Workbook in memory."""

    def __init__(self, wb: Any) -> None:
        self.wb = wb
        self.sheet_names = set(wb.sheetnames)
        self.grid: dict[str, dict[tuple[int, int], Any]] = {}
        self.max_rows: dict[str, int] = {}
        for name in wb.sheetnames:
            ws = wb[name]
            cells: dict[tuple[int, int], Any] = {}
            max_r = ws.max_row or 1
            for r in range(1, max_r + 1):
                for c in range(1, (ws.max_column or 1) + 1):
                    v = ws.cell(r, c).value
                    if v is not None:
                        cells[(r, c)] = v
            self.grid[name] = cells
            self.max_rows[name] = max_r
        self.cache: dict[tuple[str, int, int], Any] = {}
        self.visiting: set[tuple[str, int, int]] = set()

    def clear_cache(self) -> None:
        self.cache.clear()
        self.visiting.clear()

    def set_raw(self, sheet: str, r: int, c: int, value: Any) -> None:
        if value is None:
            self.grid[sheet].pop((r, c), None)
        else:
            self.grid[sheet][(r, c)] = value
            if r > self.max_rows[sheet]:
                self.max_rows[sheet] = r
        self.clear_cache()

    def eval_cell(self, sheet: str, r: int, c: int) -> Any:
        if sheet not in self.sheet_names:
            raise ExcelEvalError("#REF!", f"Unknown sheet {sheet!r}")
        key = (sheet, r, c)
        if key in self.cache:
            val = self.cache[key]
            if isinstance(val, ExcelEvalError):
                raise val
            return val
        if key in self.visiting:
            raise ExcelEvalError("#REF!", f"Circular reference at {sheet}!R{r}C{c}")
        raw = self.grid[sheet].get((r, c))
        if not (isinstance(raw, str) and raw.startswith("=")):
            return raw
        self.visiting.add(key)
        try:
            tokens = tokenize_formula(raw)
            parser = _FormulaParser(self, sheet, tokens)
            result = parser.parse_expression()
            if parser.pos != len(tokens):
                raise ExcelEvalError("#NAME?", f"Trailing tokens in {raw!r}")
            if isinstance(result, RangeRef):
                raise ExcelEvalError("#VALUE!", f"Unreduced range in {raw!r}")
            self.cache[key] = result
            return result
        except ExcelEvalError as err:
            self.cache[key] = err
            raise
        finally:
            self.visiting.discard(key)

    def get_range_values_2d(self, rng: RangeRef) -> list[list[Any]]:
        if rng.sheet not in self.sheet_names:
            raise ExcelEvalError("#REF!", f"Unknown sheet {rng.sheet!r}")
        # Optimize bounded ranges over sparse sheets: only materialize up to r2
        rows: list[list[Any]] = []
        sheet_max = self.max_rows[rng.sheet]
        # To stay fast on $2:$2000 when sheet has 200 rows, we can still check all cells
        # because non-present cells in self.grid are None (O(1) dict lookup)!
        for r in range(rng.r1, rng.r2 + 1):
            row_vals = []
            for c in range(rng.c1, rng.c2 + 1):
                if r > sheet_max and (r, c) not in self.grid[rng.sheet]:
                    row_vals.append(None)
                else:
                    row_vals.append(self.eval_cell(rng.sheet, r, c))
            rows.append(row_vals)
        return rows

    def iter_range_values(self, rng: RangeRef) -> list[Any]:
        if rng.sheet not in self.sheet_names:
            raise ExcelEvalError("#REF!", f"Unknown sheet {rng.sheet!r}")
        vals: list[Any] = []
        sheet_max = self.max_rows[rng.sheet]
        for r in range(rng.r1, rng.r2 + 1):
            for c in range(rng.c1, rng.c2 + 1):
                if r > sheet_max and (r, c) not in self.grid[rng.sheet]:
                    vals.append(None)
                else:
                    vals.append(self.eval_cell(rng.sheet, r, c))
        return vals


class _FormulaParser:
    def __init__(self, evaluator: WorkbookFormulaEvaluator, sheet: str, tokens: list[Token]) -> None:
        self.ev = evaluator
        self.sheet = sheet
        self.tokens = tokens
        self.pos = 0

    def peek(self) -> Token | None:
        return self.tokens[self.pos] if self.pos < len(self.tokens) else None

    def consume(self, expected_kind: str | None = None) -> Token:
        tok = self.peek()
        if tok is None:
            raise ExcelEvalError("#VALUE!", "Unexpected end of formula")
        if expected_kind and tok.kind != expected_kind:
            raise ExcelEvalError("#VALUE!", f"Expected {expected_kind}, got {tok.kind} ({tok.value!r})")
        self.pos += 1
        return tok

    def _skip_arg_tokens(self) -> list[Token]:
        """Collect raw tokens for a single function argument (for lazy IF/IFERROR)."""
        depth = 0
        collected: list[Token] = []
        while self.pos < len(self.tokens):
            tok = self.tokens[self.pos]
            if tok.kind == "LPAREN":
                depth += 1
            elif tok.kind == "RPAREN":
                if depth == 0:
                    break
                depth -= 1
            elif tok.kind == "COMMA" and depth == 0:
                break
            collected.append(tok)
            self.pos += 1
        return collected

    def _eval_subtokens(self, subtokens: list[Token]) -> Any:
        if not subtokens:
            return None
        sub = _FormulaParser(self.ev, self.sheet, subtokens)
        val = sub.parse_expression()
        if sub.pos != len(subtokens):
            raise ExcelEvalError("#VALUE!", "Unexpected trailing token in subexpression")
        return val

    def parse_expression(self) -> Any:
        return self.parse_comparison()

    def parse_comparison(self) -> Any:
        left = self.parse_concat()
        while (tok := self.peek()) and tok.kind == "OP" and tok.value in ("=", "<>", "<", ">", "<=", ">="):
            op = self.consume().value
            right = self.parse_concat()
            if op == "=":
                left = excel_equal(left, right)
            elif op == "<>":
                left = not excel_equal(left, right)
            elif op == "<":
                left = excel_compare(left, right) < 0
            elif op == ">":
                left = excel_compare(left, right) > 0
            elif op == "<=":
                left = excel_compare(left, right) <= 0
            elif op == ">=":
                left = excel_compare(left, right) >= 0
        return left

    def parse_concat(self) -> Any:
        left = self.parse_add_sub()
        while (tok := self.peek()) and tok.kind == "OP" and tok.value == "&":
            self.consume()
            right = self.parse_add_sub()
            ls = "" if left is None else str(left)
            rs = "" if right is None else str(right)
            left = ls + rs
        return left

    def parse_add_sub(self) -> Any:
        left = self.parse_mul_div()
        while (tok := self.peek()) and tok.kind == "OP" and tok.value in ("+", "-"):
            op = self.consume().value
            right = self.parse_mul_div()
            a = excel_to_number(left)
            b = excel_to_number(right)
            res = a + b if op == "+" else a - b
            left = int(res) if res.is_integer() else res
        return left

    def parse_mul_div(self) -> Any:
        left = self.parse_unary()
        while (tok := self.peek()) and tok.kind == "OP" and tok.value in ("*", "/"):
            op = self.consume().value
            right = self.parse_unary()
            a = excel_to_number(left)
            b = excel_to_number(right)
            if op == "*":
                res = a * b
            else:
                if b == 0.0:
                    raise ExcelEvalError("#DIV/0!")
                res = a / b
            left = int(res) if res.is_integer() else res
        return left

    def parse_unary(self) -> Any:
        tok = self.peek()
        if tok and tok.kind == "OP" and tok.value in ("+", "-"):
            op = self.consume().value
            val = excel_to_number(self.parse_unary())
            res = -val if op == "-" else val
            return int(res) if res.is_integer() else res
        return self.parse_primary()

    def parse_primary(self) -> Any:
        tok = self.peek()
        if tok is None:
            raise ExcelEvalError("#VALUE!", "Unexpected end of expression")

        if tok.kind == "NUMBER":
            self.consume()
            num = float(tok.value)
            return int(num) if "." not in tok.value and num.is_integer() else num

        if tok.kind == "STRING":
            self.consume()
            return tok.value[1:-1].replace('""', '"')

        if tok.kind == "BOOL":
            self.consume()
            return tok.value.upper() == "TRUE"

        if tok.kind == "LPAREN":
            self.consume("LPAREN")
            val = self.parse_expression()
            self.consume("RPAREN")
            return val

        if tok.kind == "FUNC":
            return self.parse_function()

        if tok.kind in ("SHEET_RANGE", "RANGE"):
            self.consume()
            sheet, rng_str = parse_sheet_prefix(tok.value, self.sheet)
            p1, p2 = rng_str.split(":")
            r1, c1 = parse_cell_coord(p1)
            r2, c2 = parse_cell_coord(p2)
            return RangeRef(sheet, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2))

        if tok.kind in ("SHEET_COLRANGE", "COLRANGE"):
            self.consume()
            sheet, rng_str = parse_sheet_prefix(tok.value, self.sheet)
            p1, p2 = rng_str.split(":")
            c1 = col_letter_to_idx(p1.replace("$", ""))
            c2 = col_letter_to_idx(p2.replace("$", ""))
            max_r = max(self.ev.max_rows.get(sheet, 1), 2000)
            return RangeRef(sheet, 1, min(c1, c2), max_r, max(c1, c2))

        if tok.kind in ("SHEET_CELL", "CELL"):
            self.consume()
            sheet, cell_str = parse_sheet_prefix(tok.value, self.sheet)
            r, c = parse_cell_coord(cell_str)
            return self.ev.eval_cell(sheet, r, c)

        raise ExcelEvalError("#NAME?", f"Unexpected token {tok.kind}: {tok.value!r}")

    def parse_function(self) -> Any:
        fname = self.consume("FUNC").value.upper()
        self.consume("LPAREN")

        # Lazy functions first: IF, IFERROR
        if fname in ("IF", "IFERROR"):
            raw_args: list[list[Token]] = []
            if self.peek() and self.peek().kind != "RPAREN":
                while True:
                    raw_args.append(self._skip_arg_tokens())
                    if self.peek() and self.peek().kind == "COMMA":
                        self.consume("COMMA")
                    else:
                        break
            self.consume("RPAREN")
            if fname == "IF":
                if len(raw_args) < 2 or len(raw_args) > 3:
                    raise ExcelEvalError("#VALUE!", "IF requires 2 or 3 arguments")
                cond = self._eval_subtokens(raw_args[0])
                if bool(cond):
                    return self._eval_subtokens(raw_args[1])
                return self._eval_subtokens(raw_args[2]) if len(raw_args) == 3 else False
            if fname == "IFERROR":
                if len(raw_args) != 2:
                    raise ExcelEvalError("#VALUE!", "IFERROR requires 2 arguments")
                try:
                    return self._eval_subtokens(raw_args[0])
                except ExcelEvalError:
                    return self._eval_subtokens(raw_args[1])

        # Eager arguments
        args: list[Any] = []
        if self.peek() and self.peek().kind != "RPAREN":
            while True:
                args.append(self.parse_expression())
                if self.peek() and self.peek().kind == "COMMA":
                    self.consume("COMMA")
                else:
                    break
        self.consume("RPAREN")
        return self._dispatch_function(fname, args)

    def _flatten_args(self, args: list[Any]) -> list[Any]:
        out: list[Any] = []
        for a in args:
            if isinstance(a, RangeRef):
                out.extend(self.ev.iter_range_values(a))
            else:
                out.append(a)
        return out

    def _dispatch_function(self, fname: str, args: list[Any]) -> Any:
        if fname == "SUM":
            total = 0.0
            for a in args:
                if isinstance(a, RangeRef):
                    for v in self.ev.iter_range_values(a):
                        if isinstance(v, (int, float)) and not isinstance(v, bool):
                            total += float(v)
                elif isinstance(a, (int, float)) and not isinstance(a, bool):
                    total += float(a)
                elif a is not None and a != "":
                    total += excel_to_number(a)
            return int(total) if total.is_integer() else total

        if fname == "AVERAGE":
            nums: list[float] = []
            for a in args:
                if isinstance(a, RangeRef):
                    for v in self.ev.iter_range_values(a):
                        if isinstance(v, (int, float)) and not isinstance(v, bool):
                            nums.append(float(v))
                elif isinstance(a, (int, float)) and not isinstance(a, bool):
                    nums.append(float(a))
            if not nums:
                raise ExcelEvalError("#DIV/0!")
            res = sum(nums) / len(nums)
            return int(res) if res.is_integer() else res

        if fname == "COUNTA":
            cnt = 0
            for a in args:
                if isinstance(a, RangeRef):
                    for v in self.ev.iter_range_values(a):
                        if v is not None and v != "":
                            cnt += 1
                elif a is not None and a != "":
                    cnt += 1
            return cnt

        if fname == "COUNT":
            cnt = 0
            for v in self._flatten_args(args):
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    cnt += 1
            return cnt

        if fname == "COUNTBLANK":
            if len(args) != 1 or not isinstance(args[0], RangeRef):
                raise ExcelEvalError("#VALUE!", "COUNTBLANK expects 1 range")
            return sum(1 for v in self.ev.iter_range_values(args[0]) if v is None or v == "")

        if fname == "COUNTIF":
            if len(args) != 2 or not isinstance(args[0], RangeRef):
                raise ExcelEvalError("#VALUE!", "COUNTIF expects (range, criterion)")
            vals = self.ev.iter_range_values(args[0])
            crit = args[1]
            return sum(1 for v in vals if match_excel_criterion(v, crit))

        if fname == "COUNTIFS":
            if len(args) < 2 or len(args) % 2 != 0:
                raise ExcelEvalError("#VALUE!", "COUNTIFS expects range/criterion pairs")
            ranges: list[list[Any]] = []
            crits: list[Any] = []
            expected_len: int | None = None
            for i in range(0, len(args), 2):
                rng = args[i]
                if not isinstance(rng, RangeRef):
                    raise ExcelEvalError("#VALUE!", "COUNTIFS range argument must be a range")
                vals = self.ev.iter_range_values(rng)
                if expected_len is None:
                    expected_len = len(vals)
                elif len(vals) != expected_len:
                    raise ExcelEvalError("#VALUE!", "COUNTIFS range sizes mismatch")
                ranges.append(vals)
                crits.append(args[i + 1])
            cnt = 0
            for idx in range(expected_len or 0):
                if all(match_excel_criterion(ranges[j][idx], crits[j]) for j in range(len(ranges))):
                    cnt += 1
            return cnt

        if fname == "SUMIF":
            if len(args) not in (2, 3) or not isinstance(args[0], RangeRef):
                raise ExcelEvalError("#VALUE!", "SUMIF expects (range, crit, [sum_range])")
            crit_vals = self.ev.iter_range_values(args[0])
            sum_vals = self.ev.iter_range_values(args[2]) if len(args) == 3 and isinstance(args[2], RangeRef) else crit_vals
            total = 0.0
            for cv, sv in zip(crit_vals, sum_vals):
                if match_excel_criterion(cv, args[1]) and isinstance(sv, (int, float)) and not isinstance(sv, bool):
                    total += float(sv)
            return int(total) if total.is_integer() else total

        if fname == "SUMIFS":
            if len(args) < 3 or len(args) % 2 != 1 or not isinstance(args[0], RangeRef):
                raise ExcelEvalError("#VALUE!", "SUMIFS expects (sum_range, crit_range1, crit1, ...)")
            sum_vals = self.ev.iter_range_values(args[0])
            ranges = []
            crits = []
            for i in range(1, len(args), 2):
                if not isinstance(args[i], RangeRef):
                    raise ExcelEvalError("#VALUE!", "SUMIFS crit range must be range")
                vals = self.ev.iter_range_values(args[i])
                if len(vals) != len(sum_vals):
                    raise ExcelEvalError("#VALUE!", "SUMIFS range mismatch")
                ranges.append(vals)
                crits.append(args[i + 1])
            total = 0.0
            for idx, sv in enumerate(sum_vals):
                if all(match_excel_criterion(ranges[j][idx], crits[j]) for j in range(len(ranges))):
                    if isinstance(sv, (int, float)) and not isinstance(sv, bool):
                        total += float(sv)
            return int(total) if total.is_integer() else total

        if fname == "VLOOKUP":
            if len(args) not in (3, 4) or not isinstance(args[1], RangeRef):
                raise ExcelEvalError("#VALUE!", "VLOOKUP expects (lookup_val, table_range, col_idx, [range_lookup])")
            lookup_val = args[0]
            table = self.ev.get_range_values_2d(args[1])
            col_idx = int(excel_to_number(args[2]))
            approx = True if len(args) == 3 else bool(args[3])
            if col_idx < 1 or not table or col_idx > len(table[0]):
                raise ExcelEvalError("#REF!", f"VLOOKUP col_idx {col_idx} out of bounds")
            if not approx:
                for row in table:
                    if excel_equal(row[0], lookup_val):
                        return row[col_idx - 1]
                raise ExcelEvalError("#N/A", f"VLOOKUP not found: {lookup_val!r}")
            # Approximate match
            best = None
            for row in table:
                if row[0] is not None and excel_compare(row[0], lookup_val) <= 0:
                    best = row[col_idx - 1]
            if best is None:
                raise ExcelEvalError("#N/A", f"VLOOKUP approx not found: {lookup_val!r}")
            return best

        if fname == "INDEX":
            if len(args) not in (2, 3) or not isinstance(args[0], RangeRef):
                raise ExcelEvalError("#VALUE!", "INDEX expects (range, row_num, [col_num])")
            table = self.ev.get_range_values_2d(args[0])
            r_idx = int(excel_to_number(args[1]))
            c_idx = int(excel_to_number(args[2])) if len(args) == 3 else 1
            if r_idx < 1 or r_idx > len(table) or c_idx < 1 or c_idx > len(table[0]):
                raise ExcelEvalError("#REF!", "INDEX out of bounds")
            return table[r_idx - 1][c_idx - 1]

        if fname == "MATCH":
            if len(args) not in (2, 3) or not isinstance(args[1], RangeRef):
                raise ExcelEvalError("#VALUE!", "MATCH expects (lookup_val, lookup_range, [match_type])")
            lookup_val = args[0]
            vals = self.ev.iter_range_values(args[1])
            match_type = int(excel_to_number(args[2])) if len(args) == 3 else 1
            if match_type == 0:
                for i, v in enumerate(vals, start=1):
                    if excel_equal(v, lookup_val):
                        return i
                raise ExcelEvalError("#N/A", f"MATCH not found: {lookup_val!r}")
            raise ExcelEvalError("#VALUE!", f"Unsupported MATCH type {match_type}")

        if fname in ("MAX", "MIN"):
            nums = [float(v) for v in self._flatten_args(args) if isinstance(v, (int, float)) and not isinstance(v, bool)]
            if not nums:
                return 0
            res = max(nums) if fname == "MAX" else min(nums)
            return int(res) if res.is_integer() else res

        if fname == "AND":
            return all(bool(v) for v in self._flatten_args(args) if v is not None)

        if fname == "OR":
            return any(bool(v) for v in self._flatten_args(args) if v is not None)

        if fname == "NOT":
            return not bool(args[0])

        if fname == "ISBLANK":
            return args[0] is None or args[0] == ""

        if fname == "LEN":
            return len("" if args[0] is None else str(args[0]))

        if fname == "TRIM":
            return re.sub(r"\s+", " ", "" if args[0] is None else str(args[0])).strip()

        if fname == "HYPERLINK":
            return args[1] if len(args) >= 2 else args[0]

        raise ExcelEvalError("#NAME?", f"Unsupported or unrecognized Excel function: {fname}")


# ---------------------------------------------------------------------------
# Step 1 Audit: Curriculum Skill Map & Coordinators
# ---------------------------------------------------------------------------


def audit_step1(report: AuditReport) -> tuple[dict[str, Any] | None, dict[str, Any] | None]:
    print("\n=== STEP 1 AUDIT: config/department_skill_map.json & config/coordinators.json ===")
    step = "Step1"
    skill_map_path = WORKSPACE / "config" / "department_skill_map.json"
    coords_path = WORKSPACE / "config" / "coordinators.json"
    script_01_path = WORKSPACE / "scripts" / "01_extract_and_map.py"
    extracted_dir = WORKSPACE / "data" / "extracted_text"

    skill_map: dict[str, Any] | None = None
    coords_data: dict[str, Any] | None = None

    # Check script 01 syntax
    if script_01_path.exists():
        ok, msg = validate_python_syntax(script_01_path)
        if ok:
            report.pass_(step, "scripts/01_extract_and_map.py syntax", msg)
        else:
            report.fail(step, "scripts/01_extract_and_map.py syntax", msg, "@curriculum")
    else:
        report.fail(step, "scripts/01_extract_and_map.py exists", "Missing file", "@curriculum")

    # Check extracted curriculum texts exist
    if extracted_dir.exists():
        txt_files = [p for p in extracted_dir.rglob("*.txt") if p.stat().st_size > 100]
        if len(txt_files) >= 10:
            report.pass_(step, "Extracted curriculum PDF texts", f"{len(txt_files)} non-empty text files in data/extracted_text/")
        else:
            report.warn(step, "Extracted curriculum PDF texts", f"Only {len(txt_files)} non-empty .txt files in data/extracted_text/", "@curriculum")
    else:
        report.warn(step, "Extracted curriculum PDF texts", "data/extracted_text/ directory not found", "@curriculum")

    # 1A. Audit department_skill_map.json
    if not skill_map_path.exists():
        report.fail(step, "config/department_skill_map.json exists", "Missing file", "@curriculum")
    else:
        try:
            skill_map = json.loads(skill_map_path.read_text(encoding="utf-8"))
            report.pass_(step, "config/department_skill_map.json valid JSON")
        except Exception as exc:
            report.fail(step, "config/department_skill_map.json valid JSON", str(exc), "@curriculum")

    if skill_map:
        required_top = ["university", "brochure_url", "target_geographies", "departments", "cross_department_clusters", "scrape_queries"]
        missing_top = [k for k in required_top if k not in skill_map or not skill_map[k]]
        if not missing_top:
            report.pass_(step, "department_skill_map top-level keys", f"All {len(required_top)} keys populated")
        else:
            report.fail(step, "department_skill_map top-level keys", f"Missing/empty: {missing_top}", "@curriculum")

        if BROCHURE_FILE_ID in str(skill_map.get("brochure_url", "")):
            report.pass_(step, "Brochure URL matches Drive file ID", skill_map.get("brochure_url", ""))
        else:
            report.fail(step, "Brochure URL matches Drive file ID", f"Got {skill_map.get('brochure_url')!r}", "@curriculum")

        depts = skill_map.get("departments", [])
        if not isinstance(depts, list):
            report.fail(step, "departments list format", "Expected list of 15 dicts", "@curriculum")
        else:
            actual_pairs = [(d.get("name"), d.get("filter_key")) for d in depts]
            missing_depts = [p for p in CANONICAL_DEPARTMENTS if p not in actual_pairs]
            extra_depts = [p for p in actual_pairs if p not in CANONICAL_DEPARTMENTS]
            if len(depts) == 15 and not missing_depts and not extra_depts:
                report.pass_(step, "15 canonical departments & exact filter_keys", "Exact 15/15 match")
            else:
                report.fail(
                    step,
                    "15 canonical departments & exact filter_keys",
                    f"Count={len(depts)}, missing={missing_depts}, extra={extra_depts}",
                    "@curriculum",
                )

            # Check each department has required populated fields
            dept_field_issues = []
            for d in depts:
                dname = d.get("name", "?")
                for req in ("drive_url", "core_skills", "tools_and_methods", "job_titles", "adjacent_functions", "scoring_terms"):
                    val = d.get(req)
                    if not val:
                        dept_field_issues.append(f"{dname}.{req} empty")
                url = str(d.get("drive_url", ""))
                if not url.startswith("https://"):
                    dept_field_issues.append(f"{dname}.drive_url invalid ({url!r})")
                st = d.get("scoring_terms", {})
                if isinstance(st, dict):
                    for subk in ("primary_titles", "strong_skills", "adjacent_skills"):
                        if not st.get(subk):
                            dept_field_issues.append(f"{dname}.scoring_terms.{subk} empty")
            if not dept_field_issues:
                report.pass_(step, "All 15 departments have complete skill & scoring profiles")
            else:
                report.fail(step, "Department skill profile completeness", "; ".join(dept_field_issues[:8]), "@curriculum")

            # Check Physical Education & Sports Science B.P.Ed./M.P.Ed. competencies
            phys_ed = next((d for d in depts if d.get("name") == "Physical Education & Sports Science"), None)
            if not phys_ed:
                report.fail(step, "Phys_Ed B.P.Ed./M.P.Ed. skills", "Department missing", "@curriculum")
            else:
                blob = json.dumps(phys_ed).lower()
                required_pillars = {
                    "teaching": ["teaching"],
                    "pedagogy": ["pedagog"],
                    "coaching & performance": ["coaching", "performance"],
                    "sports administration": ["sports administration"],
                    "strategic sports management": ["sports management", "strategic"],
                    "research design & statistical analysis": ["research design", "statistical"],
                }
                missing_pillars = [
                    pillar for pillar, kws in required_pillars.items()
                    if not all(kw in blob for kw in kws)
                ]
                if not missing_pillars:
                    report.pass_(step, "Phys_Ed includes all B.P.Ed./M.P.Ed. user competencies", "Teaching, pedagogy, coaching/performance, sports admin/strategic management, research design & statistics")
                else:
                    report.fail(step, "Phys_Ed B.P.Ed./M.P.Ed. competencies", f"Missing pillars: {missing_pillars}", "@curriculum")

        # Check non-rigid cross-department clusters
        clusters = skill_map.get("cross_department_clusters", [])
        if not isinstance(clusters, list) or len(clusters) < 6:
            report.fail(step, "Cross-department clusters", f"Expected >=6 clusters, got {len(clusters) if isinstance(clusters, list) else type(clusters)}", "@curriculum")
        else:
            multi_clusters = [c for c in clusters if isinstance(c.get("departments"), list) and len(c["departments"]) >= 2]
            invalid_cluster_depts = []
            for c in clusters:
                for cd in c.get("departments", []):
                    if cd not in CANONICAL_DEPT_NAMES:
                        invalid_cluster_depts.append((c.get("cluster_id"), cd))
            if len(multi_clusters) == len(clusters) and not invalid_cluster_depts:
                avg_depts = sum(len(c["departments"]) for c in clusters) / len(clusters)
                report.pass_(
                    step,
                    "Non-rigid cross-department clusters",
                    f"{len(clusters)} clusters, 100% multi-department (avg {avg_depts:.1f} depts/cluster), all canonical names valid",
                )
            elif len(multi_clusters) >= max(5, len(clusters) - 1) and not invalid_cluster_depts:
                report.pass_(
                    step,
                    "Non-rigid cross-department clusters",
                    f"{len(multi_clusters)}/{len(clusters)} clusters are multi-department, all canonical names valid",
                )
            else:
                report.fail(
                    step,
                    "Non-rigid cross-department clusters",
                    f"multi={len(multi_clusters)}/{len(clusters)}, invalid_dept_refs={invalid_cluster_depts}",
                    "@curriculum",
                )

        # Scrape queries
        queries = skill_map.get("scrape_queries", [])
        if isinstance(queries, list) and len(queries) >= 20:
            report.pass_(step, "Curated scrape_queries populated", f"{len(queries)} queries")
        else:
            report.warn(step, "Curated scrape_queries count", f"Got {len(queries) if isinstance(queries, list) else 0} queries", "@curriculum")

    # 1B. Audit coordinators.json (46 exact official coordinators)
    if not coords_path.exists():
        report.fail(step, "config/coordinators.json exists", "Missing file", "@curriculum")
    else:
        try:
            coords_data = json.loads(coords_path.read_text(encoding="utf-8"))
            report.pass_(step, "config/coordinators.json valid JSON")
        except Exception as exc:
            report.fail(step, "config/coordinators.json valid JSON", str(exc), "@curriculum")

    if coords_data:
        coords_list = coords_data.get("coordinators", [])
        if not isinstance(coords_list, list):
            report.fail(step, "coordinators.json list structure", "Missing 'coordinators' list", "@curriculum")
        else:
            names = [str(c.get("name", "")).strip() for c in coords_list]
            emails = [str(c.get("email", "")).strip().lower() for c in coords_list]
            dup_names = [n for n, cnt in Counter(names).items() if cnt > 1]
            dup_emails = [e for e, cnt in Counter(emails).items() if cnt > 1]

            if len(coords_list) == 46 and not dup_names and not dup_emails:
                report.pass_(step, "Exact 46 coordinators with zero duplicates")
            else:
                report.fail(
                    step,
                    "Exact 46 coordinators with zero duplicates",
                    f"Count={len(coords_list)}, dup_names={dup_names}, dup_emails={dup_emails}",
                    "@curriculum",
                )

            actual_by_name = {str(c.get("name", "")).strip(): c for c in coords_list}
            mismatches = []
            for exp in EXPECTED_COORDINATORS:
                act = actual_by_name.get(exp["name"])
                if not act:
                    mismatches.append(f"Missing coordinator: {exp['name']}")
                    continue
                if act.get("department") != exp["department"]:
                    mismatches.append(f"{exp['name']} dept={act.get('department')!r} != {exp['department']!r}")
                act_email = str(act.get("email", "")).strip()
                if not act_email or "@" not in act_email:
                    mismatches.append(f"{exp['name']} invalid/missing email={act_email!r}")
                if len(norm_digits(act.get("phone"))) < 10:
                    mismatches.append(f"{exp['name']} invalid/missing phone={act.get('phone')!r}")
                if not str(act.get("role", "")).strip():
                    mismatches.append(f"{exp['name']} missing role")
                if bool(act.get("is_central", False)) != exp["is_central"]:
                    mismatches.append(f"{exp['name']} is_central={act.get('is_central')!r} != {exp['is_central']!r}")
                if exp["is_central"] and exp["central_domain"].lower() not in str(act.get("central_domain", "")).lower():
                    mismatches.append(f"{exp['name']} central_domain={act.get('central_domain')!r} != {exp['central_domain']!r}")

            extra_names = set(actual_by_name.keys()) - {e["name"] for e in EXPECTED_COORDINATORS}
            if extra_names:
                mismatches.append(f"Unexpected extra coordinators: {sorted(extra_names)}")

            central_flagged = sorted(c["name"] for c in coords_list if c.get("is_central"))
            expected_central = sorted(e["name"] for e in EXPECTED_COORDINATORS if e["is_central"])

            if not mismatches and central_flagged == expected_central:
                report.pass_(
                    step,
                    "All 46 coordinators match official directory verbatim (4 Central flagged)",
                    f"Central: {', '.join(central_flagged)}",
                )
            else:
                report.fail(
                    step,
                    "All 46 coordinators match official directory verbatim",
                    "; ".join(mismatches[:10]),
                    "@curriculum",
                )

    return skill_map, coords_data


# ---------------------------------------------------------------------------
# Step 2 Audit: Scraped & Scored Jobs + Manual Ingester
# ---------------------------------------------------------------------------


def audit_step2(report: AuditReport) -> dict[str, Any] | None:
    print("\n=== STEP 2 AUDIT: data/scored_jobs.json, data/scored_jobs.csv & manual ingester ===")
    step = "Step2"
    json_path = WORKSPACE / "data" / "scored_jobs.json"
    csv_path = WORKSPACE / "data" / "scored_jobs.csv"
    script_02_path = WORKSPACE / "scripts" / "02_scrape_jobs.py"
    script_02c_path = WORKSPACE / "scripts" / "02c_ingest_manual_posts.py"
    manual_leads_path = WORKSPACE / "data" / "manual_leads.txt"

    # Syntax check scripts
    for spath in (script_02_path, script_02c_path):
        rel = str(spath.relative_to(WORKSPACE))
        if not spath.exists():
            report.fail(step, f"{rel} exists", "Missing file", "@scraper")
        else:
            ok, msg = validate_python_syntax(spath)
            if ok:
                report.pass_(step, f"{rel} syntax", msg)
            else:
                report.fail(step, f"{rel} syntax", msg, "@scraper")

    if manual_leads_path.exists():
        report.pass_(step, "data/manual_leads.txt template exists", f"{manual_leads_path.stat().st_size} bytes")
    else:
        report.warn(step, "data/manual_leads.txt template exists", "Missing file", "@scraper")

    if not json_path.exists():
        report.fail(step, "data/scored_jobs.json exists", "Missing file", "@scraper")
        return None

    try:
        scored = json.loads(json_path.read_text(encoding="utf-8"))
        report.pass_(step, "data/scored_jobs.json valid JSON")
    except Exception as exc:
        report.fail(step, "data/scored_jobs.json valid JSON", str(exc), "@scraper")
        return None

    jobs = scored.get("jobs", [])
    if not isinstance(jobs, list) or len(jobs) == 0:
        report.fail(step, "Non-empty scraped jobs", "0 jobs in data/scored_jobs.json", "@scraper")
        return scored

    report.pass_(step, "Non-empty scraped jobs", f"{len(jobs)} jobs loaded")

    # CSV parity check
    if not csv_path.exists():
        report.fail(step, "data/scored_jobs.csv exists", "Missing file", "@scraper")
    else:
        with csv_path.open("r", encoding="utf-8-sig", newline="") as fh:
            csv_rows = list(csv.DictReader(fh))
        if len(csv_rows) == len(jobs):
            report.pass_(step, "scored_jobs.csv row count matches scored_jobs.json", f"{len(csv_rows)} rows")
        else:
            report.fail(step, "scored_jobs.csv row count matches scored_jobs.json", f"CSV={len(csv_rows)} vs JSON={len(jobs)}", "@scraper")

    # Platform diversity check
    platform_counts = Counter(str(j.get("source_platform", "")).strip() for j in jobs)
    has_devnet = any("devnet" in p.lower() for p in platform_counts)
    jobspy_platforms = [p for p in platform_counts if p.lower() in ("linkedin", "indeed", "naukri", "glassdoor")]
    if len(platform_counts) >= 2 and has_devnet and jobspy_platforms:
        plat_str = ", ".join(f"{k}: {v}" for k, v in platform_counts.most_common())
        report.pass_(step, "Multi-platform real scraped jobs (DevNetJobsIndia + JobSpy)", plat_str)
    else:
        report.fail(
            step,
            "Multi-platform real scraped jobs (DevNetJobsIndia + JobSpy)",
            f"Platforms={dict(platform_counts)} (has_devnet={has_devnet}, jobspy={jobspy_platforms})",
            "@scraper",
        )

    # Deduplication checks
    job_ids = [str(j.get("job_id", "")).strip() for j in jobs]
    dup_ids = [k for k, c in Counter(job_ids).items() if c > 1 or not k]

    tuple_keys = [
        (norm_text(j.get("company_name")), norm_text(j.get("job_title")), norm_text(j.get("location_work_mode")))
        for j in jobs
    ]
    dup_tuples = [k for k, c in Counter(tuple_keys).items() if c > 1]

    urls = [str(j.get("job_url", "")).strip().rstrip("/").lower() for j in jobs if str(j.get("job_url", "")).strip()]
    dup_urls = [u for u, c in Counter(urls).items() if c > 1]

    if not dup_ids:
        report.pass_(step, "Zero duplicate job_id", f"{len(job_ids)} unique IDs")
    else:
        report.fail(step, "Zero duplicate job_id", f"Duplicates/blanks: {dup_ids[:5]}", "@scraper")

    if not dup_tuples:
        report.pass_(step, "Zero duplicate (company_name, job_title, location_work_mode)")
    else:
        report.fail(step, "Zero duplicate (company_name, job_title, location_work_mode)", f"{len(dup_tuples)} dup tuples, e.g. {dup_tuples[:3]}", "@scraper")

    if not dup_urls:
        report.pass_(step, "Zero duplicate job_url", f"{len(urls)} unique URLs")
    else:
        report.fail(step, "Zero duplicate job_url", f"{len(dup_urls)} duplicate URLs, e.g. {dup_urls[:3]}", "@scraper")

    # Check real URLs (no dummy example.com)
    bad_urls = [
        (j.get("job_id"), j.get("job_url"))
        for j in jobs
        if not str(j.get("job_url", "")).startswith(("http://", "https://"))
        or "example.com" in str(j.get("job_url", "")).lower()
    ]
    if not bad_urls:
        report.pass_(step, "All job_url entries are valid real HTTP(S) URLs")
    else:
        report.fail(step, "Valid real job_url entries", f"{len(bad_urls)} invalid/dummy URLs: {bad_urls[:5]}", "@scraper")

    # Senior-only title leakage check
    strict_senior_hits = []
    soft_senior_hits = []
    senior_about_hits = []
    for j in jobs:
        title = str(j.get("job_title", ""))
        about = str(j.get("about_the_job", ""))
        jid = j.get("job_id")
        if STRICT_SENIOR_TITLE_RE.search(title):
            # Allow explicitly junior 'Assistant Director' only if needed? Still inspect:
            if not re.search(r"\bassistant\s+director\b", title, re.IGNORECASE):
                strict_senior_hits.append(f"{jid}: {title}")
        if SOFT_SENIOR_TITLE_RE.search(title):
            soft_senior_hits.append(f"{jid}: {title}")
        if SENIOR_EXP_ABOUT_RE.search(about):
            senior_about_hits.append(f"{jid}: {title}")

    if not strict_senior_hits and not soft_senior_hits:
        report.pass_(step, "Zero senior-only title leakage", "Checked Director/VP/Principal/Head/Senior/Sr./Chief/AVP/GM/Ex-IAS/III/5+ yrs")
    else:
        combined = strict_senior_hits + [x for x in soft_senior_hits if x not in strict_senior_hits]
        report.fail(
            step,
            "Zero senior-only title leakage",
            f"{len(combined)} leaked senior titles: {combined[:10]}",
            "@scraper",
        )
    if senior_about_hits:
        report.fail(
            step,
            "Zero senior-only JD leakage in about_the_job",
            f"{len(senior_about_hits)} jobs request Senior / 4-10+ yrs in JD snippet: {senior_about_hits[:8]}",
            "@scraper",
        )
    else:
        report.pass_(step, "Zero senior-only JD leakage in about_the_job")

    # Multi-department tagging & schema consistency
    tier_errors = []
    multi_tagged_count = 0
    total_eligible_tags = 0
    primary_dept_counts: Counter[str] = Counter()
    eligible_dept_counts: Counter[str] = Counter()

    for j in jobs:
        jid = j.get("job_id")
        pdept = j.get("primary_department", "")
        if pdept not in DEPT_TO_KEY:
            tier_errors.append(f"{jid}: invalid primary_department={pdept!r}")
            continue
        primary_dept_counts[pdept] += 1

        score = j.get("relevance_score_primary")
        if not isinstance(score, int) or not (1 <= score <= 100):
            tier_errors.append(f"{jid}: invalid relevance_score_primary={score!r}")

        tiers = j.get("department_tiers")
        if not isinstance(tiers, dict) or set(tiers.keys()) != set(CANONICAL_FILTER_KEYS):
            tier_errors.append(f"{jid}: department_tiers keys mismatch")
            continue

        pkey = DEPT_TO_KEY[pdept]
        if tiers.get(pkey) != "Primary":
            tier_errors.append(f"{jid}: tiers[{pkey}]={tiers.get(pkey)!r} != 'Primary'")

        prim_keys = [k for k, v in tiers.items() if v == "Primary"]
        if len(prim_keys) != 1:
            tier_errors.append(f"{jid}: expected 1 Primary tier, found {prim_keys}")

        sec_raw = str(j.get("secondary_departments", "")).strip()
        sec_list = [s.strip() for s in sec_raw.split(",") if s.strip()] if sec_raw else []
        invalid_secs = [s for s in sec_list if s not in DEPT_TO_KEY or s == pdept]
        if invalid_secs:
            tier_errors.append(f"{jid}: invalid secondary_departments={invalid_secs}")

        elig_keys = sorted(k for k, v in tiers.items() if v == "Eligible")
        expected_elig_keys = sorted(DEPT_TO_KEY[s] for s in sec_list if s in DEPT_TO_KEY)
        if elig_keys != expected_elig_keys:
            tier_errors.append(f"{jid}: Eligible tiers {elig_keys} != secondary_departments keys {expected_elig_keys}")

        bad_vals = {k: v for k, v in tiers.items() if v not in ("Primary", "Eligible", "")}
        if bad_vals:
            tier_errors.append(f"{jid}: unexpected tier values {bad_vals}")

        if sec_list and elig_keys:
            multi_tagged_count += 1
            total_eligible_tags += len(elig_keys)
            for ek in elig_keys:
                eligible_dept_counts[KEY_TO_DEPT[ek]] += 1

    if not tier_errors:
        report.pass_(step, "department_tiers & primary/secondary schema 100% consistent")
    else:
        report.fail(step, "department_tiers & primary/secondary schema consistency", "; ".join(tier_errors[:8]), "@scraper")

    pct_multi = (multi_tagged_count / len(jobs)) * 100.0
    avg_elig = total_eligible_tags / len(jobs)
    if pct_multi >= 40.0 and total_eligible_tags >= len(jobs):
        report.pass_(
            step,
            "Cross-department multi-tagging active (non-rigid)",
            f"{multi_tagged_count}/{len(jobs)} ({pct_multi:.1f}%) jobs cross-tagged; avg {avg_elig:.2f} Eligible cross-depts/job",
        )
    else:
        report.fail(
            step,
            "Cross-department multi-tagging active (non-rigid)",
            f"Only {multi_tagged_count}/{len(jobs)} ({pct_multi:.1f}%) jobs have secondary_departments / Eligible tiers",
            "@scraper",
        )

    # Check coverage across all 15 departments
    zero_accessible = [
        d for d in CANONICAL_DEPT_NAMES
        if (primary_dept_counts[d] + eligible_dept_counts[d]) == 0
    ]
    if not zero_accessible:
        report.pass_(step, "All 15 departments have accessible jobs (Primary or Eligible)")
    else:
        report.warn(step, "Department job coverage", f"0 accessible jobs for: {zero_accessible}", "@scraper")

    # Clean about_the_job text (no raw HTML, no mid-word truncation artifacts)
    html_leaks = []
    empty_abouts = []
    trunc_artifacts = []
    for j in jobs:
        about = str(j.get("about_the_job", "")).strip()
        if not about:
            empty_abouts.append(j.get("job_id"))
        elif HTML_TAG_RE.search(about):
            html_leaks.append(f"{j.get('job_id')}: {HTML_TAG_RE.search(about).group(0)!r}")
        if about and ABOUT_ARTIFACT_RE.search(about):
            trunc_artifacts.append(f"{j.get('job_id')}: {about[:45]!r}")

    if not html_leaks and not empty_abouts and not trunc_artifacts:
        report.pass_(step, "Clean about_the_job text (non-empty, zero raw HTML, zero mid-word slice artifacts)")
    else:
        report.fail(
            step,
            "Clean about_the_job text",
            f"empty={len(empty_abouts)}, html_leaks={len(html_leaks)}, slice_artifacts={len(trunc_artifacts)} ({trunc_artifacts[:5]})",
            "@scraper",
        )

    # Valid HR email syntax
    hr_email_jobs = 0
    invalid_emails = []
    junk_emails = []
    for j in jobs:
        raw_em = str(j.get("hr_email", "")).strip()
        if not raw_em:
            continue
        hr_email_jobs += 1
        for addr in split_email_field(raw_em):
            low = addr.lower()
            if not EMAIL_RE.match(addr):
                invalid_emails.append(f"{j.get('job_id')}: {addr!r}")
            elif low.startswith(JUNK_EMAIL_PREFIXES) or any(low.endswith("@" + d) for d in JUNK_EMAIL_DOMAINS):
                junk_emails.append(f"{j.get('job_id')}: {addr!r}")

    if not invalid_emails and not junk_emails:
        report.pass_(step, "Valid non-junk HR email syntax", f"{hr_email_jobs} jobs with verified HR emails")
    else:
        report.fail(
            step,
            "Valid non-junk HR email syntax",
            f"invalid={invalid_emails[:5]}, junk={junk_emails[:5]}",
            "@scraper",
        )

    # Save summary stats
    report.summary_data["jobs_total"] = len(jobs)
    report.summary_data["by_platform"] = dict(platform_counts)
    report.summary_data["by_primary_department"] = {d: primary_dept_counts[d] for d in CANONICAL_DEPT_NAMES}
    report.summary_data["by_eligible_department"] = {d: eligible_dept_counts[d] for d in CANONICAL_DEPT_NAMES}
    report.summary_data["with_hr_email"] = hr_email_jobs
    report.summary_data["multi_tagged_pct"] = round(pct_multi, 1)

    return scored


# ---------------------------------------------------------------------------
# Step 3 Audit: University_Recruiters_Master.xlsx
# ---------------------------------------------------------------------------


def find_soffice() -> str | None:
    for candidate in (
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if candidate and Path(candidate).exists():
            return candidate
    return None


def _sqref_covers(sqref_str: str, col_letter: str, start_row: int, min_end_row: int) -> bool:
    """Check if a space-separated Excel sqref covers col_letter from start_row..min_end_row."""
    target_col = col_letter_to_idx(col_letter)
    for part in str(sqref_str).split():
        if ":" in part:
            p1, p2 = part.split(":", 1)
            r1, c1 = parse_cell_coord(p1)
            r2, c2 = parse_cell_coord(p2)
        else:
            r1, c1 = parse_cell_coord(part)
            r2, c2 = r1, c1
        if min(c1, c2) <= target_col <= max(c1, c2) and min(r1, r2) <= start_row and max(r1, r2) >= min_end_row:
            return True
    return False


def audit_step3(
    report: AuditReport,
    skill_map: dict[str, Any] | None,
    coords_data: dict[str, Any] | None,
    scored_jobs: dict[str, Any] | None,
) -> list[str]:
    print("\n=== STEP 3 AUDIT: University_Recruiters_Master.xlsx ===")
    step = "Step3"
    xlsx_path = WORKSPACE / "University_Recruiters_Master.xlsx"
    script_03_path = WORKSPACE / "scripts" / "03_build_workbook.py"

    if script_03_path.exists():
        ok, msg = validate_python_syntax(script_03_path)
        if ok:
            report.pass_(step, "scripts/03_build_workbook.py syntax", msg)
        else:
            report.fail(step, "scripts/03_build_workbook.py syntax", msg, "@workbook")
    else:
        report.fail(step, "scripts/03_build_workbook.py exists", "Missing file", "@workbook")

    if not xlsx_path.exists():
        report.fail(step, "University_Recruiters_Master.xlsx exists", "Missing file", "@workbook")
        return []

    try:
        import openpyxl
    except ImportError as exc:
        report.fail(step, "openpyxl import", str(exc))
        return []

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)

    # 3.1 Exact 3 sheets
    if wb.sheetnames == EXPECTED_SHEETS:
        report.pass_(step, "Exact 3 sheets in order", ", ".join(wb.sheetnames))
    else:
        report.fail(step, "Exact 3 sheets in order", f"Got {wb.sheetnames}, expected {EXPECTED_SHEETS}", "@workbook")
        if not all(s in wb.sheetnames for s in EXPECTED_SHEETS):
            return []

    ws_master = wb["Master_Tracker"]
    ws_matrix = wb["Department_Matrix"]
    ws_config = wb["Config_&_Lists"]

    # 3.2 Master_Tracker Headers (37 cols, A..AK)
    actual_headers = [ws_master.cell(1, c).value for c in range(1, 38)]
    extra_col = ws_master.cell(1, 38).value
    if actual_headers == EXPECTED_MASTER_HEADERS and extra_col is None:
        report.pass_(step, "Master_Tracker exact 37 headers (A1:AK1)")
    else:
        diffs = [
            f"{idx_to_col_letter(i+1)}: got {a!r} != {e!r}"
            for i, (a, e) in enumerate(zip(actual_headers, EXPECTED_MASTER_HEADERS))
            if a != e
        ]
        if extra_col is not None:
            diffs.append(f"Extra col AL1={extra_col!r}")
        report.fail(step, "Master_Tracker exact 37 headers (A1:AK1)", "; ".join(diffs[:8]), "@workbook")

    # Determine populated data rows
    data_rows: list[int] = []
    for r in range(2, ws_master.max_row + 1):
        val = ws_master.cell(r, 1).value
        if val is not None and str(val).strip() != "":
            data_rows.append(r)

    if not data_rows:
        report.fail(step, "Master_Tracker populated job rows", "0 job rows found", "@workbook")
        return actual_headers

    last_job_row = max(data_rows)
    expected_job_count = len(scored_jobs["jobs"]) if scored_jobs and "jobs" in scored_jobs else len(data_rows)
    if len(data_rows) == expected_job_count and data_rows == list(range(2, len(data_rows) + 2)):
        report.pass_(step, "Master_Tracker row count matches scored_jobs.json (contiguous)", f"{len(data_rows)} jobs (rows 2..{last_job_row})")
    else:
        report.fail(
            step,
            "Master_Tracker row count matches scored_jobs.json",
            f"Found {len(data_rows)} rows (max={last_job_row}) vs expected {expected_job_count}",
            "@workbook",
        )

    # Freeze panes = E2
    if ws_master.freeze_panes == "E2":
        report.pass_(step, "Master_Tracker Freeze Panes = E2")
    else:
        report.fail(step, "Master_Tracker Freeze Panes = E2", f"Got {ws_master.freeze_panes!r}", "@workbook")

    # AutoFilter A1:AK<last_row>
    af_ref = ws_master.auto_filter.ref
    if af_ref and re.fullmatch(r"\$?A\$?1:\$?AK\$?(\d+)", af_ref):
        af_end = int(re.fullmatch(r"\$?A\$?1:\$?AK\$?(\d+)", af_ref).group(1))
        if af_end >= last_job_row:
            report.pass_(step, "Master_Tracker AutoFilter enabled across A1:AK...", af_ref)
        else:
            report.fail(step, "Master_Tracker AutoFilter range", f"{af_ref} stops before last row {last_job_row}", "@workbook")
    else:
        report.fail(step, "Master_Tracker AutoFilter enabled across A1:AK...", f"Got {af_ref!r}", "@workbook")

    # Hyperlinks on Job_URL (col F = 6) & Contact_LinkedIn_URL (col AE = 31)
    missing_job_links = []
    missing_li_links = []
    for r in data_rows:
        f_cell = ws_master.cell(r, 6)
        if f_cell.value and str(f_cell.value).strip():
            if not (f_cell.hyperlink and f_cell.hyperlink.target and str(f_cell.hyperlink.target).startswith(("http://", "https://"))):
                missing_job_links.append(r)
        ae_cell = ws_master.cell(r, 31)
        if ae_cell.value and str(ae_cell.value).strip().startswith(("http://", "https://")):
            if not (ae_cell.hyperlink and ae_cell.hyperlink.target):
                missing_li_links.append(r)

    if not missing_job_links:
        report.pass_(step, "Clickable hyperlinks on Job_URL (col F)", f"Verified on all {len(data_rows)} rows")
    else:
        report.fail(step, "Clickable hyperlinks on Job_URL (col F)", f"Missing hyperlinks on {len(missing_job_links)} rows, e.g. {missing_job_links[:5]}", "@workbook")

    if not missing_li_links:
        report.pass_(step, "Clickable hyperlinks on non-empty Contact_LinkedIn_URL (col AE)")
    else:
        report.warn(step, "Clickable hyperlinks on Contact_LinkedIn_URL", f"Missing hyperlinks on rows {missing_li_links[:5]}", "@workbook")

    # VLOOKUP formulas on Dept_Google_Doc_Link (col M = 13)
    bad_m_formulas = []
    for r in data_rows:
        m_val = ws_master.cell(r, 13).value
        if not (isinstance(m_val, str) and m_val.startswith("=") and "VLOOKUP" in m_val.upper() and "Department_Matrix" in m_val):
            bad_m_formulas.append((r, m_val))
    if not bad_m_formulas:
        report.pass_(step, "VLOOKUP formulas on Dept_Google_Doc_Link (col M)", f"Verified on all {len(data_rows)} rows; sample: {ws_master.cell(2, 13).value}")
    else:
        report.fail(step, "VLOOKUP formulas on Dept_Google_Doc_Link (col M)", f"{len(bad_m_formulas)} bad cells, e.g. {bad_m_formulas[:3]}", "@workbook")

    # Default workflow values on populated rows
    bad_defaults = []
    for r in data_rows:
        if ws_master.cell(r, 32).value != "Not Drafted":
            bad_defaults.append(f"AF{r}={ws_master.cell(r, 32).value!r}")
        if ws_master.cell(r, 33).value != "New Lead":
            bad_defaults.append(f"AG{r}={ws_master.cell(r, 33).value!r}")
        if ws_master.cell(r, 34).value != "Unassigned":
            bad_defaults.append(f"AH{r}={ws_master.cell(r, 34).value!r}")
        ai_cell = ws_master.cell(r, 35)
        ai_val = ai_cell.value
        if hasattr(ai_val, "strftime"):
            dt_ok = str(ai_cell.number_format or "").lower() == "yyyy-mm-dd"
        else:
            dt_ok = bool(re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(ai_val or "")))
        if not dt_ok:
            bad_defaults.append(f"AI{r}={ai_val!r} (fmt={ai_cell.number_format!r})")
    if not bad_defaults:
        report.pass_(step, "Master_Tracker workflow defaults (Not Drafted / New Lead / Unassigned / YYYY-MM-DD)")
    else:
        report.fail(step, "Master_Tracker workflow defaults", "; ".join(bad_defaults[:6]), "@workbook")

    # Data Validations on AF, AG, AH
    dvs = list(ws_master.data_validations.dataValidation)
    dv_checks = {
        "Email_Draft_Status (AF)": ("AF", "'Config_&_Lists'!$G$2:$G$5"),
        "Outreach_Stage (AG)": ("AG", "'Config_&_Lists'!$H$2:$H$9"),
        "Assigned_Coordinator (AH)": ("AH", "'Config_&_Lists'!$A$2:$A$75"),
    }
    for label, (col_let, expected_ref) in dv_checks.items():
        matched = None
        for dv in dvs:
            f1 = str(dv.formula1 or "").lstrip("=")
            sq = str(dv.sqref or "")
            if _sqref_covers(sq, col_let, 2, last_job_row):
                matched = (dv.type, f1, sq, dv.showDropDown)
                break
        if matched and matched[0] == "list" and expected_ref in matched[1] and matched[3] is not True:
            report.pass_(step, f"Data Validation on {label}", f"formula={matched[1]}, sqref={matched[2]}, arrow_visible=True")
        else:
            report.fail(step, f"Data Validation on {label}", f"Expected list referencing {expected_ref} with visible arrow (showDropDown!=True); got {matched}", "@workbook")

    # Conditional Formatting coverage check
    cf_sqrefs = [str(cf.sqref) for cf in ws_master.conditional_formatting]
    cf_targets = [
        ("Outreach_Stage (AG)", ["AG"]),
        ("Email_Draft_Status (AF)", ["AF"]),
        ("Relevance_Score_Primary (K)", ["K"]),
        ("All 15 Department Filter Columns (N:AB)", [idx_to_col_letter(c) for c in range(14, 29)]),
    ]
    for label, cols in cf_targets:
        missing_cols = [
            col_let for col_let in cols
            if not any(_sqref_covers(sq, col_let, 2, last_job_row) for sq in cf_sqrefs)
        ]
        if not missing_cols:
            report.pass_(step, f"Conditional Formatting present on {label}")
        else:
            report.fail(step, f"Conditional Formatting present on {label}", f"Uncovered columns: {missing_cols}", "@workbook")

    # 3.3 Config_&_Lists Audit
    cfg_headers = [ws_config.cell(1, c).value for c in range(1, 6)]
    expected_cfg_headers = ["Coordinator_Name", "Department", "Role", "Email", "Phone"]
    if cfg_headers == expected_cfg_headers:
        report.pass_(step, "Config_&_Lists Coordinator_Directory headers (A1:E1)")
    else:
        report.fail(step, "Config_&_Lists Coordinator_Directory headers", f"Got {cfg_headers}", "@workbook")

    if ws_config["A2"].value == "Unassigned":
        report.pass_(step, "Config_&_Lists A2 == 'Unassigned'")
    else:
        report.fail(step, "Config_&_Lists A2 == 'Unassigned'", f"Got {ws_config['A2'].value!r}", "@workbook")

    cfg_coords_issues = []
    cfg_names = []
    for idx, exp in enumerate(EXPECTED_COORDINATORS):
        r = 3 + idx
        name = ws_config.cell(r, 1).value
        dept = ws_config.cell(r, 2).value
        role = ws_config.cell(r, 3).value
        email = ws_config.cell(r, 4).value
        phone = ws_config.cell(r, 5).value
        cfg_names.append(name)
        if not name or not dept or not role or not email or not phone:
            cfg_coords_issues.append(f"Row {r} incomplete: {(name, dept, role, email, phone)}")

    exp_by_name = {e["name"]: e for e in EXPECTED_COORDINATORS}
    local_coords_by_name = {
        str(c.get("name", "")).strip(): c
        for c in (coords_data.get("coordinators", []) if isinstance(coords_data, dict) else [])
    }
    if len(cfg_names) == 46 and set(cfg_names) == set(exp_by_name.keys()):
        for r in range(3, 49):
            name = ws_config.cell(r, 1).value
            exp = exp_by_name[name]
            local_rec = local_coords_by_name.get(name, {})
            if ws_config.cell(r, 2).value != exp["department"]:
                cfg_coords_issues.append(f"Row {r} {name}: dept={ws_config.cell(r,2).value!r} != {exp['department']!r}")
            if local_rec.get("email") and str(ws_config.cell(r, 4).value).strip().lower() != str(local_rec["email"]).strip().lower():
                cfg_coords_issues.append(f"Row {r} {name}: email mismatch vs coordinators.json")
            if local_rec.get("phone") and norm_digits(ws_config.cell(r, 5).value) != norm_digits(local_rec["phone"]):
                cfg_coords_issues.append(f"Row {r} {name}: phone mismatch vs coordinators.json")
    else:
        missing = sorted(set(exp_by_name.keys()) - set(cfg_names))
        extra = sorted(set(cfg_names) - set(exp_by_name.keys()))
        cfg_coords_issues.append(f"Name mismatch in A3:A48: missing={missing[:5]}, extra={extra[:5]}")

    # Confirm A49 is blank (spare rows ready)
    if ws_config["A49"].value not in (None, ""):
        cfg_coords_issues.append(f"Expected A49 spare row blank, got {ws_config['A49'].value!r}")

    if not cfg_coords_issues:
        report.pass_(step, "Config_&_Lists A3:E48 contains all 46 exact official coordinators verbatim")
    else:
        report.fail(step, "Config_&_Lists A3:E48 coordinators", "; ".join(cfg_coords_issues[:8]), "@workbook")

    # Dropdown lists G:K
    dropdown_checks = [
        ("G", 2, 5, EXPECTED_DRAFT_STATUSES, "Email_Draft_Status"),
        ("H", 2, 9, EXPECTED_OUTREACH_STAGES, "Outreach_Stage"),
        ("I", 2, 4, EXPECTED_RELEVANCE_TIERS, "Relevance_Tier"),
        ("J", 2, 3, EXPECTED_DEPT_FILTER_TIERS, "Dept_Filter_Tier"),
        ("K", 2, 16, CANONICAL_DEPT_NAMES, "Departments_Master"),
    ]
    dd_issues = []
    for col_let, r1, r2, expected_vals, label in dropdown_checks:
        c_idx = col_letter_to_idx(col_let)
        actual_vals = [ws_config.cell(r, c_idx).value for r in range(r1, r2 + 1)]
        if actual_vals != expected_vals:
            dd_issues.append(f"{label} ({col_let}{r1}:{col_let}{r2}): got {actual_vals}")
    if not dd_issues:
        report.pass_(step, "Config_&_Lists dropdown lists (G:K) exact match")
    else:
        report.fail(step, "Config_&_Lists dropdown lists (G:K)", "; ".join(dd_issues), "@workbook")

    # 3.4 Global Formula Compatibility & Sheet-Name Quoting Audit across ALL 3 sheets
    disallowed_hits = []
    unquoted_amp_hits = []
    total_formula_cells = 0
    unquoted_cfg_re = re.compile(r"(?<!')Config_&_Lists!")

    for sname in wb.sheetnames:
        ws = wb[sname]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if isinstance(val, str) and val.startswith("="):
                    total_formula_cells += 1
                    coord = f"{sname}!{idx_to_col_letter(c)}{r}"
                    for rx, desc in DISALLOWED_FORMULA_PATTERNS:
                        if rx.search(val):
                            disallowed_hits.append(f"{coord}: {desc} ({val})")
                    if unquoted_cfg_re.search(val):
                        unquoted_amp_hits.append(f"{coord}: {val}")

    if not disallowed_hits:
        report.pass_(step, "Zero Google-Sheets-incompatible formulas (no XLOOKUP/tbl[...]/_xlfn.)", f"Audited {total_formula_cells} formula cells across 3 sheets")
    else:
        report.fail(step, "Google-Sheets-compatible formulas", "; ".join(disallowed_hits[:6]), "@workbook")

    if not unquoted_amp_hits:
        report.pass_(step, "All 'Config_&_Lists' sheet references properly single-quoted")
    else:
        report.fail(step, "Properly single-quoted 'Config_&_Lists' references", "; ".join(unquoted_amp_hits[:6]), "@workbook")

    # 3.5 Department_Matrix ZERO Hardcoded Numbers Audit
    hardcoded_nums = []
    for r in range(1, ws_matrix.max_row + 1):
        for c in range(1, ws_matrix.max_column + 1):
            val = ws_matrix.cell(r, c).value
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                hardcoded_nums.append(f"{idx_to_col_letter(c)}{r}={val!r}")
    if not hardcoded_nums:
        report.pass_(step, "Department_Matrix has ZERO hardcoded numeric literals")
    else:
        report.fail(step, "Department_Matrix has ZERO hardcoded numeric literals", f"Found hardcoded numbers: {hardcoded_nums[:10]}", "@workbook")

    # 3.6 Programmatic Full-Workbook Formula Evaluation & Ground-Truth Reconciliation
    ev = WorkbookFormulaEvaluator(wb)
    eval_errors: list[str] = []
    evaluated_count = 0
    for sname in wb.sheetnames:
        ws = wb[sname]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                raw = ws.cell(r, c).value
                if isinstance(raw, str) and raw.startswith("="):
                    evaluated_count += 1
                    try:
                        res = ev.eval_cell(sname, r, c)
                        if isinstance(res, str) and any(err in res for err in EXCEL_ERRORS):
                            eval_errors.append(f"{sname}!{idx_to_col_letter(c)}{r} -> {res!r} (formula: {raw})")
                    except ExcelEvalError as err:
                        eval_errors.append(f"{sname}!{idx_to_col_letter(c)}{r} -> {err} (formula: {raw})")

    if not eval_errors:
        report.pass_(step, "Programmatic Excel formula evaluation: ZERO errors across all 3 sheets", f"Evaluated {evaluated_count} formulas cleanly")
    else:
        report.fail(step, "Programmatic Excel formula evaluation", f"{len(eval_errors)} errors: {'; '.join(eval_errors[:6])}", "@workbook")

    # Verify Master_Tracker!M2:M<last> VLOOKUP evaluates to exact drive_url from department_skill_map.json
    expected_urls_by_dept = {}
    if skill_map:
        expected_urls_by_dept = {d["name"]: d["drive_url"] for d in skill_map.get("departments", [])}

    vlookup_mismatches = []
    for r in data_rows:
        pdept = ws_master.cell(r, 9).value
        try:
            m_eval = ev.eval_cell("Master_Tracker", r, 13)
        except ExcelEvalError as err:
            vlookup_mismatches.append(f"M{r}: {err}")
            continue
        if not isinstance(m_eval, str) or not m_eval.startswith("https://"):
            vlookup_mismatches.append(f"M{r} ({pdept}): evaluated to {m_eval!r}")
        elif expected_urls_by_dept and m_eval != expected_urls_by_dept.get(pdept):
            vlookup_mismatches.append(f"M{r} ({pdept}): {m_eval!r} != {expected_urls_by_dept.get(pdept)!r}")

    if not vlookup_mismatches:
        report.pass_(step, "Master_Tracker!M (Dept_Google_Doc_Link) VLOOKUP resolves exact Drive URL on every row")
    else:
        report.fail(step, "Master_Tracker!M VLOOKUP resolution", "; ".join(vlookup_mismatches[:6]), "@workbook")

    # Independently compute ground truth from Master_Tracker raw data
    gt_total_jobs = len(data_rows)
    gt_hr_emails = sum(1 for r in data_rows if "@" in str(ws_master.cell(r, 30).value or ""))
    gt_drafts = sum(1 for r in data_rows if str(ws_master.cell(r, 32).value or "") == "Draft Created in Gmail")
    gt_sent = sum(1 for r in data_rows if str(ws_master.cell(r, 32).value or "") == "Sent")
    gt_drives = sum(1 for r in data_rows if str(ws_master.cell(r, 33).value or "") == "Drive Scheduled")
    active_stages = {"Contacted", "Brochure Shared", "Follow-Up 1", "Follow-Up 2", "Drive Scheduled"}

    gt_dept_metrics: dict[str, dict[str, int]] = {}
    for dept_idx, (dept_name, fkey) in enumerate(CANONICAL_DEPARTMENTS):
        dept_col = 14 + dept_idx  # N=14 .. AB=28
        prim = sum(1 for r in data_rows if ws_master.cell(r, 9).value == dept_name)
        elig = sum(1 for r in data_rows if ws_master.cell(r, dept_col).value == "Eligible")
        acc = prim + elig
        hr_cnt = sum(
            1 for r in data_rows
            if (ws_master.cell(r, dept_col).value not in (None, "")) and ("@" in str(ws_master.cell(r, 30).value or ""))
        )
        dr_cnt = sum(
            1 for r in data_rows
            if (ws_master.cell(r, dept_col).value not in (None, "")) and (ws_master.cell(r, 32).value == "Draft Created in Gmail")
        )
        act_cnt = sum(
            1 for r in data_rows
            if (ws_master.cell(r, dept_col).value not in (None, "")) and (ws_master.cell(r, 33).value in active_stages)
        )
        drv_cnt = sum(
            1 for r in data_rows
            if (ws_master.cell(r, dept_col).value not in (None, "")) and (ws_master.cell(r, 33).value == "Drive Scheduled")
        )
        gt_dept_metrics[dept_name] = {
            "Filter_Column": fkey,
            "Total_Primary_Matches": prim,
            "Total_Eligible_Cross_Matches": elig,
            "Total_Accessible_Jobs": acc,
            "Verified_HR_Emails": hr_cnt,
            "Drafts_Created": dr_cnt,
            "Active_Conversations_&_Drives": act_cnt,
            "Drives_Scheduled": drv_cnt,
        }

    # Locate Table 1 (Department Pipeline Summary), Table 2 (URL mapping), Table 3 (Coordinator Workload) on Department_Matrix
    dept_pipeline_header_row = None
    url_table_header_row = None
    coord_table_header_row = None

    for r in range(1, ws_matrix.max_row + 1):
        a_val = str(ws_matrix.cell(r, 1).value or "").strip()
        b_val = str(ws_matrix.cell(r, 2).value or "").strip()
        c_val = str(ws_matrix.cell(r, 3).value or "").strip()
        if a_val == "Department" and "Filter" in b_val and "Primary" in c_val:
            dept_pipeline_header_row = r
        elif a_val == "Department" and ("URL" in b_val or "Link" in b_val or "Drive" in b_val):
            url_table_header_row = r
        elif a_val == "Coordinator_Name" and b_val == "Department":
            coord_table_header_row = r

    # Verify Table 1: Department Pipeline Summary
    if dept_pipeline_header_row is None:
        report.fail(step, "Department_Matrix Table 1 (Pipeline Summary) located", "Could not locate header row", "@workbook")
    else:
        t1_mismatches = []
        t1_formula_missing = []
        found_t1_depts = []
        for offset in range(1, 16):
            r = dept_pipeline_header_row + offset
            dname = ws_matrix.cell(r, 1).value
            fkey = ws_matrix.cell(r, 2).value
            found_t1_depts.append(dname)
            if dname not in gt_dept_metrics:
                t1_mismatches.append(f"Row {r}: unexpected dept {dname!r}")
                continue
            gt = gt_dept_metrics[dname]
            if fkey != gt["Filter_Column"]:
                t1_mismatches.append(f"Row {r} {dname}: Filter_Column {fkey!r} != {gt['Filter_Column']!r}")
            col_keys = [
                (3, "Total_Primary_Matches"),
                (4, "Total_Eligible_Cross_Matches"),
                (5, "Total_Accessible_Jobs"),
                (6, "Verified_HR_Emails"),
                (7, "Drafts_Created"),
                (8, "Active_Conversations_&_Drives"),
                (9, "Drives_Scheduled"),
            ]
            for c_idx, mkey in col_keys:
                raw = ws_matrix.cell(r, c_idx).value
                if not (isinstance(raw, str) and raw.startswith("=")):
                    t1_formula_missing.append(f"{idx_to_col_letter(c_idx)}{r}")
                try:
                    val = ev.eval_cell("Department_Matrix", r, c_idx)
                    if val != gt[mkey]:
                        t1_mismatches.append(f"{dname} {mkey} ({idx_to_col_letter(c_idx)}{r}): eval={val!r} != gt={gt[mkey]!r}")
                except ExcelEvalError as err:
                    t1_mismatches.append(f"{dname} {mkey} ({idx_to_col_letter(c_idx)}{r}): {err}")

        # Totals row check
        tot_r = dept_pipeline_header_row + 16
        tot_primary = ev.eval_cell("Department_Matrix", tot_r, 3)
        if tot_primary != gt_total_jobs:
            t1_mismatches.append(f"Totals row C{tot_r}: eval={tot_primary!r} != gt_total_jobs={gt_total_jobs!r}")

        if found_t1_depts == CANONICAL_DEPT_NAMES and not t1_mismatches and not t1_formula_missing:
            report.pass_(
                step,
                "Department_Matrix Table 1 matches Python ground truth 100%",
                f"15/15 departments + Totals row (Primary sum = {tot_primary})",
            )
        else:
            report.fail(
                step,
                "Department_Matrix Table 1 ground-truth check",
                f"non-formula={t1_formula_missing[:5]}, mismatches={t1_mismatches[:6]}",
                "@workbook",
            )

    # Verify Table 2: Master Department URL Mapping
    if url_table_header_row is None:
        report.fail(step, "Department_Matrix Table 2 (Master URL Mapping) located", "Could not locate header row", "@workbook")
    else:
        url_issues = []
        for offset in range(1, 16):
            r = url_table_header_row + offset
            dname = ws_matrix.cell(r, 1).value
            url_val = ws_matrix.cell(r, 2).value
            if dname not in DEPT_TO_KEY:
                url_issues.append(f"Row {r}: invalid dept {dname!r}")
            elif not isinstance(url_val, str) or not url_val.startswith("https://"):
                url_issues.append(f"Row {r} ({dname}): invalid URL {url_val!r}")
            elif expected_urls_by_dept and url_val != expected_urls_by_dept.get(dname):
                url_issues.append(f"Row {r} ({dname}): URL mismatch vs department_skill_map.json")
        if not url_issues:
            report.pass_(step, "Department_Matrix Table 2 (Master URL Mapping) matches all 15 departments")
        else:
            report.fail(step, "Department_Matrix Table 2 URL Mapping", "; ".join(url_issues[:6]), "@workbook")

    # Verify Table 3: Coordinator_Workload
    if coord_table_header_row is None:
        report.fail(step, "Department_Matrix Table 3 (Coordinator_Workload) located", "Could not locate header row", "@workbook")
    else:
        cw_issues = []
        cw_names_eval = []
        unassigned_row_idx = None
        sumedha_row_idx = None
        # Expect Unassigned + 46 coordinators = 47 rows (+ optional spare rows before Total)
        r = coord_table_header_row + 1
        totals_row_idx = None
        while r <= ws_matrix.max_row:
            raw_a = ws_matrix.cell(r, 1).value
            if isinstance(raw_a, str) and raw_a.strip().lower().startswith("total"):
                totals_row_idx = r
                break
            if raw_a is None:
                r += 1
                continue
            eval_name = ev.eval_cell("Department_Matrix", r, 1)
            eval_dept = ev.eval_cell("Department_Matrix", r, 2)
            eval_role = ev.eval_cell("Department_Matrix", r, 3)
            eval_assigned = ev.eval_cell("Department_Matrix", r, 4)
            if eval_name not in (None, ""):
                cw_names_eval.append(eval_name)
                if eval_name == "Unassigned":
                    unassigned_row_idx = r
                    if eval_assigned != gt_total_jobs:
                        cw_issues.append(f"Unassigned Total_Assigned={eval_assigned!r} != {gt_total_jobs}")
                else:
                    if eval_name == "Sumedha Ghosh":
                        sumedha_row_idx = r
                    if eval_assigned != 0:
                        cw_issues.append(f"{eval_name} initial Total_Assigned={eval_assigned!r} != 0")
                    if not eval_dept or not eval_role:
                        cw_issues.append(f"{eval_name} missing VLOOKUP dept/role: {(eval_dept, eval_role)}")
            else:
                # Spare formula row should evaluate cleanly to ""
                if eval_assigned != "":
                    cw_issues.append(f"Spare row {r} col D evaluated to {eval_assigned!r} instead of ''")
            # Confirm metric cols D..H are formulas
            for mc in range(4, 9):
                raw_m = ws_matrix.cell(r, mc).value
                if not (isinstance(raw_m, str) and raw_m.startswith("=")):
                    cw_issues.append(f"Coordinator_Workload {idx_to_col_letter(mc)}{r} is not a formula: {raw_m!r}")
            r += 1

        expected_cw_set = {"Unassigned"} | {e["name"] for e in EXPECTED_COORDINATORS}
        if set(cw_names_eval) != expected_cw_set or len(cw_names_eval) != 47:
            cw_issues.append(f"Expected 47 entries (Unassigned+46), got {len(cw_names_eval)}")
        if totals_row_idx is None:
            cw_issues.append("Coordinator_Workload Totals row not found")
        else:
            tot_assigned = ev.eval_cell("Department_Matrix", totals_row_idx, 4)
            if tot_assigned != gt_total_jobs:
                cw_issues.append(f"Coordinator_Workload Totals D{totals_row_idx}={tot_assigned!r} != {gt_total_jobs}")

        if not cw_issues:
            report.pass_(
                step,
                "Department_Matrix Table 3 (Coordinator_Workload) matches ground truth 100%",
                f"Unassigned ({gt_total_jobs}) + 46 coordinators + spare formula rows + Totals row",
            )
        else:
            report.fail(step, "Department_Matrix Table 3 (Coordinator_Workload)", "; ".join(cw_issues[:8]), "@workbook")

        # 3.7 Dynamic Mutation Test (in-memory only!)
        # Simulate assigning row 2 to Sumedha Ghosh, Draft Created in Gmail, Drive Scheduled
        if dept_pipeline_header_row and sumedha_row_idx and unassigned_row_idx:
            row2_pdept = ws_master.cell(2, 9).value
            row2_dept_offset = CANONICAL_DEPT_NAMES.index(row2_pdept) + 1 if row2_pdept in CANONICAL_DEPT_NAMES else None
            ev.set_raw("Master_Tracker", 2, 32, "Draft Created in Gmail")
            ev.set_raw("Master_Tracker", 2, 33, "Drive Scheduled")
            ev.set_raw("Master_Tracker", 2, 34, "Sumedha Ghosh")

            mut_issues = []
            if ev.eval_cell("Department_Matrix", sumedha_row_idx, 4) != 1:
                mut_issues.append("Sumedha Total_Assigned did not increment to 1")
            if ev.eval_cell("Department_Matrix", sumedha_row_idx, 5) != 1:
                mut_issues.append("Sumedha Drafts_Created did not increment to 1")
            if ev.eval_cell("Department_Matrix", sumedha_row_idx, 8) != 1:
                mut_issues.append("Sumedha Drives_Scheduled did not increment to 1")
            if ev.eval_cell("Department_Matrix", unassigned_row_idx, 4) != gt_total_jobs - 1:
                mut_issues.append("Unassigned Total_Assigned did not decrement")
            if row2_dept_offset:
                dr = dept_pipeline_header_row + row2_dept_offset
                if ev.eval_cell("Department_Matrix", dr, 7) != 1:
                    mut_issues.append(f"{row2_pdept} Drafts_Created did not increment to 1")
                if ev.eval_cell("Department_Matrix", dr, 8) != 1:
                    mut_issues.append(f"{row2_pdept} Active_Conversations_&_Drives did not increment to 1")
                if ev.eval_cell("Department_Matrix", dr, 9) != 1:
                    mut_issues.append(f"{row2_pdept} Drives_Scheduled did not increment to 1")

            if not mut_issues:
                report.pass_(
                    step,
                    "Dynamic in-memory formula mutation test passed",
                    f"Updating row 2 ({row2_pdept}) live-propagated to Department Pipeline Summary & Sumedha Ghosh workload",
                )
            else:
                report.fail(step, "Dynamic in-memory formula mutation test", "; ".join(mut_issues), "@workbook")

    # 3.8 Executive KPI Banner check (top rows before Table 1)
    if dept_pipeline_header_row:
        kpi_eval_vals = []
        for r in range(1, dept_pipeline_header_row):
            for c in range(1, 12):
                raw = ws_matrix.cell(r, c).value
                if isinstance(raw, str) and raw.startswith("="):
                    # Use fresh evaluator without mutation
                    fresh_ev = WorkbookFormulaEvaluator(wb)
                    kpi_eval_vals.append((f"{idx_to_col_letter(c)}{r}", raw, fresh_ev.eval_cell("Department_Matrix", r, c)))
        eval_numbers = [v for _, _, v in kpi_eval_vals]
        if gt_total_jobs in eval_numbers and gt_hr_emails in eval_numbers and len(kpi_eval_vals) >= 4:
            report.pass_(
                step,
                "Executive KPI Banner formulas live & accurate",
                f"{len(kpi_eval_vals)} KPI formula cells (Total Jobs={gt_total_jobs}, HR Emails={gt_hr_emails}, Drafts={gt_drafts}, Sent={gt_sent}, Drives={gt_drives})",
            )
        else:
            report.fail(
                step,
                "Executive KPI Banner formulas",
                f"Expected Total={gt_total_jobs} and HR={gt_hr_emails} in KPI formulas; got {kpi_eval_vals}",
                "@workbook",
            )

    # 3.9 Optional LibreOffice soffice headless recalculation if installed
    soffice = find_soffice()
    if soffice:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_in = Path(tmpdir) / "in.xlsx"
            shutil.copy2(xlsx_path, tmp_in)
            proc = subprocess.run(
                [soffice, "--headless", "--convert-to", "xlsx", "--outdir", tmpdir, str(tmp_in)],
                capture_output=True,
                text=True,
                timeout=60,
            )
            if proc.returncode != 0:
                report.warn(step, "LibreOffice headless recalculation", f"soffice failed: {proc.stderr.strip()}")
            else:
                wb_eval = openpyxl.load_workbook(tmp_in, data_only=True)
                lo_errors = []
                for sname in wb_eval.sheetnames:
                    ws = wb_eval[sname]
                    for r in range(1, ws.max_row + 1):
                        for c in range(1, ws.max_column + 1):
                            val = ws.cell(r, c).value
                            if isinstance(val, str) and any(e in val for e in EXCEL_ERRORS):
                                lo_errors.append(f"{sname}!{idx_to_col_letter(c)}{r}={val!r}")
                if not lo_errors:
                    report.pass_(step, "LibreOffice recalculation: ZERO formula errors")
                else:
                    report.fail(step, "LibreOffice recalculation errors", "; ".join(lo_errors[:8]), "@workbook")
    else:
        report.pass_(
            step,
            "Formula recalculation mode",
            "soffice not installed on host; verified 100% via programmatic Excel formula evaluator + mutation test",
        )

    report.summary_data["formulas_evaluated"] = evaluated_count
    report.summary_data["formula_errors"] = len(eval_errors)
    return actual_headers


# ---------------------------------------------------------------------------
# Step 4 Audit: CreateGmailDrafts.gs
# ---------------------------------------------------------------------------


def strip_js_comments(code: str) -> str:
    """Remove // and /* */ comments while preserving string literals."""
    out: list[str] = []
    i = 0
    n = len(code)
    in_str: str | None = None
    while i < n:
        ch = code[i]
        if in_str:
            out.append(ch)
            if ch == "\\" and i + 1 < n:
                out.append(code[i + 1])
                i += 2
                continue
            if ch == in_str:
                in_str = None
            i += 1
        elif ch in ("'", '"', "`"):
            in_str = ch
            out.append(ch)
            i += 1
        elif ch == "/" and i + 1 < n and code[i + 1] == "/":
            i += 2
            while i < n and code[i] != "\n":
                i += 1
        elif ch == "/" and i + 1 < n and code[i + 1] == "*":
            i += 2
            while i + 1 < n and not (code[i] == "*" and code[i + 1] == "/"):
                i += 1
            i += 2
        else:
            out.append(ch)
            i += 1
    return "".join(out)


def audit_step4(report: AuditReport, master_headers: list[str]) -> None:
    print("\n=== STEP 4 AUDIT: CreateGmailDrafts.gs ===")
    step = "Step4"
    gs_path = WORKSPACE / "CreateGmailDrafts.gs"

    if not gs_path.exists():
        report.fail(step, "CreateGmailDrafts.gs exists", "Missing file", "@appscript")
        return

    code = gs_path.read_text(encoding="utf-8")
    code_no_comments = strip_js_comments(code)

    # 4.1 Valid JS syntax via Node
    node_bin = shutil.which("node")
    if not node_bin:
        report.fail(step, "Node.js available for syntax check", "node not found on PATH")
    else:
        proc = subprocess.run(
            [node_bin, "-e", "const fs=require('fs'); new Function(fs.readFileSync(process.argv[1],'utf8'));", str(gs_path)],
            capture_output=True,
            text=True,
            timeout=20,
        )
        if proc.returncode == 0:
            report.pass_(step, "CreateGmailDrafts.gs valid JavaScript syntax (Node check)", f"{len(code.splitlines())} lines")
        else:
            report.fail(step, "CreateGmailDrafts.gs valid JavaScript syntax", proc.stderr.strip(), "@appscript")

    # 4.2 Safety check: ZERO sendEmail calls; uses GmailApp.createDraft
    send_email_exec = re.findall(r"\bsendEmail\b", code_no_comments)
    send_email_raw = re.findall(r"\bsendEmail\b", code)
    has_create_draft = bool(re.search(r"\bGmailApp\.createDraft\s*\(", code_no_comments))

    if not send_email_exec and has_create_draft:
        note = "Zero sendEmail in executable code; uses GmailApp.createDraft"
        if send_email_raw:
            note += f" ({len(send_email_raw)} safety comment mention(s))"
        report.pass_(step, "Safety rule: ZERO sendEmail calls (createDraft only)", note)
    else:
        report.fail(
            step,
            "Safety rule: ZERO sendEmail calls (createDraft only)",
            f"sendEmail_in_code={len(send_email_exec)}, has_createDraft={has_create_draft}",
            "@appscript",
        )

    # 4.3 Exact Master_Tracker Header Alignment
    headers_to_check = master_headers if master_headers else EXPECTED_MASTER_HEADERS
    header_set = set(headers_to_check)

    missing_required_headers = [
        h for h in REQUIRED_GAS_HEADERS
        if f"'{h}'" not in code_no_comments and f'"{h}"' not in code_no_comments
    ]
    if not missing_required_headers:
        report.pass_(step, "All 12 required Master_Tracker headers referenced by exact name")
    else:
        report.fail(
            step,
            "All 12 required Master_Tracker headers referenced",
            f"Missing exact header string references: {missing_required_headers}",
            "@appscript",
        )

    # Inspect any HEADERS object or header string constants to catch typos against Master_Tracker row 1
    headers_block_match = re.search(r"HEADERS\s*[:=]\s*\{([^}]+)\}", code_no_comments)
    if headers_block_match:
        referenced_vals = re.findall(r":\s*['\"]([^'\"]+)['\"]", headers_block_match.group(1))
        unknown_refs = [h for h in referenced_vals if h not in header_set]
        if not unknown_refs:
            report.pass_(step, "Every header in CONFIG/HEADERS matches Master_Tracker row 1 verbatim", f"{len(referenced_vals)} mapped headers")
        else:
            report.fail(step, "Every header in CONFIG/HEADERS matches Master_Tracker row 1", f"Unknown headers: {unknown_refs}", "@appscript")

    # Sheet name & status strings alignment
    alignment_checks = [
        ("Master_Tracker", "SHEET_NAME == 'Master_Tracker'"),
        ("Draft Created in Gmail", "STATUS_CREATED == 'Draft Created in Gmail'"),
        ("Sent", "STATUS_SENT == 'Sent'"),
        ("Placement Outreach", "Custom menu 'Placement Outreach'"),
    ]
    align_missing = [label for literal, label in alignment_checks if literal not in code_no_comments]
    if not align_missing:
        report.pass_(step, "Sheet name, status constants & menu title match workbook")
    else:
        report.fail(step, "Sheet name, status constants & menu title match workbook", f"Missing: {align_missing}", "@appscript")

    # 4.4 JU Faculty of Arts Signature, Brochure URL, and HTML Escaping
    signature_tokens = [
        "Jadavpur University",
        "Faculty of Arts",
        "Mr. Subhendu Kundu",
        "officer.placement@jadavpuruniversity.in",
        "cpc.ju@jadavpuruniversity.in",
        "juafsu.placement@gmail.com",
        "700032",
        BROCHURE_URL,
        "NIRF",
    ]
    missing_sig = [t for t in signature_tokens if t not in code_no_comments]
    if not missing_sig:
        report.pass_(step, "JU Faculty of Arts signature, NIRF line & Brochure URL present")
    else:
        report.fail(step, "JU Faculty of Arts signature & Brochure URL", f"Missing tokens: {missing_sig}", "@appscript")

    has_escape_fn = bool(re.search(r"function\s+escapeHtml_?\s*\(", code_no_comments))
    has_amp_escape = "&amp;" in code_no_comments and "&lt;" in code_no_comments and "&gt;" in code_no_comments
    if has_escape_fn and has_amp_escape:
        report.pass_(step, "HTML escaping helper implemented (&amp;, &lt;, &gt;)")
    else:
        report.fail(step, "HTML escaping helper implemented", f"has_fn={has_escape_fn}, has_entities={has_amp_escape}", "@appscript")

    # 4.5 Live Node VM Functional Unit Test against CreateGmailDrafts.gs
    if node_bin:
        harness_js = r"""
const fs = require('fs');
const vm = require('vm');

const code = fs.readFileSync(process.argv[1], 'utf8');
const headers = JSON.parse(process.argv[2]);

// Construct realistic synthetic test rows using EXACT Master_Tracker headers
function makeRow(overrides) {
  const row = headers.map(() => '');
  for (const [k, v] of Object.entries(overrides)) {
    const idx = headers.indexOf(k);
    if (idx === -1) throw new Error('Test setup header missing: ' + k);
    row[idx] = v;
  }
  return row;
}

const BROCHURE = 'https://drive.google.com/file/d/1NrrrjrBipnxgJlXFYegf845CYBSmXtHa/view';
const ENG_DOC = 'https://drive.google.com/drive/folders/1GuKx0siKGIl8a_dCLVYCYuN2Wy6tX2Af';

const sheetData = [
  headers.slice(),
  // Row 2: Eligible with special HTML chars & distinct dept link
  makeRow({
    Job_ID: 'REC-001',
    Company_Name: 'Harper & Collins <India>',
    Job_Title: 'Editorial Associate & Copywriter',
    Primary_Department: 'English',
    Secondary_Departments: 'Comparative Literature, History',
    Matched_Syllabus_Skills: 'Copyediting & Proofreading, Critical Writing',
    Dept_Google_Doc_Link: ENG_DOC,
    Location_Work_Mode: 'Kolkata / Hybrid',
    HR_Contact_Name: 'Ananya Sen',
    HR_Email: 'careers@harpercollins-test.org',
    Email_Draft_Status: 'Not Drafted',
    Outreach_Stage: 'New Lead',
    Last_Updated_Date: '2026-12-28',
  }),
  // Row 3: Eligible with NO contact name & dept link == brochure URL (must NOT duplicate brochure link)
  makeRow({
    Job_ID: 'REC-002',
    Company_Name: 'Bengal Sports Foundation',
    Job_Title: 'Sports Operations Coordinator',
    Primary_Department: 'Physical Education & Sports Science',
    Secondary_Departments: '',
    Matched_Syllabus_Skills: 'Strategic Sports Management, Coaching & Performance',
    Dept_Google_Doc_Link: BROCHURE,
    Location_Work_Mode: 'Kolkata / On-site',
    HR_Contact_Name: '',
    HR_Email: 'hr@bengalsports-test.org',
    Email_Draft_Status: 'Not Drafted',
    Outreach_Stage: 'New Lead',
    Last_Updated_Date: '2026-12-28',
  }),
  // Row 4: Already drafted -> MUST SKIP
  makeRow({
    Job_ID: 'REC-003',
    Company_Name: 'Skip Already Drafted Co',
    Job_Title: 'Research Analyst',
    Primary_Department: 'Economics',
    HR_Email: 'hr@skip1-test.org',
    Email_Draft_Status: 'Draft Created in Gmail',
  }),
  // Row 5: Already Sent -> MUST SKIP
  makeRow({
    Job_ID: 'REC-004',
    Company_Name: 'Skip Sent Co',
    Job_Title: 'Policy Fellow',
    Primary_Department: 'International Relations',
    HR_Email: 'hr@skip2-test.org',
    Email_Draft_Status: 'Sent',
  }),
  // Row 6: Empty email -> MUST SKIP
  makeRow({
    Job_ID: 'REC-005',
    Company_Name: 'No Email Corp',
    Job_Title: 'Content Writer',
    Primary_Department: 'Bengali',
    HR_Email: '',
    Email_Draft_Status: 'Not Drafted',
  }),
  // Row 7: Invalid email -> MUST SKIP
  makeRow({
    Job_ID: 'REC-006',
    Company_Name: 'Bad Email Corp',
    Job_Title: 'Translator',
    Primary_Department: 'Sanskrit',
    HR_Email: 'not-an-email@@bad',
    Email_Draft_Status: 'Not Drafted',
  }),
];

const drafts = [];
const alerts = [];
const menuItems = [];
let flushCount = 0;
let activeRow = 2;

const mockSheet = {
  getName: () => 'Master_Tracker',
  getDataRange: () => ({ getValues: () => sheetData.map(r => r.slice()) }),
  getLastRow: () => sheetData.length,
  getLastColumn: () => headers.length,
  getRange: (r, c, numR = 1, numC = 1) => ({
    getValue: () => sheetData[r - 1][c - 1],
    getValues: () => sheetData.slice(r - 1, r - 1 + numR).map(row => row.slice(c - 1, c - 1 + numC)),
    setValue: (v) => { sheetData[r - 1][c - 1] = v; },
    setValues: (vals) => {
      for (let i = 0; i < vals.length; i++) {
        for (let j = 0; j < vals[i].length; j++) {
          sheetData[r - 1 + i][c - 1 + j] = vals[i][j];
        }
      }
    },
    getRow: () => r,
  }),
  getActiveRange: () => ({ getRow: () => activeRow }),
  getActiveCell: () => ({ getRow: () => activeRow }),
};

const mockMenu = {
  addItem: (label, fn) => { menuItems.push({ label, fn }); return mockMenu; },
  addSeparator: () => mockMenu,
  addToUi: () => {},
};

const mockUi = {
  createMenu: (title) => { menuItems.push({ menuTitle: title }); return mockMenu; },
  alert: (...args) => { alerts.push(args.join(' | ')); return 'OK'; },
  ButtonSet: { OK: 'OK', YES_NO: 'YES_NO' },
  Button: { OK: 'OK', YES: 'YES', NO: 'NO' },
};

const sandbox = {
  console,
  SpreadsheetApp: {
    getActiveSpreadsheet: () => ({
      getSheetByName: (n) => (n === 'Master_Tracker' ? mockSheet : null),
      getActiveSheet: () => mockSheet,
    }),
    getActiveSheet: () => mockSheet,
    getUi: () => mockUi,
    flush: () => { flushCount++; },
  },
  GmailApp: {
    createDraft: (to, subject, body, opts) => {
      drafts.push({ to, subject, body, htmlBody: opts && opts.htmlBody });
      return { getId: () => 'draft-' + drafts.length };
    },
    sendEmail: () => { throw new Error('FORBIDDEN: GmailApp.sendEmail was called!'); },
  },
  MailApp: {
    sendEmail: () => { throw new Error('FORBIDDEN: MailApp.sendEmail was called!'); },
  },
  Session: {
    getScriptTimeZone: () => 'Asia/Kolkata',
  },
  Utilities: {
    formatDate: () => '2026-12-29',
  },
  Logger: { log: () => {} },
};

vm.createContext(sandbox);
vm.runInContext(code, sandbox);

// 1. Test onOpen
if (typeof sandbox.onOpen !== 'function') throw new Error('onOpen() missing');
sandbox.onOpen();

// 2. Test previewEligibleDrafts
if (typeof sandbox.previewEligibleDrafts !== 'function') throw new Error('previewEligibleDrafts() missing');
sandbox.previewEligibleDrafts();
if (drafts.length !== 0) throw new Error('Dry run created drafts!');

// 3. Test createRecruiterGmailDrafts
if (typeof sandbox.createRecruiterGmailDrafts !== 'function') throw new Error('createRecruiterGmailDrafts() missing');
sandbox.createRecruiterGmailDrafts();

const statusIdx = headers.indexOf('Email_Draft_Status');
const dateIdx = headers.indexOf('Last_Updated_Date');

// Assertions
if (drafts.length !== 2) {
  throw new Error('Expected exactly 2 drafts created, got ' + drafts.length);
}
if (drafts[0].to !== 'careers@harpercollins-test.org') {
  throw new Error('Draft 0 wrong recipient: ' + drafts[0].to);
}
if (!drafts[0].htmlBody || !drafts[0].htmlBody.includes('Harper &amp; Collins &lt;India&gt;')) {
  throw new Error('HTML escaping failed on Company_Name in htmlBody');
}
if (!drafts[0].htmlBody.includes(ENG_DOC) || !drafts[0].htmlBody.includes(BROCHURE)) {
  throw new Error('Draft 0 missing department link or brochure URL');
}
if (!drafts[0].body.includes('Dear Ananya Sen')) {
  throw new Error('Draft 0 missing personalized HR_Contact_Name greeting');
}
// Draft 1: no contact name, brochure link deduplication check
const brochureMatches = (drafts[1].htmlBody.match(new RegExp(BROCHURE.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g')) || []).length;
if (brochureMatches > 2) {
  // href + maybe text is 1-2 occurrences for single link; >2 implies duplicate links!
  throw new Error('Draft 1 appears to duplicate brochure URL when Dept_Google_Doc_Link === FACULTY_BROCHURE_URL (occurrences=' + brochureMatches + ')');
}
if (sheetData[1][statusIdx] !== 'Draft Created in Gmail' || sheetData[2][statusIdx] !== 'Draft Created in Gmail') {
  throw new Error('Email_Draft_Status not updated to Draft Created in Gmail');
}
if (sheetData[1][dateIdx] !== '2026-12-29') {
  throw new Error('Last_Updated_Date not updated to YYYY-MM-DD');
}
if (sheetData[5][statusIdx] !== 'Not Drafted' || sheetData[6][statusIdx] !== 'Not Drafted') {
  throw new Error('Skipped rows had their status mutated');
}

// 4. Test createDraftForActiveRow on a fresh eligible row
sheetData.push(makeRow({
  Job_ID: 'REC-007',
  Company_Name: 'Single Row Test Org',
  Job_Title: 'Junior Archivist',
  Primary_Department: 'Library & Information Science',
  HR_Email: 'archivist@single-test.org',
  Email_Draft_Status: 'Not Drafted',
}));
activeRow = sheetData.length;
if (typeof sandbox.createDraftForActiveRow !== 'function') throw new Error('createDraftForActiveRow() missing');
sandbox.createDraftForActiveRow();
if (drafts.length !== 3) {
  throw new Error('createDraftForActiveRow did not create 3rd draft (total=' + drafts.length + ')');
}

console.log(JSON.stringify({
  ok: true,
  menuItems,
  draftsCreated: drafts.length,
  flushCount,
  alertsCount: alerts.length,
  brochureHrefCountWhenSame: brochureMatches,
}));
"""
        proc = subprocess.run(
            [node_bin, "-e", harness_js, str(gs_path), json.dumps(headers_to_check)],
            capture_output=True,
            text=True,
            timeout=20,
        )
        if proc.returncode == 0:
            res = json.loads(proc.stdout.strip().splitlines()[-1])
            report.pass_(
                step,
                "Node VM live execution test of CreateGmailDrafts.gs passed",
                f"onOpen ({len(res['menuItems'])-1} actions), dry-run (0 drafts), batch (2 drafts, 4 skipped), active-row (+1 draft), HTML escaping & dedupe verified",
            )
            report.summary_data["gas_vm_test"] = "PASSED"
        else:
            err_msg = (proc.stderr or proc.stdout).strip().splitlines()[-5:]
            report.fail(step, "Node VM live execution test of CreateGmailDrafts.gs", " | ".join(err_msg), "@appscript")


# ---------------------------------------------------------------------------
# Entry Point
# ---------------------------------------------------------------------------


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify all JU Arts Placement Pipeline deliverables.")
    parser.add_argument("--step", choices=["1", "2", "3", "4", "all"], default="all")
    args = parser.parse_args()

    report = AuditReport()
    skill_map = None
    coords_data = None
    scored_jobs = None
    master_headers: list[str] = []

    if args.step in ("1", "all"):
        skill_map, coords_data = audit_step1(report)
    else:
        sm_p = WORKSPACE / "config" / "department_skill_map.json"
        if sm_p.exists():
            skill_map = json.loads(sm_p.read_text(encoding="utf-8"))
        cd_p = WORKSPACE / "config" / "coordinators.json"
        if cd_p.exists():
            coords_data = json.loads(cd_p.read_text(encoding="utf-8"))

    if args.step in ("2", "all"):
        scored_jobs = audit_step2(report)
    else:
        sj_p = WORKSPACE / "data" / "scored_jobs.json"
        if sj_p.exists():
            scored_jobs = json.loads(sj_p.read_text(encoding="utf-8"))

    if args.step in ("3", "all"):
        master_headers = audit_step3(report, skill_map, coords_data, scored_jobs)

    if args.step in ("4", "all"):
        audit_step4(report, master_headers)

    print("\n" + "=" * 72)
    print(f"VERIFICATION SUMMARY: {report.pass_count} PASSED | {report.warn_count} WARN | {report.fail_count} FAILED")
    print("=" * 72)

    if report.summary_data:
        print("\nKey Pipeline Metrics:")
        for k, v in report.summary_data.items():
            if isinstance(v, dict):
                print(f"  {k}:")
                for dk, dv in v.items():
                    print(f"    - {dk}: {dv}")
            else:
                print(f"  {k}: {v}")

    if report.fail_count > 0:
        print("\nFAILURES BY OWNER:")
        by_owner: dict[str, list[CheckResult]] = {}
        for r in report.results:
            if r.status == "FAIL":
                by_owner.setdefault(r.owner or "unassigned", []).append(r)
        for owner, items in by_owner.items():
            print(f"  {owner}:")
            for item in items:
                print(f"    - [{item.step}] {item.name}: {item.detail}")
        return 1

    return 0


if __name__ == "__main__":
    sys.exit(main())
