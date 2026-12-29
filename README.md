# JU Arts Campus Placement Pipeline

End-to-end, zero-paid-API campus recruitment operations pipeline for **Jadavpur University — Faculty of Arts**, covering **15 departments**, multi-platform job scraping, cross-department syllabus matching, an ultra-filterable 3-tab Excel/Google Sheets tracker, and a zero-API Google Apps Script Gmail draft generator.

## Pipeline Overview

1. **Dynamic Cross-Department Curriculum Mapping (`scripts/01_extract_and_map.py`, `config/department_skill_map.json`)**
   - Maps overlapping skills, tools, and adjacent career families across all 15 Faculty of Arts departments (`Bengali`, `Comparative Literature`, `Economics`, `Education`, `English`, `Film Studies`, `History`, `International Relations`, `Journalism & Mass Communication`, `Library & Information Science`, `Linguistics`, `Philosophy`, `Physical Education & Sports Science`, `Sanskrit`, `Sociology`) rather than rigid 1-to-1 department silos.
   - Incorporates 12 multi-department role clusters and 32 curated entry-level search queries.

2. **Multi-Platform Job & Recruiter Scraper (`scripts/02_scrape_jobs.py`, `scripts/02c_ingest_manual_posts.py`)**
   - Scrapes entry-level, fresher, trainee, analyst, editorial, research, policy, media, sports, and intern-to-PPO listings across **Indeed (India)**, **Naukri**, **LinkedIn**, **Glassdoor** (via `python-jobspy`) and **DevNetJobsIndia** (`https://devnetjobsindia.org/`).
   - Filters out senior-only roles, deduplicates listings, summarizes JDs into 2–3 lines, extracts publicly listed recruiter emails/LinkedIn URLs, and scores every job across all 15 departments (`Primary` + `Eligible` cross-tags).
   - Includes `scripts/02c_ingest_manual_posts.py` + `data/manual_leads.txt` for ingesting manually copied posts from curator LinkedIn feeds or WhatsApp placement groups.

3. **Filterable Excel & Google Sheets Backend (`scripts/03_build_workbook.py`)**
   - Generates `University_Recruiters_Master.xlsx` with 3 Google-Sheets-compatible tabs (`Master_Tracker`, `Department_Matrix`, `Config_&_Lists`):
     - 37 columns including 15 one-click department filter columns (`Primary` / `Eligible`), frozen panes (`E2`), AutoFilter, clickable job URLs, conditional formatting pills, and `VLOOKUP`-linked department brochure URLs.
     - Dynamic `COUNTIF`/`COUNTIFS` dashboards (zero hardcoded counts) tracking per-department pipeline metrics and per-coordinator workload across all placement coordinators.

4. **Zero-API Gmail Draft Generator (`CreateGmailDrafts.gs`)**
   - Paste into **Extensions → Apps Script** after uploading `University_Recruiters_Master.xlsx` to Google Sheets.
   - Adds a **`Placement Outreach`** toolbar menu (*Generate Gmail Drafts*, *Dry Run Preview*, *Create Draft for Selected Row Only*).
   - Exclusively calls `GmailApp.createDraft()` (never auto-sends), skips rows without valid emails or already drafted/sent, caps batches safely at 40 drafts/run, and stamps `Email_Draft_Status` + `Last_Updated_Date`.

5. **Automated QA Verification (`scripts/04_verify_deliverables.py`)**
   - Runs 71 automated checks across skill mappings, scraped job quality, Excel workbook formulas/validations/conditional formatting, and Google Apps Script syntax & safety.

## Privacy Note

For student privacy, personal coordinator phone numbers and personal email addresses are **excluded** from this public repository (`.gitignore` excludes `config/coordinators.json`, the source coordinator directory PDF, and the generated `University_Recruiters_Master.xlsx`). Copy `config/coordinators.example.json` to `config/coordinators.json` and fill in your private contact details locally before generating the workbook.

## Quickstart

```bash
# 1. Create a Python 3.12 virtual environment and install dependencies
python3.12 -m venv .venv
.venv/bin/pip install -r requirements.txt

# 2. Configure your local coordinator directory (kept gitignored)
cp config/coordinators.example.json config/coordinators.json
# Edit config/coordinators.json with real emails and phone numbers locally

# 3. Scrape live listings & score across all 15 departments
.venv/bin/python scripts/02_scrape_jobs.py

# (Optional) Merge manually pasted leads from LinkedIn/WhatsApp
.venv/bin/python scripts/02c_ingest_manual_posts.py

# 4. Generate University_Recruiters_Master.xlsx
.venv/bin/python scripts/03_build_workbook.py

# 5. Run full 71-check QA verification suite
.venv/bin/python scripts/04_verify_deliverables.py
```

## Google Sheets + Gmail Drafts Setup

1. Upload your locally generated `University_Recruiters_Master.xlsx` to Google Drive and open it as a Google Sheet (`File → Save as Google Sheets`).
2. Update any department brochure URLs in one place on `Department_Matrix` (`A29:B43`) — `Master_Tracker` updates dynamically via `VLOOKUP`.
3. Open **Extensions → Apps Script**, paste the contents of `CreateGmailDrafts.gs`, save, and reload the sheet.
4. Run **Placement Outreach → Create Draft for Selected Row Only** on a test row with your own email before generating batch drafts.
