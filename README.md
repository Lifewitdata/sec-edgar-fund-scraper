
#  SEC EDGAR Fund Data Scraper & Quality Checker

A Python pipeline that collects private equity fund filings from SEC EDGAR, extracts key deal fields, runs automated data quality checks, and exports a two-sheet Excel audit report — built to reflect real workflows used in private markets data teams.

---

## 📌 Project Overview

Private markets data comes from dozens of public sources — SEC filings, company websites, regulatory databases. Before any of it reaches a client, it needs to be collected, cleaned, and checked. This project simulates that full pipeline:

- Fetch real Form D filings from the SEC EDGAR public API
- Parse and extract structured fields from raw nested JSON
- Run automated quality checks — flag nulls, duplicates, and bad formats
- Export a professional two-sheet Excel report with clean data and a QA audit log

---

## 🗂️ Project Structure

```
sec_fund_scraper/
│
├── data/
│   ├── raw/
│   │   ├── filings_raw.json        ← raw API response saved to disk
│   │   ├── filings_parsed.json     ← flat extracted records
│   │   ├── filings_clean.json      ← deduplicated clean data
│   │   └── qa_log.json             ← audit trail of all issues found
│   └── output/
│       └── fund_report.xlsx        ← final two-sheet Excel report
│
├── scraper.py                      ← Step 1: fetch filings from SEC EDGAR
├── parser.py                       ← Step 2: extract fields from raw JSON
├── quality_check.py                ← Step 3: flag data quality issues
├── export.py                       ← Step 4: build Excel report
├── requirements.txt                ← all dependencies
└── README.md
```

---

## ⚙️ How It Works — Pipeline Overview

```
SEC EDGAR API
     │
     ▼
scraper.py          ← fetches Form D filings via requests
     │
     ▼
filings_raw.json    ← raw nested JSON saved to disk
     │
     ▼
parser.py           ← extracts flat fields with BeautifulSoup + json
     │
     ▼
filings_parsed.json ← one clean record per filing
     │
     ▼
quality_check.py    ← pandas checks: nulls, duplicates, bad dates, bad names
     │
     ├── filings_clean.json   ← deduplicated output
     └── qa_log.json          ← audit log of every issue flagged
          │
          ▼
export.py           ← openpyxl builds the final Excel report
     │
     ▼
fund_report.xlsx
├── Sheet 1: Fund Data    ← clean records with styled headers
└── Sheet 2: QA Report    ← missing values, bad dates, duplicate count
```

---

## 📋 What Each File Does

### `scraper.py` — Fetch SEC EDGAR Filings
Hits the SEC EDGAR full-text search API to pull real **Form D** filings — the regulatory forms private funds file when raising capital.

- Uses `requests` with a proper `User-Agent` header (required by SEC)
- Paginates across multiple result pages
- Adds a 1-second delay between requests to respect the SEC's rate limit
- Saves raw JSON to disk so re-runs don't need to re-fetch

```python
# what it fetches
BASE_URL = "https://efts.sec.gov/LATEST/search-index"
params   = { "q": "private equity", "forms": "D", "dateRange": "custom", ... }
```

---

### `parser.py` — Extract Deal Fields
Loops through every raw filing and pulls the fields we care about into a flat dictionary.

Handles missing nested keys safely with `.get()` — no crashes on incomplete records.

| Field extracted | Source in raw JSON |
|---|---|
| `fund_name` | `_source.entity_name` |
| `date_filed` | `_source.file_date` |
| `form_type` | `_source.form_type` |
| `state_incorporated` | `_source.state_of_inc` |
| `city` | `_source.business_address.city` |
| `state_operations` | `_source.business_address.state` |

---

### `quality_check.py` — Automated QA with pandas
Loads parsed records into a DataFrame and runs four checks:

| Check | What it catches |
|---|---|
| Null check | Any column with missing values — count + percentage |
| Duplicate check | Rows with identical fund name AND date filed |
| Date format check | Dates that are blank or not in `YYYY-MM-DD` format |
| Fund name check | Names that are blank, too short, or just numbers |

All issues are compiled into a `qa_log.json` — the audit trail that documents every problem found before the data goes to clients.

---

### `export.py` — Excel Report with openpyxl
Builds a professional two-sheet Excel workbook:

**Sheet 1 — Fund Data**
- Dark blue styled headers
- Alternating row shading for readability
- Frozen top row so headers stay visible while scrolling
- Columns sized to content

**Sheet 2 — QA Report**
- Section headers for each issue category
- Total records in, duplicate count, bad date count, missing field breakdown
- Designed to be handed directly to a team lead

---

## 🚀 How to Run

**Requirements:** Python 3.8+

```bash
# 1. clone the repo
git clone https://github.com/yourusername/sec-fund-scraper.git
cd sec-fund-scraper

# 2. install dependencies
pip install -r requirements.txt

# 3. create the folder structure
python setup_folders.py

# 4. run the pipeline step by step
python scraper.py         ← fetches 30 filings from SEC EDGAR
python parser.py          ← extracts clean fields
python quality_check.py   ← runs QA checks and saves audit log
python export.py          ← builds the Excel report
```

> The final report will be saved at `data/output/fund_report.xlsx`

---

## 📦 Dependencies

```
requests==2.31.0        ← HTTP requests to SEC EDGAR API
beautifulsoup4==4.12.3  ← HTML/XML parsing
pandas==2.2.2           ← data cleaning and quality checks
openpyxl==3.1.2         ← Excel report generation
lxml==5.2.1             ← fast HTML parser used by BeautifulSoup
```

Install all at once:
```bash
pip install -r requirements.txt
```

---

## 📊 Sample Output — QA Check

```
Loaded 30 raw filings from: data/raw/filings_raw.json

Parsed:  30 filings
Skipped: 0 filings (no source data)

--- Missing Values ---
  city: 4 missing (13.3%)
  state_operations: 2 missing (6.7%)

--- Duplicates ---
  No duplicates found

--- Date Format Check ---
  All dates are valid

--- Fund Name Check ---
  All fund names look valid

--- Cleaning ---
  Removed 0 duplicate rows
  Clean records remaining: 30
  Saved clean data to: data/raw/filings_clean.json
  Saved QA log to:     data/raw/qa_log.json
```

---

## 📊 Sample Output — Excel Report

**Sheet 1: Fund Data**

| # | Fund Name | Date Filed | Form Type | State Incorporated | City | State Operations |
|---|---|---|---|---|---|---|
| 1 | Blackstone Real Estate Fund IX LP | 2024-03-15 | D | DE | New York | NY |
| 2 | Apollo Global Management Credit Fund | 2024-05-22 | D | DE | New York | NY |

**Sheet 2: QA Report**

| | |
|---|---|
| Total records ingested | 30 |
| Duplicate rows found | 0 |
| Bad date entries | 0 |
| Suspicious fund names | 0 |

| Column | Missing Count | Missing % |
|---|---|---|
| city | 4 | 13.3% |
| state_operations | 2 | 6.7% |

---

## 🧠 Python Concepts Covered

| Concept | Where used |
|---|---|
| `requests` + pagination | `scraper.py` — multi-page API fetching |
| `time.sleep()` | `scraper.py` — rate limit compliance |
| Nested `.get()` | `parser.py` — safe extraction from messy JSON |
| `pandas` DataFrame | `quality_check.py` — QA checks across all records |
| `isna()`, `duplicated()` | `quality_check.py` — null and duplicate detection |
| `pd.to_datetime()` | `quality_check.py` — date format validation |
| `openpyxl` Workbook | `export.py` — Excel generation with styles |
| `PatternFill`, `Font`, `Border` | `export.py` — professional report formatting |
| JSON read/write | all files — saving state between pipeline steps |
| `os.makedirs()` | all files — safe folder creation |

---

## 💼 Why This Project

This project was built to demonstrate the core skills required in a private markets data role:

- Collecting structured and unstructured data from public sources
- Interpreting regulatory filings (SEC Form D — private placements)
- Running systematic data quality checks before data reaches clients
- Producing clear audit documentation for every decision made
- Building a repeatable, modular pipeline that can be extended

The data source (SEC EDGAR Form D) is real and publicly available. Every filing in the output is an actual private fund that raised capital in the US market.

---

## 📁 Tech Stack

| Tool | Purpose |
|---|---|
| Python 3.8+ | Pipeline language |
| requests | HTTP API calls to SEC EDGAR |
| BeautifulSoup4 | HTML/XML parsing |
| pandas | Data cleaning and quality checks |
| openpyxl | Excel report generation |
| SEC EDGAR API | Free public source of real fund filings |

---

## 🔗 Data Source

All data is fetched from the **SEC EDGAR Full-Text Search API** — a free, public API maintained by the US Securities and Exchange Commission.

- API docs: https://efts.sec.gov/LATEST/search-index
- Form D overview: https://www.sec.gov/smallbusiness/exemptofferings/formd
- No API key required. No authentication needed.

---

## 👤 Author

Built as a portfolio project demonstrating Python data engineering skills for private markets data roles.  
Feel free to fork, change the search keyword, extend the QA checks, or add new fields to the parser.
