# Job Board Scanner

![tests](https://github.com/pcs-2114/job-board-scanner/actions/workflows/ci.yml/badge.svg)
![python](https://img.shields.io/badge/python-3.10%2B-blue)

A command-line tool that searches **hundreds of company career sites at once** for a role and writes the matches to a formatted, filterable Excel workbook.

You give it a list of companies (CSV or Excel) and a role like *"Data Engineer"*. For each company it:
1. works out which job board the company uses
2. pulls the openings through that board's public API
3. scores how well each title and description match
4. extracts the details that matter when applying: salary, location, remote/hybrid, posting date, deadline and **visa sponsorship**

## Contents

- [Quick start](#quick-start)
- [How it works](#how-it-works)
- [Input: company lists](#input-company-lists)
- [Output: the Excel workbook](#output-the-excel-workbook)
- [Options](#options)
- [Matching and scoring](#matching-and-scoring)
- [Responsible scraping](#responsible-scraping)
- [Project structure](#project-structure)
- [Testing](#testing)
- [Troubleshooting](#troubleshooting)
- [Limitations](#limitations)

## Quick start

**Requirements:** Python 3.10+

```bash
git clone https://github.com/pcs-2114/job-board-scanner.git
cd job-board-scanner
python -m venv .venv && source .venv/bin/activate      # Windows: .venv\Scripts\activate
pip install -r requirements.txt

# Interactive: prompts for role and keywords
python job_finder.py

# Non-interactive
python job_finder.py -r "Data Engineer" -k "spark, airflow, azure, databricks" \
    --locations "AZ,Remote,United States" --max-age-days 30 --sponsor-only

# Try it on a handful of companies first
python job_finder.py -r "Data Engineer" -k "python, sql" --limit 10
```

Results go to `output/jobs_<role>_<YYYYMMDD_HHMM>.xlsx`, plus a `.csv` with the same rows.

## How it works

```mermaid
flowchart LR
    A[CSV / XLSX<br/>company lists] --> B[load & normalise<br/>auto-detect columns,<br/>dedupe companies]
    B --> C{resolve job board<br/>cached in .ats_cache.json}
    C -->|URL pattern| D[ATS adapter]
    C -->|link on careers page| D
    C -->|API slug probe| D
    C -->|nothing found| F[generic: JSON-LD<br/>on careers page]
    D --> G[match & score<br/>title, keywords,<br/>location, age]
    F --> G
    G --> H[enrich<br/>salary, sponsorship,<br/>deadline, clearance]
    H --> I[Excel + CSV]
```

**Step 1: Resolve each company's job board.** The resolver tries, in order:
1. Recognise the careers URL itself (e.g. `boards.greenhouse.io/acme` → Greenhouse, token `acme`).
2. Download the careers page (if `robots.txt` allows) and look for links to a known job board.
3. Probe the public Greenhouse, Lever, Ashby and SmartRecruiters APIs with likely slugs built from the company name and domain. A platform named in the sheet's ATS column is tried first.
4. Fall back to reading structured `JobPosting` data (JSON-LD) embedded in the careers page.

Results are cached for later runs. Companies that couldn't be resolved are retried after 7 days.

**Step 2: Fetch postings.** Supported adapters:

| Platform | Method |
|---|---|
| Greenhouse | `boards-api.greenhouse.io` (descriptions included) |
| Lever | `api.lever.co/v0/postings` (salary ranges included) |
| Ashby | `api.ashbyhq.com/posting-api` (compensation included) |
| Workday | CXS search API, with server-side search by role |
| SmartRecruiters | `api.smartrecruiters.com` postings API |
| Workable | `apply.workable.com` accounts API |
| Eightfold | `<company>.eightfold.ai` apply API |
| Amazon | `amazon.jobs` search JSON |
| Anything else | JSON-LD / embedded job JSON on the careers page |

**Step 3: Match, filter and enrich.** See [Matching and scoring](#matching-and-scoring). Descriptions are fetched only for titles that pass a cheap pre-filter, which keeps the number of requests small.

Companies are processed in parallel (`--workers`, default 8). HTTP calls share one pooled session with automatic retries and backoff.

## Input: company lists

Every `.csv` / `.xlsx` in `./CSV` is read automatically (every sheet of an Excel file), or pass files with `--sources`. Column names are matched case-insensitively against these aliases, so most spreadsheets work without editing:

| Field | Required | Accepted column names |
|---|---|---|
| Company | ✅ | `company_name`, `company`, `employer`, `organization`, `name` |
| Careers URL | ✅ | `careers_page_url`, `careers url`, `careers_url`, `jobs url`, `url`, `careers page`, `careers link` |
| ATS hint | | `ats_platform`, `ats` |
| Scraping flag | | `ai_agent_scraping_flag`, `scraping flag`: rows containing *Restricted* or *Blocked* are skipped |
| Industry | | `industry`, `category` |
| Website | | `company_website`, `website`, `domain` |

Minimal example:

```csv
company_name,careers_page_url
Databricks,https://www.databricks.com/company/careers
Plaid,https://jobs.lever.co/plaid
```

Rows without an `http` URL are ignored. If a company appears in more than one file, only the first copy is kept.

The `CSV/` folder includes the lists I use: about 570 employers across software, fintech, banking, IT services and semiconductors, plus a semiconductor/ASIC employer sheet.

## Output: the Excel workbook

| Sheet | Contents |
|---|---|
| **Jobs** | One row per matching job, best matches first. Clickable job/apply links, sponsorship colour-coded (green Yes / red No), filters and frozen header |
| **Sources** | One row per company: detected job board, how it was found, jobs scanned, matches and status. Use it to spot sites that need a manual check |
| **Search** | The parameters used for this run |

Key columns in **Jobs**:

| Column | Meaning |
|---|---|
| `match_score` | 0–100 overall score (title + keywords) |
| `title_match`, `matched_as` | Title similarity and which title variant it matched |
| `company`, `role_title`, `department`, `team` | Posting basics |
| `locations`, `workplace_type`, `employment_type` | Where, remote/hybrid/on-site, full-time/contract |
| `posted_date`, `days_since_posted`, `apply_by` | Freshness and deadline (if stated) |
| `compensation` | Structured salary data, or a pay range found in the description |
| `sponsorship`, `sponsorship_evidence` | *Yes* / *No* / *Not mentioned*, plus the sentence it was based on |
| `clearance_required` | *Yes* if the description asks for a security clearance |
| `keywords_matched`, `keywords_missing` | Which of your keywords appear |
| `job_url`, `apply_url`, `ats`, `careers_page` | Links and source |
| `description_snippet` | First 600 characters of the description |

## Options

| Flag | Default | What it does |
|---|---|---|
| `-r, --role` | prompt | Role to search for |
| `-k, --keywords` | prompt | Comma-separated skills to score descriptions against |
| `-s, --similar` | built-ins | Extra similar titles to include |
| `--no-similar` | off | Match the exact role only |
| `--sources FILE…` | `./CSV/*` | Company list files |
| `--companies` | all | Only companies whose name contains one of these |
| `--locations` | any | Keep jobs whose location contains any of these (unknown locations are kept) |
| `--max-age-days N` | any | Only jobs posted in the last N days |
| `--min-score` | `70` | Title-match threshold 0–100. Lower = broader |
| `--sponsor-only` | off | Drop jobs that explicitly say they won't sponsor visas |
| `--include-restricted` | off | Also scan companies flagged Restricted/Blocked |
| `--workers` | `8` | Companies scanned in parallel |
| `--limit N` | all | Only the first N companies (for testing) |
| `--refresh-cache` | off | Re-detect every company's job board |
| `--out DIR` | `./output` | Output folder |
| `-v, --verbose` | off | Debug logging |

## Matching and scoring

- **Title score (0–100):** token overlap between the job title and the role (80% how much of the role is covered, 20% how much of the title is relevant). Similar titles count at 90% weight. Built-in families cover data engineering (*Analytics Engineer, ETL Developer, Data Platform Engineer, …*), data science, data analysis, ML/AI, software engineering, solutions architecture and ASIC design/verification/physical design. Add your own with `-s`.
- **Keyword score:** the share of your keywords found in the title and description, matched on whole words.
- **Overall:** `match_score = 0.75 × title_score + 25 × keyword_share` when keywords are given.
- **A job is kept if** its title score is at least `--min-score`, **or** it's within 15 points and at least half of your keywords appear. Location, age and sponsorship filters are applied after that.
- **Sponsorship** is detected with phrase patterns ("unable to sponsor", "no visa sponsorship", "H-1B sponsorship available", …). "No" patterns are checked first, and structured ATS fields override the text when present.

## Responsible scraping

- Official public job-board APIs are used wherever possible.
- Companies flagged **Restricted / Blocked** in your sheet are skipped unless you pass `--include-restricted`, and they're listed in the Sources sheet.
- HTML pages are fetched only when the site's `robots.txt` allows it.
- Requests retry with exponential backoff and honour `Retry-After` on HTTP 429.

## Project structure

```
job-board-scanner/
├── job_finder.py            # the whole tool: HTTP, adapters, resolver, scoring, Excel writer, CLI
├── CSV/                     # company lists (input)
├── tests/test_offline.py    # offline tests with mocked job-board APIs
├── requirements.txt
└── .github/workflows/ci.yml # runs the tests on every push
```

Generated at runtime (git-ignored): `output/` and `.ats_cache.json`.

## Testing

```bash
pip install pytest
pytest -q
```

The tests mock the job-board APIs, so they run offline. They cover job-board detection from URLs, title scoring, sponsorship detection, a full end-to-end run that writes the Excel and CSV (including skipping a restricted company) and the `--sponsor-only` filter.

## Troubleshooting

| Symptom | Fix |
|---|---|
| `No usable source rows found` | Your sheet needs a company column and a careers-URL column (see [Input](#input-company-lists)) |
| Many companies show *Could not read job board - check manually* | Their careers site uses a custom system with no structured data. Open the link in the Sources sheet |
| A company resolves to the wrong board | Run with `--refresh-cache`, or put the job-board URL (e.g. `https://jobs.lever.co/name`) in the careers-URL column |
| Too few results | Lower `--min-score` (e.g. 60), drop `--locations`, or add titles with `-s` |
| Too many irrelevant results | Raise `--min-score` or add more specific keywords |
| `HTTP error 429` in Sources | The site is rate-limiting you. Lower `--workers` and re-run later |

## Limitations

- Sponsorship detection only reads what the posting says. *Not mentioned* doesn't mean the company won't sponsor.
- Sites that render jobs only with JavaScript and publish no structured data can't be read.
- Job-board APIs change occasionally. An adapter can break until it's updated.

## Tech

Python · requests (pooled sessions, retries) · pandas · openpyxl · BeautifulSoup · concurrent.futures · pytest · GitHub Actions
