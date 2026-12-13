#!/usr/bin/env python3
"""
job_finder.py  -  Search every careers site listed in your CSV/Excel files for a role.

Usage examples
--------------
  python job_finder.py                                   # prompts for role + keywords
  python job_finder.py -r "Data Engineer" -k "spark, airflow, azure, databricks"
  python job_finder.py -r "ASIC Verification Engineer" -k "UVM, SystemVerilog" \
        --sources CSV/semiconductor_asic_employers_US.xlsx --max-age-days 30
  python job_finder.py -r "Data Engineer" -k "python,sql" --sponsor-only --locations "AZ,Remote,United States"

What it does
------------
1. Reads every .csv / .xlsx in ./CSV (or --sources). Column names are auto-detected
   (company, careers URL, ATS platform, scraping flag, industry).
2. For each company it resolves the job board behind the careers page and pulls jobs:
      Greenhouse, Lever, Ashby, Workday, SmartRecruiters, Workable, Eightfold,
      YC "Work at a Startup", Amazon Jobs, plus a generic fallback that reads
      JSON-LD JobPosting / embedded job JSON from the careers page itself.
   Resolution results are cached in .ats_cache.json so later runs are faster.
3. Matches the role name (and similar titles) + keywords, enriches matches with
   descriptions, and extracts: posted date, apply-by, department, compensation,
   locations, workplace type, sponsorship signal, clearance requirement, links.
4. Writes an Excel (clickable links, filters) + CSV to ./output, with a "Sources"
   sheet showing what happened for every company (so you can see which sites
   need a manual check).

Companies flagged Restricted / Blocked / "AI bots blocked" in your sheet are skipped
unless you pass --include-restricted. Generic HTML scraping also honours robots.txt.

Requires: pip install requests pandas openpyxl beautifulsoup4   (rapidfuzz optional)
"""
from __future__ import annotations

import argparse
import concurrent.futures as cf
import datetime as dt
import html
import json
import logging
import re
import sys
import threading
import time
import urllib.robotparser
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Iterable
from urllib.parse import urlparse, urljoin

import pandas as pd
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

try:
    from bs4 import BeautifulSoup
except ImportError:  # pragma: no cover
    BeautifulSoup = None

log = logging.getLogger("job_finder")
HERE = Path(__file__).resolve().parent
TODAY = dt.date.today()

# ----------------------------------------------------------------------------
# HTTP
# ----------------------------------------------------------------------------
UA = ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/126.0 Safari/537.36 JobFinder/1.0 (personal job search)")
TIMEOUT = 20


def make_session() -> requests.Session:
    s = requests.Session()
    retry = Retry(total=3, backoff_factor=1.0, status_forcelist=(429, 500, 502, 503, 504),
                  allowed_methods=("GET", "POST"), respect_retry_after_header=True)
    s.mount("https://", HTTPAdapter(max_retries=retry, pool_maxsize=32))
    s.mount("http://", HTTPAdapter(max_retries=retry, pool_maxsize=32))
    s.headers.update({"User-Agent": UA, "Accept-Language": "en-US,en;q=0.9"})
    return s


SESSION = make_session()


def get_json(url, **kw):
    r = SESSION.get(url, timeout=TIMEOUT, **kw)
    r.raise_for_status()
    return r.json()


def post_json(url, payload, **kw):
    r = SESSION.post(url, json=payload, timeout=TIMEOUT,
                     headers={"Content-Type": "application/json", "Accept": "application/json"}, **kw)
    r.raise_for_status()
    return r.json()


def get_text(url):
    r = SESSION.get(url, timeout=TIMEOUT)
    r.raise_for_status()
    return r.text, r.url


_robots: dict[str, urllib.robotparser.RobotFileParser | None] = {}
_robots_lock = threading.Lock()


def robots_allows(url: str) -> bool:
    p = urlparse(url)
    host = f"{p.scheme}://{p.netloc}"
    with _robots_lock:
        rp = _robots.get(host, "missing")
    if rp == "missing":
        rp = urllib.robotparser.RobotFileParser()
        try:
            r = SESSION.get(host + "/robots.txt", timeout=10)
            if r.status_code >= 400:
                rp = None                       # no robots.txt -> allowed
            else:
                rp.parse(r.text.splitlines())
        except requests.RequestException:
            rp = None
        with _robots_lock:
            _robots[host] = rp
    return True if rp is None else rp.can_fetch(UA, url)


# ----------------------------------------------------------------------------
# Text helpers
# ----------------------------------------------------------------------------
def html_to_text(s: str | None) -> str:
    if not s:
        return ""
    s = html.unescape(s)
    if BeautifulSoup is not None:
        s = BeautifulSoup(s, "html.parser").get_text(" ")
    else:
        s = re.sub(r"<[^>]+>", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def parse_date(v) -> dt.date | None:
    """ISO strings, epoch (s/ms), 'Posted 3 Days Ago', 'Posted Today', '30+ days ago'..."""
    if v is None or v == "" or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        ts = v / 1000 if v > 1e11 else v
        try:
            return dt.datetime.fromtimestamp(ts, dt.timezone.utc).date()
        except (OverflowError, OSError, ValueError):
            return None
    s = str(v).strip().lower()
    if "today" in s or "just posted" in s or "hour" in s:
        return TODAY
    if "yesterday" in s:
        return TODAY - dt.timedelta(days=1)
    m = re.search(r"(\d+)\+?\s*(day|week|month)s?\s*ago", s)
    if m:
        n, unit = int(m.group(1)), m.group(2)
        return TODAY - dt.timedelta(days=n * {"day": 1, "week": 7, "month": 30}[unit])
    try:
        d = pd.to_datetime(str(v), utc=True, errors="coerce")
        return None if pd.isna(d) else d.date()
    except Exception:
        return None


MONEY = r"\$\s?\d{1,3}(?:,\d{3})+(?:\.\d+)?|\$\s?\d+(?:\.\d+)?\s?[kK]\b|\$\s?\d+(?:\.\d+)?"
COMP_RE = re.compile(
    rf"({MONEY})\s*(?:-|–|—|to)\s*({MONEY}|\d{{1,3}}(?:,\d{{3}})+)(\s*(?:USD)?\s*(?:per|/|an?)\s*(?:year|yr|annum|hour|hr))?",
    re.I)
SINGLE_COMP_RE = re.compile(
    rf"(?:salary|pay|compensation|base)[^.$]{{0,60}}?({MONEY})(\s*(?:per|/|an?)\s*(?:year|yr|hour|hr))?", re.I)


USD_RANGE_RE = re.compile(r"\d{2,3}(?:,\d{3})+(?:\.\d+)?\s*USD\s*(?:-|–|—|to)\s*\d{2,3}(?:,\d{3})+(?:\.\d+)?\s*USD", re.I)


def find_compensation(text: str) -> str:
    if not text:
        return ""
    m = USD_RANGE_RE.search(text)
    if m:
        return m.group(0)
    m = COMP_RE.search(text)
    if m:
        return re.sub(r"\s+", " ", m.group(0)).strip()
    m = SINGLE_COMP_RE.search(text)
    return re.sub(r"\s+", " ", (m.group(1) + (m.group(2) or ""))).strip() if m else ""


SPONSOR_NO = [
    r"(?:not|unable to|won['’]?t|will not|cannot|can['’]?t|do(?:es)? not|are not able to)\s+(?:currently\s+)?(?:provide|offer|support|sponsor)\w*\s*(?:\w+\s+){0,4}?(?:visa|sponsorship|h-?1b)",
    r"(?:visa|immigration|employment)\s+sponsorship\s+(?:is\s+)?(?:not|unavailable)",
    r"no\s+(?:visa\s+)?sponsorship",
    r"without\s+(?:the\s+)?(?:need\s+for\s+)?(?:current\s+or\s+future\s+)?(?:employer\s+|visa\s+|immigration\s+)?sponsorship",
    r"(?:must|required to)\s+be\s+(?:a\s+)?u\.?s\.?\s+(?:citizen|person)",
    r"u\.?s\.?\s+citizenship\s+(?:is\s+)?required",
    r"(?:green card|permanent resident)s?\s+(?:holders?\s+)?only",
]
SPONSOR_YES = [
    r"(?:visa|h-?1b|immigration)\s+sponsorship\s+(?:is\s+)?(?:available|provided|offered|possible|considered)",
    r"(?:will|can|may|able to|happy to|open to)\s+(?:provide\s+|offer\s+)?sponsor",
    r"sponsorship\s+(?:is\s+)?(?:available|provided|offered|possible)",
    r"h-?1b\s+(?:transfer|sponsorship)\s+(?:is\s+)?(?:available|welcome|supported|considered)",
    r"we\s+sponsor\s+visas?",
]
CLEARANCE_RE = re.compile(r"(?:security|secret|ts/sci|top secret|dod)\s*(?:/\s*sci\s*)?clearance|active\s+(?:secret|ts)\b", re.I)


def detect_sponsorship(text: str, structured: str = "") -> tuple[str, str]:
    """Returns (Yes / No / Not mentioned, evidence snippet)."""
    if structured:
        st = structured.lower()
        if any(w in st for w in ("will sponsor", "sponsor", "yes")) and not any(
                w in st for w in ("not", "no ", "citizen", "only")):
            return "Yes", structured
        if any(w in st for w in ("not", "citizen", "only", "no")):
            return "No", structured
    if not text:
        return "Not mentioned", ""
    for label, pats in (("No", SPONSOR_NO), ("Yes", SPONSOR_YES)):
        for p in pats:
            m = re.search(p, text, re.I)
            if m:
                a, b = max(0, m.start() - 80), min(len(text), m.end() + 80)
                return label, "…" + text[a:b].strip() + "…"
    if re.search(r"sponsor|h-?1b|work authori[sz]ation", text, re.I):
        m = re.search(r"sponsor|h-?1b|work authori[sz]ation", text, re.I)
        a, b = max(0, m.start() - 100), min(len(text), m.end() + 100)
        return "Unclear", "…" + text[a:b].strip() + "…"
    return "Not mentioned", ""


APPLY_BY_RE = re.compile(
    r"(?:apply by|application deadline|deadline to apply|closing date|applications? (?:will be )?(?:accepted|close[sd]?|open) (?:until|through|on|by))[:\s]*"
    r"([A-Z][a-z]+\.? \d{1,2},? \d{4}|\d{1,2}/\d{1,2}/\d{2,4}|\d{4}-\d{2}-\d{2}|\d{1,2} [A-Z][a-z]+ \d{4})", re.I)


def find_apply_by(text: str) -> str:
    m = APPLY_BY_RE.search(text or "")
    if not m:
        return ""
    d = parse_date(m.group(1))
    return d.isoformat() if d else m.group(1)


def workplace_from(text: str, loc: str = "") -> str:
    t = f"{loc} {text[:3000] if text else ''}".lower()
    if "hybrid" in t:
        return "Hybrid"
    if re.search(r"\bremote\b", t):
        return "Remote"
    return ""


# ----------------------------------------------------------------------------
# Matching
# ----------------------------------------------------------------------------
SIMILAR_TITLES = {
    "data engineer": ["analytics engineer", "big data engineer", "data platform engineer", "etl developer",
                      "data warehouse engineer", "data integration engineer", "data pipeline engineer",
                      "cloud data engineer", "data infrastructure engineer", "databricks engineer",
                      "business intelligence engineer", "data ops engineer", "data architect"],
    "data scientist": ["machine learning scientist", "applied scientist", "research scientist",
                       "decision scientist", "data science", "quantitative analyst"],
    "data analyst": ["business analyst", "analytics analyst", "business intelligence analyst",
                     "product analyst", "reporting analyst", "insights analyst"],
    "machine learning engineer": ["ml engineer", "ai engineer", "applied machine learning engineer",
                                  "mlops engineer", "deep learning engineer", "applied scientist"],
    "ai engineer": ["machine learning engineer", "genai engineer", "llm engineer", "applied ai engineer"],
    "software engineer": ["software developer", "backend engineer", "full stack engineer", "swe"],
    "asic design engineer": ["rtl design engineer", "asic engineer", "digital design engineer",
                             "soc design engineer", "logic design engineer", "silicon design engineer"],
    "asic verification engineer": ["design verification engineer", "dv engineer", "soc verification engineer",
                                   "verification engineer", "uvm verification engineer"],
    "physical design engineer": ["pd engineer", "asic physical design engineer", "place and route engineer",
                                 "implementation engineer", "timing engineer", "sta engineer",
                                 "physical verification engineer"],
    "solutions architect": ["cloud architect", "solutions engineer", "data architect", "cloud solutions architect"],
}
ABBREV = {r"\bsr\.?\b": "", r"\bjr\.?\b": "", r"\bml\b": "machine learning", r"\bai/ml\b": "ai machine learning",
          r"\bbi\b": "business intelligence", r"\bswe\b": "software engineer", r"\bdv\b": "design verification",
          r"\bpd\b": "physical design", r"\bsde\b": "software engineer", r"\bgenai\b": "generative ai"}
NOISE = {"senior", "junior", "lead", "staff", "principal", "ii", "iii", "iv", "i", "1", "2", "3", "4",
         "the", "of", "and", "for", "a", "an", "to", "in", "at", "with", "level", "associate", "mid",
         "experienced", "entry", "new", "grad", "remote", "hybrid", "onsite", "us", "usa", "team"}


def _norm_tokens(s: str) -> list[str]:
    s = s.lower()
    for pat, rep in ABBREV.items():
        s = re.sub(pat, rep, s)
    toks = re.findall(r"[a-z0-9+#]+", s)
    return [t for t in toks if t not in NOISE]


def _tok_eq(a: str, b: str) -> bool:
    if a == b:
        return True
    n = min(len(a), len(b))
    return n >= 4 and a[:max(4, n - 2)] == b[:max(4, n - 2)]  # engineer~engineering, analyst~analytics


def title_score(title: str, variant: str) -> float:
    v, t = _norm_tokens(variant), _norm_tokens(title)
    if not v or not t:
        return 0.0
    hit_v = sum(any(_tok_eq(a, b) for b in t) for a in v)
    hit_t = sum(any(_tok_eq(b, a) for a in v) for b in t)
    coverage, precision = hit_v / len(v), hit_t / len(t)
    return round(100 * (0.8 * coverage + 0.2 * precision), 1)


@dataclass
class Query:
    role: str
    keywords: list[str]
    similar: list[str]
    min_score: float = 70
    locations: list[str] = field(default_factory=list)
    max_age_days: int | None = None
    sponsor_only: bool = False

    @property
    def variants(self) -> list[tuple[str, float]]:
        out = [(self.role, 1.0)] + [(s, 0.9) for s in self.similar]
        seen, res = set(), []
        for v, w in out:
            if v.lower() not in seen:
                seen.add(v.lower()); res.append((v, w))
        return res

    @property
    def search_terms(self) -> list[str]:
        """Server-side search strings for boards that support search (keeps requests small)."""
        return [self.role] + self.similar[:3]

    def best_title(self, title: str) -> tuple[float, str]:
        best = (0.0, "")
        for v, w in self.variants:
            sc = title_score(title, v) * w
            if sc > best[0]:
                best = (round(sc, 1), v)
        return best

    def keyword_hits(self, text: str) -> list[str]:
        return [k for k in self.keywords if re.search(rf"(?<![a-z0-9]){re.escape(k.lower())}(?![a-z0-9])", text.lower())]


# ----------------------------------------------------------------------------
# Job model
# ----------------------------------------------------------------------------
@dataclass
class Job:
    company: str
    title: str
    url: str = ""
    apply_url: str = ""
    job_id: str = ""
    department: str = ""
    team: str = ""
    locations: str = ""
    workplace_type: str = ""
    employment_type: str = ""
    posted_date: dt.date | None = None
    apply_by: str = ""
    compensation: str = ""
    sponsorship_structured: str = ""
    description: str = ""
    ats: str = ""
    extra: dict = field(default_factory=dict)
    detail_fetcher: Callable[["Job"], None] | None = field(default=None, repr=False)

    def ensure_details(self):
        if self.detail_fetcher and not self.description:
            try:
                self.detail_fetcher(self)
            except Exception as e:  # details are best-effort
                log.debug("detail fetch failed %s: %s", self.url, e)
            self.detail_fetcher = None


# ----------------------------------------------------------------------------
# ATS adapters  (each returns list[Job])
# ----------------------------------------------------------------------------
def fetch_greenhouse(company, token, q: Query) -> list[Job]:
    data = get_json(f"https://boards-api.greenhouse.io/v1/boards/{token}/jobs", params={"content": "true"})
    jobs = []
    for j in data.get("jobs", []):
        desc = html_to_text(j.get("content"))
        offices = ", ".join(o.get("name", "") for o in j.get("offices") or [] if o.get("name"))
        loc = (j.get("location") or {}).get("name", "")
        meta = {m.get("name", ""): m.get("value") for m in j.get("metadata") or [] if m.get("name")}
        jobs.append(Job(
            company=company, title=j.get("title", ""), url=j.get("absolute_url", ""), apply_url=j.get("absolute_url", ""),
            job_id=str(j.get("id", "")), department=", ".join(d.get("name", "") for d in j.get("departments") or []),
            locations=loc if not offices or offices == loc else f"{loc} | {offices}",
            posted_date=parse_date(j.get("first_published") or j.get("updated_at")),
            description=desc, ats="Greenhouse", extra={k: v for k, v in meta.items() if v}))
    return jobs


def fetch_lever(company, token, q: Query) -> list[Job]:
    data = get_json(f"https://api.lever.co/v0/postings/{token}", params={"mode": "json"})
    jobs = []
    for j in data if isinstance(data, list) else []:
        cat = j.get("categories") or {}
        lists = " ".join(f"{l.get('text', '')}: {html_to_text(l.get('content'))}" for l in j.get("lists") or [])
        desc = " ".join(filter(None, [j.get("descriptionPlain"), lists, j.get("additionalPlain")]))
        sr = j.get("salaryRange") or {}
        comp = ""
        if sr.get("min"):
            comp = f"{sr.get('currency', '')} {sr['min']:,}–{sr.get('max', 0):,} {sr.get('interval', '')}".strip()
        locs = cat.get("allLocations") or [cat.get("location", "")]
        jobs.append(Job(
            company=company, title=j.get("text", ""), url=j.get("hostedUrl", ""), apply_url=j.get("applyUrl", ""),
            job_id=j.get("id", ""), department=cat.get("department", ""), team=cat.get("team", ""),
            locations=", ".join(filter(None, locs)), workplace_type=(j.get("workplaceType") or "").title(),
            employment_type=cat.get("commitment", ""), posted_date=parse_date(j.get("createdAt")),
            compensation=comp, description=desc, ats="Lever"))
    return jobs


def fetch_ashby(company, token, q: Query) -> list[Job]:
    data = get_json(f"https://api.ashbyhq.com/posting-api/job-board/{token}", params={"includeCompensation": "true"})
    jobs = []
    for j in data.get("jobs", []):
        if j.get("isListed") is False:
            continue
        comp = (j.get("compensation") or {})
        locs = [j.get("location", "")] + [s.get("location", "") for s in j.get("secondaryLocations") or []]
        jobs.append(Job(
            company=company, title=j.get("title", ""), url=j.get("jobUrl", ""), apply_url=j.get("applyUrl", ""),
            job_id=j.get("id", ""), department=j.get("department", ""), team=j.get("team", ""),
            locations=", ".join(filter(None, locs)),
            workplace_type=(j.get("workplaceType") or ("Remote" if j.get("isRemote") else "")).title(),
            employment_type=j.get("employmentType", ""), posted_date=parse_date(j.get("publishedAt")),
            compensation=comp.get("scrapeableCompensationSalarySummary") or comp.get("compensationTierSummary") or "",
            description=j.get("descriptionPlain") or html_to_text(j.get("descriptionHtml")), ats="Ashby"))
    return jobs


WD_RE = re.compile(r"https?://([\w-]+)\.(wd\d+)\.myworkdayjobs\.com/(?:[a-z]{2}-[A-Z]{2}/)?([\w-]+)", re.I)


def fetch_workday(company, token, q: Query) -> list[Job]:
    tenant, wd, site = token.split("|")
    base = f"https://{tenant}.{wd}.myworkdayjobs.com"
    api = f"{base}/wday/cxs/{tenant}/{site}"
    seen, jobs = set(), []
    for term in q.search_terms:
        offset = 0
        while offset < 200:                                 # cap per search term
            data = post_json(f"{api}/jobs", {"appliedFacets": {}, "limit": 20, "offset": offset, "searchText": term})
            posts = data.get("jobPostings") or []
            for p in posts:
                path = p.get("externalPath", "")
                if not path or path in seen:
                    continue
                seen.add(path)
                job = Job(company=company, title=p.get("title", ""), url=f"{base}/en-US/{site}{path}",
                          apply_url=f"{base}/en-US/{site}{path}/apply", locations=p.get("locationsText", ""),
                          posted_date=parse_date(p.get("postedOn")), job_id=", ".join(p.get("bulletFields") or []),
                          ats="Workday")

                def details(jb: Job, _path=path):
                    info = get_json(f"{api}{_path}").get("jobPostingInfo", {})
                    jb.description = html_to_text(info.get("jobDescription"))
                    locs = [info.get("location", "")] + list(info.get("additionalLocations") or [])
                    jb.locations = ", ".join(filter(None, locs)) or jb.locations
                    jb.employment_type = info.get("timeType", "")
                    jb.workplace_type = info.get("remoteType", "") or jb.workplace_type
                    jb.job_id = info.get("jobReqId", jb.job_id)
                    jb.posted_date = parse_date(info.get("startDate")) or jb.posted_date
                    if info.get("endDate"):
                        jb.apply_by = str(parse_date(info["endDate"]) or info["endDate"])
                    jb.url = info.get("externalUrl") or jb.url
                job.detail_fetcher = details
                jobs.append(job)
            offset += 20
            if len(posts) < 20 or offset >= (data.get("total") or 0):
                break
    return jobs


def fetch_smartrecruiters(company, token, q: Query) -> list[Job]:
    jobs, seen = [], set()
    for term in q.search_terms:
        data = get_json(f"https://api.smartrecruiters.com/v1/companies/{token}/postings",
                        params={"q": term, "limit": 100})
        for p in data.get("content", []):
            if p["id"] in seen:
                continue
            seen.add(p["id"])
            loc = p.get("location") or {}
            job = Job(company=company, title=p.get("name", ""), job_id=p["id"],
                      url=f"https://jobs.smartrecruiters.com/{token}/{p['id']}",
                      apply_url=f"https://jobs.smartrecruiters.com/{token}/{p['id']}",
                      department=(p.get("department") or {}).get("label", ""),
                      locations=", ".join(filter(None, [loc.get("city"), loc.get("region"), loc.get("country", "").upper()])),
                      workplace_type="Remote" if loc.get("remote") else ("Hybrid" if loc.get("hybrid") else ""),
                      employment_type=(p.get("typeOfEmployment") or {}).get("label", ""),
                      posted_date=parse_date(p.get("releasedDate")), ats="SmartRecruiters")
            ref = p.get("ref")

            def details(jb: Job, _ref=ref):
                d = get_json(_ref)
                secs = (d.get("jobAd") or {}).get("sections") or {}
                jb.description = " ".join(html_to_text((v or {}).get("text")) for v in secs.values())
                jb.apply_url = d.get("applyUrl") or jb.apply_url
            if ref:
                job.detail_fetcher = details
            jobs.append(job)
    return jobs


def fetch_workable(company, token, q: Query) -> list[Job]:
    jobs, token_next = [], None
    for _ in range(10):
        body = {"query": "", "location": [], "department": [], "worktype": [], "remote": []}
        if token_next:
            body["token"] = token_next
        data = post_json(f"https://apply.workable.com/api/v3/accounts/{token}/jobs", body)
        for p in data.get("results", []):
            loc = p.get("location") or {}
            sc = p.get("shortcode", "")
            job = Job(company=company, title=p.get("title", ""), job_id=sc,
                      url=f"https://apply.workable.com/{token}/j/{sc}/", apply_url=f"https://apply.workable.com/{token}/j/{sc}/apply/",
                      department=", ".join(p.get("department") or []) if isinstance(p.get("department"), list) else (p.get("department") or ""),
                      locations=", ".join(filter(None, [loc.get("city"), loc.get("region"), loc.get("country")])),
                      workplace_type=(p.get("workplace") or "").replace("_", " ").title(),
                      employment_type=p.get("type", ""), posted_date=parse_date(p.get("published")), ats="Workable")

            def details(jb: Job, _sc=sc):
                d = get_json(f"https://apply.workable.com/api/v2/accounts/{token}/jobs/{_sc}")
                jb.description = html_to_text(" ".join(str(d.get(k, "")) for k in ("description", "requirements", "benefits")))
            job.detail_fetcher = details
            jobs.append(job)
        token_next = data.get("nextPage")
        if not token_next:
            break
    return jobs


def fetch_eightfold(company, token, q: Query) -> list[Job]:
    sub, domain = token.split("|")
    jobs, seen = [], set()
    for term in q.search_terms:
        for start in range(0, 100, 10):
            data = get_json(f"https://{sub}.eightfold.ai/api/apply/v2/jobs",
                            params={"domain": domain, "query": term, "start": start, "num": 10, "sort_by": "relevance"})
            pos = data.get("positions") or []
            for p in pos:
                if p.get("id") in seen:
                    continue
                seen.add(p.get("id"))
                url = p.get("canonicalPositionUrl") or f"https://{sub}.eightfold.ai/careers?pid={p.get('id')}&domain={domain}"
                jobs.append(Job(company=company, title=p.get("name", ""), job_id=str(p.get("display_job_id") or p.get("id")),
                                url=url, apply_url=url, department=p.get("department", "") or p.get("business_unit", ""),
                                locations="; ".join(p.get("locations") or [p.get("location", "")]),
                                workplace_type=(p.get("work_location_option") or "").title(),
                                posted_date=parse_date(p.get("t_create") or p.get("t_update")),
                                description=html_to_text(p.get("job_description")), ats="Eightfold"))
            if len(pos) < 10:
                break
    return jobs


def fetch_amazon(company, token, q: Query) -> list[Job]:
    jobs, seen = [], set()
    for term in q.search_terms:
        for offset in range(0, 300, 100):
            data = get_json("https://www.amazon.jobs/en/search.json",
                            params={"base_query": term, "result_limit": 100, "offset": offset, "sort": "recent"})
            for p in data.get("jobs", []):
                if p.get("id_icims") in seen:
                    continue
                seen.add(p.get("id_icims"))
                desc = " ".join(html_to_text(p.get(k)) for k in ("description", "basic_qualifications", "preferred_qualifications"))
                url = "https://www.amazon.jobs" + p.get("job_path", "")
                jobs.append(Job(company=p.get("company_name") or company, title=p.get("title", ""), job_id=str(p.get("id_icims", "")),
                                url=url, apply_url=p.get("url_next_step") or url, department=p.get("job_category", ""),
                                team=(p.get("team") or {}).get("label", "") if isinstance(p.get("team"), dict) else "",
                                locations=p.get("normalized_location") or p.get("location", ""),
                                employment_type=p.get("job_schedule_type", ""), posted_date=parse_date(p.get("posted_date")),
                                description=desc, ats="Amazon Jobs"))
            if len(data.get("jobs", [])) < 100:
                break
    return jobs


# ---------- generic: embedded JSON / JSON-LD / YC pages ----------
def _walk(o):
    if isinstance(o, dict):
        yield o
        for v in o.values():
            yield from _walk(v)
    elif isinstance(o, list):
        for v in o:
            yield from _walk(v)


def _embedded_json_blobs(page: str) -> Iterable:
    for m in re.finditer(r'data-page="([^"]+)"', page):                       # Inertia (YC)
        try:
            yield json.loads(html.unescape(m.group(1)))
        except ValueError:
            pass
    for m in re.finditer(r'<script[^>]*type="application/(?:ld\+)?json"[^>]*>(.*?)</script>', page, re.S | re.I):
        try:
            yield json.loads(m.group(1).strip())
        except ValueError:
            pass
    m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', page, re.S)
    if m:
        try:
            yield json.loads(m.group(1))
        except ValueError:
            pass


def _jsonld_location(jl) -> str:
    out = []
    for loc in jl if isinstance(jl, list) else [jl]:
        if isinstance(loc, dict):
            a = loc.get("address") or {}
            if isinstance(a, dict):
                out.append(", ".join(filter(None, [a.get("addressLocality"), a.get("addressRegion"), a.get("addressCountry") if isinstance(a.get("addressCountry"), str) else ""])))
    return "; ".join(filter(None, out))


def _jsonld_salary(bs) -> str:
    if not isinstance(bs, dict):
        return ""
    v = bs.get("value") or {}
    if isinstance(v, dict):
        lo, hi = v.get("minValue"), v.get("maxValue")
        unit = v.get("unitText", "")
        if lo or hi:
            return f"{bs.get('currency', '')} {lo or ''}–{hi or ''} {unit}".strip()
    return ""


def jobs_from_page(company: str, page: str, page_url: str, ats_label: str) -> list[Job]:
    jobs, seen = [], set()
    for blob in _embedded_json_blobs(page):
        for d in _walk(blob):
            # JSON-LD JobPosting
            if d.get("@type") == "JobPosting":
                url = d.get("url") or page_url
                if url in seen:
                    continue
                seen.add(url)
                jobs.append(Job(company=company, title=d.get("title", ""), url=url, apply_url=url,
                                job_id=str((d.get("identifier") or {}).get("value", "")) if isinstance(d.get("identifier"), dict) else "",
                                locations=_jsonld_location(d.get("jobLocation")) or ("Remote" if d.get("jobLocationType") else ""),
                                employment_type=str(d.get("employmentType", "")), posted_date=parse_date(d.get("datePosted")),
                                apply_by=str(parse_date(d.get("validThrough")) or ""), compensation=_jsonld_salary(d.get("baseSalary")),
                                description=html_to_text(d.get("description")), ats=ats_label))
                continue
            # generic embedded job objects (YC jobPostings, Next.js boards ...)
            title = d.get("title") or d.get("name")
            link = d.get("url") or d.get("applyUrl") or d.get("jobUrl") or d.get("absolute_url") or d.get("hostedUrl")
            if not (isinstance(title, str) and isinstance(link, str)):
                continue
            if not any(k in d for k in ("location", "locations", "salaryRange", "department", "team", "jobType", "type", "role", "createdAt", "postedAt")):
                continue
            link = urljoin(page_url, link)
            if link in seen or link.rstrip("/") == page_url.rstrip("/"):
                continue
            seen.add(link)
            loc = d.get("location") or d.get("locations") or ""
            if isinstance(loc, list):
                loc = ", ".join(x if isinstance(x, str) else (x.get("name", "") if isinstance(x, dict) else "") for x in loc)
            elif isinstance(loc, dict):
                loc = loc.get("name", "")
            visa = d.get("visa") or d.get("visaSponsorship") or ""
            jobs.append(Job(company=company, title=title, url=link, apply_url=urljoin(page_url, d.get("applyUrl") or link),
                            job_id=str(d.get("id", "")), department=str(d.get("department") or d.get("role") or ""),
                            locations=str(loc), employment_type=str(d.get("type") or d.get("jobType") or ""),
                            posted_date=parse_date(d.get("createdAt") or d.get("postedAt") or d.get("publishedAt") or d.get("lastActive")),
                            compensation=str(d.get("salaryRange") or d.get("salary") or ""),
                            sponsorship_structured=str(visa) if visa else "",
                            description=html_to_text(d.get("description") or d.get("descriptionHtml") or ""),
                            extra={"experience": d.get("minExperience") or d.get("experience") or "",
                                   "equity": d.get("equityRange") or ""},
                            ats=ats_label))
    for j in jobs:                                    # detail pages give description / JSON-LD
        if not j.description and j.url.startswith("http"):
            j.detail_fetcher = _generic_detail
    return jobs


def _generic_detail(jb: Job):
    if not robots_allows(jb.url):
        return
    page, final = get_text(jb.url)
    for blob in _embedded_json_blobs(page):
        for d in _walk(blob):
            if d.get("@type") == "JobPosting":
                jb.description = html_to_text(d.get("description"))
                jb.apply_by = jb.apply_by or str(parse_date(d.get("validThrough")) or "")
                jb.compensation = jb.compensation or _jsonld_salary(d.get("baseSalary"))
                jb.posted_date = jb.posted_date or parse_date(d.get("datePosted"))
                return
    jb.description = html_to_text(page)[:20000]


def fetch_generic(company, token, q: Query) -> list[Job]:
    url = token
    if not robots_allows(url):
        raise PermissionError("robots.txt disallows this careers page")
    page, final = get_text(url)
    return jobs_from_page(company, page, final, "YC" if "ycombinator.com" in url else "Careers page")


ADAPTERS = {
    "greenhouse": fetch_greenhouse, "lever": fetch_lever, "ashby": fetch_ashby, "workday": fetch_workday,
    "smartrecruiters": fetch_smartrecruiters, "workable": fetch_workable, "eightfold": fetch_eightfold,
    "amazon": fetch_amazon, "generic": fetch_generic,
}

# ----------------------------------------------------------------------------
# ATS resolution
# ----------------------------------------------------------------------------
LINK_PATTERNS = [
    ("greenhouse", re.compile(r"(?:boards|job-boards)(?:\.eu)?\.greenhouse\.io/(?:embed/job_board(?:/js)?\?for=)?([\w-]+)", re.I)),
    ("greenhouse", re.compile(r"boards-api\.greenhouse\.io/v1/boards/([\w-]+)", re.I)),
    ("lever", re.compile(r"jobs\.(?:eu\.)?lever\.co/([\w.-]+)", re.I)),
    ("ashby", re.compile(r"jobs\.ashbyhq\.com/([\w.%-]+)", re.I)),
    ("smartrecruiters", re.compile(r"(?:jobs|careers)\.smartrecruiters\.com/([\w-]+)", re.I)),
    ("workable", re.compile(r"apply\.workable\.com/([\w-]+)", re.I)),
]
BAD_TOKENS = {"embed", "api", "v1", "jobs", "job", "j", "careers", "search", "static", "assets", "js", "css", "boards"}
COMPANY_SUFFIX = re.compile(r"\b(inc|incorporated|corp|corporation|co|company|llc|ltd|plc|group|holdings|technologies|technology|labs|the)\b\.?", re.I)


def detect_from_url(url: str) -> tuple[str, str] | None:
    if not url:
        return None
    m = WD_RE.search(url)
    if m:
        return "workday", f"{m.group(1)}|{m.group(2)}|{m.group(3)}"
    m = re.search(r"https?://([\w-]+)\.eightfold\.ai", url)
    if m:
        return "eightfold", m.group(1)
    if "amazon.jobs" in url:
        return "amazon", "amazon"
    if "ycombinator.com/companies/" in url:
        return "generic", url
    for ats, pat in LINK_PATTERNS:
        m = pat.search(url)
        if m and m.group(1).lower() not in BAD_TOKENS:
            return ats, m.group(1)
    return None


def slug_guesses(company: str, url: str) -> list[str]:
    base = COMPANY_SUFFIX.sub("", company).strip()
    words = re.findall(r"[a-z0-9]+", base.lower())
    g = []
    if words:
        g += ["".join(words), "-".join(words), words[0]]
    host = urlparse(url).netloc.lower() if url else ""
    parts = [p for p in host.split(".") if p not in ("www", "careers", "jobs", "com", "io", "ai", "co", "org", "net", "us")]
    if parts:
        g.append(re.sub(r"careers?$|jobs$", "", parts[0]) or parts[0])
    out = []
    for s in g:
        if s and len(s) > 1 and s not in out:
            out.append(s)
    return out[:4]


def probe(ats: str, token: str) -> bool:
    try:
        if ats == "greenhouse":
            r = SESSION.get(f"https://boards-api.greenhouse.io/v1/boards/{token}/jobs", timeout=12)
            return r.ok and len(r.json().get("jobs", [])) > 0
        if ats == "lever":
            r = SESSION.get(f"https://api.lever.co/v0/postings/{token}", params={"mode": "json", "limit": 1}, timeout=12)
            return r.ok and isinstance(r.json(), list) and len(r.json()) > 0
        if ats == "ashby":
            r = SESSION.get(f"https://api.ashbyhq.com/posting-api/job-board/{token}", timeout=12)
            return r.ok and len(r.json().get("jobs", [])) > 0
        if ats == "smartrecruiters":
            r = SESSION.get(f"https://api.smartrecruiters.com/v1/companies/{token}/postings", params={"limit": 1}, timeout=12)
            return r.ok and r.json().get("totalFound", 0) > 0
    except (requests.RequestException, ValueError):
        return False
    return False


def eightfold_domain(sub: str, website: str) -> str:
    if website:
        host = urlparse(website if "//" in website else "https://" + website).netloc
        return re.sub(r"^www\.", "", host)
    return f"{sub}.com"


class Resolver:
    def __init__(self, cache_path: Path, refresh: bool):
        self.path = cache_path
        self.lock = threading.Lock()
        self.cache = {}
        if cache_path.exists() and not refresh:
            try:
                self.cache = json.loads(cache_path.read_text())
            except ValueError:
                pass

    def save(self):
        with self.lock:
            self.path.write_text(json.dumps(self.cache, indent=1, sort_keys=True))

    def resolve(self, row: dict) -> tuple[str, str, str]:
        """returns (ats, token, how)"""
        key = f"{row['company']}|{row['url']}"
        hit = self.cache.get(key)
        if hit and (hit["ats"] != "none" or (TODAY - dt.date.fromisoformat(hit["date"])).days < 7):
            return hit["ats"], hit["token"], "cache"
        ats, token, how = self._resolve(row)
        with self.lock:
            self.cache[key] = {"ats": ats, "token": token, "date": TODAY.isoformat()}
        return ats, token, how

    def _resolve(self, row):
        url, company, hint = row["url"], row["company"], (row.get("ats_hint") or "").lower()
        d = detect_from_url(url)
        if d:
            ats, tok = d
            if ats == "eightfold":
                tok = f"{tok}|{eightfold_domain(tok, row.get('website', ''))}"
            return ats, tok, "url"
        # 1) read the careers page and look for ATS links
        page_ok = False
        if url and robots_allows(url):
            try:
                page, final = get_text(url)
                page_ok = True
                for cand in [final] + re.findall(r"""https?://[^\s"'<>\\]+""", page):
                    d = detect_from_url(cand)
                    if d and d[0] != "generic":
                        ats, tok = d
                        if ats == "eightfold":
                            tok = f"{tok}|{eightfold_domain(tok, row.get('website', '') or url)}"
                        return ats, tok, "careers page link"
            except requests.RequestException:
                pass
        # 2) probe public ATS APIs with slug guesses (hinted platform first)
        order = ["greenhouse", "lever", "ashby", "smartrecruiters"]
        for name in order:
            if name in hint:
                order.remove(name); order.insert(0, name)
        for ats in order:
            for s in slug_guesses(company, url):
                if probe(ats, s):
                    return ats, s, "api probe"
        # 3) fall back to reading the careers page itself (JSON-LD / embedded JSON)
        if page_ok:
            return "generic", url, "careers page"
        return "none", "", "unresolved"


# ----------------------------------------------------------------------------
# Input files
# ----------------------------------------------------------------------------
COL_ALIASES = {
    "company": ["company_name", "company", "employer", "organization", "name"],
    "url": ["careers_page_url", "careers url", "career url", "careers_url", "jobs url", "url", "careers page", "careers link"],
    "ats_hint": ["ats_platform", "ats platform", "ats"],
    "flag": ["ai_agent_scraping_flag", "ai-agent scraping flag", "scraping flag", "scraping"],
    "industry": ["industry", "category"],
    "website": ["company_website", "website", "domain"],
    "hq": ["hq_location", "hq", "headquarters"],
}


def _pick(cols, aliases):
    low = {c.lower().strip(): c for c in cols}
    for a in aliases:
        if a in low:
            return low[a]
    for a in aliases:
        for lc, c in low.items():
            if a in lc:
                return c
    return None


def load_sources(paths: list[Path]) -> pd.DataFrame:
    frames = []
    for p in paths:
        sheets = {"csv": pd.read_csv(p)} if p.suffix.lower() == ".csv" else pd.read_excel(p, sheet_name=None)
        for sheet, df in sheets.items():
            cols = {k: _pick(df.columns, v) for k, v in COL_ALIASES.items()}
            if not cols["company"] or not cols["url"]:
                log.info("Skipping %s [%s]: no company/URL columns", p.name, sheet)
                continue
            out = pd.DataFrame({k: df[c] if c else "" for k, c in cols.items()})
            out["source_file"] = p.name if sheet == "csv" else f"{p.name} [{sheet}]"
            frames.append(out)
    if not frames:
        sys.exit("No usable source rows found (need company + careers URL columns).")
    df = pd.concat(frames, ignore_index=True).fillna("")
    df = df[df["url"].astype(str).str.startswith("http")]
    df["company"] = df["company"].astype(str).str.strip()
    df["_k"] = df["company"].str.lower()
    df = df.drop_duplicates("_k").drop(columns="_k")       # same company in both files -> keep first
    return df.reset_index(drop=True)


# ----------------------------------------------------------------------------
# Main pipeline
# ----------------------------------------------------------------------------
BLOCKED_FLAGS = ("restricted", "blocked")


def location_ok(job: Job, wanted: list[str]) -> bool:
    if not wanted:
        return True
    hay = f"{job.locations} {job.workplace_type}".lower()
    if not hay.strip():
        return True                                          # unknown location -> keep
    return any(w.lower() in hay for w in wanted)


def process_company(row: dict, q: Query, resolver: Resolver) -> tuple[list[dict], dict]:
    status = {"company": row["company"], "careers_url": row["url"], "source_file": row["source_file"],
              "ats": "", "how": "", "jobs_scanned": 0, "matches": 0, "status": "", "error": ""}
    try:
        ats, token, how = resolver.resolve(row)
        status.update(ats=ats, how=how)
        if ats == "none":
            status["status"] = "Could not read job board - check manually"
            return [], status
        jobs = ADAPTERS[ats](row["company"], token, q)
        status["jobs_scanned"] = len(jobs)
    except PermissionError as e:
        status.update(status="Skipped (robots.txt)", error=str(e)); return [], status
    except requests.HTTPError as e:
        status.update(status="HTTP error", error=str(e)[:200]); return [], status
    except Exception as e:
        status.update(status="Error", error=f"{type(e).__name__}: {e}"[:200]); return [], status

    results = []
    for j in jobs:
        tscore, matched_variant = q.best_title(j.title)
        kw_title = q.keyword_hits(j.title)
        if tscore < q.min_score - 15 and not (tscore >= q.min_score - 25 and kw_title):
            continue                                              # cheap title prefilter
        if q.max_age_days is not None and j.posted_date and (TODAY - j.posted_date).days > q.max_age_days:
            continue
        j.ensure_details()                                        # fetch description for candidates
        text = f"{j.title} {j.description}"
        kws = q.keyword_hits(text)
        kw_pct = len(kws) / len(q.keywords) if q.keywords else 0
        score = round(0.75 * tscore + 25 * kw_pct, 1) if q.keywords else tscore
        strong_kw = q.keywords and len(kws) >= max(1, -(-len(q.keywords) // 2))
        if not (tscore >= q.min_score or (tscore >= q.min_score - 15 and strong_kw)):
            continue
        if not location_ok(j, q.locations):
            continue
        if q.max_age_days is not None and j.posted_date and (TODAY - j.posted_date).days > q.max_age_days:
            continue
        sponsor, evidence = detect_sponsorship(j.description, j.sponsorship_structured)
        if q.sponsor_only and sponsor == "No":
            continue
        comp = j.compensation or find_compensation(j.description)
        results.append({
            "match_score": score,
            "title_match": tscore,
            "matched_as": matched_variant,
            "company": j.company,
            "role_title": j.title,
            "department": j.department,
            "team": j.team,
            "locations": j.locations,
            "workplace_type": j.workplace_type or workplace_from(j.description, j.locations),
            "employment_type": j.employment_type,
            "posted_date": j.posted_date.isoformat() if j.posted_date else "",
            "days_since_posted": (TODAY - j.posted_date).days if j.posted_date else "",
            "apply_by": j.apply_by or find_apply_by(j.description),
            "compensation": comp,
            "sponsorship": sponsor,
            "sponsorship_evidence": evidence,
            "clearance_required": "Yes" if CLEARANCE_RE.search(j.description or "") else "",
            "keywords_matched": ", ".join(kws),
            "keywords_missing": ", ".join(k for k in q.keywords if k not in kws),
            "job_id": j.job_id,
            "job_url": j.url,
            "apply_url": j.apply_url or j.url,
            "ats": j.ats,
            "industry": row.get("industry", ""),
            "careers_page": row["url"],
            "source_file": row["source_file"],
            "other_details": "; ".join(f"{k}: {v}" for k, v in j.extra.items() if v),
            "description_snippet": (j.description or "")[:600],
        })
    status["matches"] = len(results)
    status["status"] = "OK"
    return results, status


def write_outputs(rows: list[dict], statuses: list[dict], q: Query, outdir: Path) -> Path:
    outdir.mkdir(parents=True, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M")
    slug = re.sub(r"[^a-z0-9]+", "_", q.role.lower()).strip("_")
    xlsx, csv = outdir / f"jobs_{slug}_{stamp}.xlsx", outdir / f"jobs_{slug}_{stamp}.csv"
    jobs = pd.DataFrame(rows)
    if not jobs.empty:
        jobs = jobs.drop_duplicates(subset=["company", "role_title", "job_url"])
        jobs = jobs.sort_values(["match_score", "posted_date"], ascending=[False, False])
    src = pd.DataFrame(statuses).sort_values(["status", "matches"], ascending=[True, False])
    params = pd.DataFrame({"setting": ["role", "keywords", "similar titles", "min score", "locations",
                                       "max age days", "sponsor only", "run at"],
                           "value": [q.role, ", ".join(q.keywords), ", ".join(q.similar), q.min_score,
                                     ", ".join(q.locations), q.max_age_days, q.sponsor_only, dt.datetime.now().isoformat(timespec="minutes")]})
    jobs.to_csv(csv, index=False)
    with pd.ExcelWriter(xlsx, engine="openpyxl") as xw:
        (jobs if not jobs.empty else pd.DataFrame(columns=["match_score", "company", "role_title"])).to_excel(xw, sheet_name="Jobs", index=False)
        src.to_excel(xw, sheet_name="Sources", index=False)
        params.to_excel(xw, sheet_name="Search", index=False)
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
        for name in ("Jobs", "Sources", "Search"):
            ws = xw.sheets[name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1F4E78")
            for i, col in enumerate(ws.columns, 1):
                width = max(len(str(c.value or "")) for c in list(col)[:200])
                ws.column_dimensions[get_column_letter(i)].width = min(max(10, width + 2), 60)
            headers = [c.value for c in ws[1]]
            for link_col in ("job_url", "apply_url", "careers_page", "careers_url"):
                if link_col in headers:
                    ci = headers.index(link_col) + 1
                    for r in range(2, ws.max_row + 1):
                        cell = ws.cell(r, ci)
                        if cell.value and str(cell.value).startswith("http"):
                            cell.hyperlink = str(cell.value)
                            cell.font = Font(color="0563C1", underline="single")
            if "sponsorship" in headers:
                ci = headers.index("sponsorship") + 1
                colors = {"Yes": "C6EFCE", "No": "FFC7CE", "Unclear": "FFEB9C"}
                for r in range(2, ws.max_row + 1):
                    v = ws.cell(r, ci).value
                    if v in colors:
                        ws.cell(r, ci).fill = PatternFill("solid", fgColor=colors[v])
            if "description_snippet" in headers:
                ws.column_dimensions[get_column_letter(headers.index("description_snippet") + 1)].width = 80
                for r in range(2, ws.max_row + 1):
                    ws.cell(r, headers.index("description_snippet") + 1).alignment = Alignment(wrap_text=False)
    return xlsx


def split_list(s: str | None) -> list[str]:
    return [x.strip() for x in re.split(r"[,;|]", s or "") if x.strip()]


def main(argv=None):
    ap = argparse.ArgumentParser(description="Find matching jobs across the careers sites in your CSV/Excel lists.")
    ap.add_argument("-r", "--role", help='Role name, e.g. "Data Engineer"')
    ap.add_argument("-k", "--keywords", help='Comma-separated keywords, e.g. "spark, airflow, azure"')
    ap.add_argument("-s", "--similar", help="Extra similar titles to include (comma-separated). Built-ins are added automatically.")
    ap.add_argument("--no-similar", action="store_true", help="Only match the exact role (no similar titles)")
    ap.add_argument("--sources", nargs="*", help="CSV/XLSX files (default: every .csv/.xlsx in ./CSV)")
    ap.add_argument("--companies", help="Only these companies (comma-separated, case-insensitive substring)")
    ap.add_argument("--locations", help='Keep jobs whose location contains any of these, e.g. "AZ,Arizona,Remote,United States"')
    ap.add_argument("--max-age-days", type=int, help="Only jobs posted within N days")
    ap.add_argument("--min-score", type=float, default=70, help="Title match threshold 0-100 (default 70; lower = broader)")
    ap.add_argument("--sponsor-only", action="store_true", help="Drop jobs that explicitly say no visa sponsorship")
    ap.add_argument("--include-restricted", action="store_true", help="Also scan companies flagged Restricted/Blocked in your sheet")
    ap.add_argument("--workers", type=int, default=8, help="Parallel companies (default 8)")
    ap.add_argument("--limit", type=int, help="Only process the first N companies (testing)")
    ap.add_argument("--refresh-cache", action="store_true", help="Re-detect every company's job board")
    ap.add_argument("--out", default=str(HERE / "output"), help="Output folder (default ./output)")
    ap.add_argument("-v", "--verbose", action="store_true")
    a = ap.parse_args(argv)

    logging.basicConfig(level=logging.DEBUG if a.verbose else logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
                        datefmt="%H:%M:%S")
    for noisy in ("urllib3", "charset_normalizer"):
        logging.getLogger(noisy).setLevel(logging.WARNING)

    role = a.role or input("Role name (e.g. Data Engineer): ").strip()
    if not role:
        sys.exit("A role name is required.")
    keywords = split_list(a.keywords if a.keywords is not None else input("Keywords (comma-separated, optional): "))
    similar = [] if a.no_similar else split_list(a.similar)
    if not a.no_similar:
        for base, sims in SIMILAR_TITLES.items():
            if title_score(role, base) >= 90 or title_score(base, role) >= 90:
                similar += [s for s in sims if s.lower() != role.lower()]
    q = Query(role=role, keywords=keywords, similar=list(dict.fromkeys(similar)), min_score=a.min_score,
              locations=split_list(a.locations), max_age_days=a.max_age_days, sponsor_only=a.sponsor_only)

    src_paths = [Path(p) for p in a.sources] if a.sources else sorted(
        [p for p in (HERE / "CSV").glob("*") if p.suffix.lower() in (".csv", ".xlsx", ".xls") and not p.name.startswith("~$")])
    if not src_paths:
        sys.exit("No source files. Put CSV/XLSX files in ./CSV or pass --sources.")
    df = load_sources(src_paths)
    if a.companies:
        wanted = [c.lower() for c in split_list(a.companies)]
        df = df[df["company"].str.lower().apply(lambda c: any(w in c for w in wanted))]

    statuses, rows = [], []
    if not a.include_restricted:
        mask = df["flag"].astype(str).str.lower().apply(lambda f: any(b in f for b in BLOCKED_FLAGS))
        for _, r in df[mask].iterrows():
            statuses.append({"company": r["company"], "careers_url": r["url"], "source_file": r["source_file"], "ats": "",
                             "how": "", "jobs_scanned": 0, "matches": 0,
                             "status": f"Skipped (flag: {r['flag']})", "error": "use --include-restricted to scan"})
        df = df[~mask]
    if a.limit:
        df = df.head(a.limit)

    log.info("Role: %s | similar: %s | keywords: %s", role, ", ".join(q.similar) or "-", ", ".join(keywords) or "-")
    log.info("Scanning %d companies from %s", len(df), ", ".join(p.name for p in src_paths))

    resolver = Resolver(HERE / ".ats_cache.json", a.refresh_cache)
    t0 = time.time()
    with cf.ThreadPoolExecutor(max_workers=a.workers) as ex:
        futs = {ex.submit(process_company, r, q, resolver): r["company"] for r in df.to_dict("records")}
        for i, f in enumerate(cf.as_completed(futs), 1):
            res, st = f.result()
            rows += res
            statuses.append(st)
            log.info("[%d/%d] %-30s %-15s scanned=%-4s matches=%-3s %s", i, len(futs), st["company"][:30],
                     st["ats"] or "-", st["jobs_scanned"], st["matches"], "" if st["status"] == "OK" else st["status"])
            if i % 25 == 0:
                resolver.save()
    resolver.save()

    out = write_outputs(rows, statuses, q, Path(a.out))
    ok = sum(s["status"] == "OK" for s in statuses)
    print(f"\nDone in {time.time() - t0:.0f}s. {len(rows)} matching jobs from {ok}/{len(statuses)} companies read.")
    print(f"Excel: {out}\nCSV:   {out.with_suffix('.csv')}")
    print("See the 'Sources' sheet for companies that need a manual check.")


if __name__ == "__main__":
    main()
