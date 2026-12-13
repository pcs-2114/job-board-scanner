"""Offline end-to-end tests: the job boards are mocked, so no network is needed."""
import datetime as dt
import sys
from pathlib import Path

import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import job_finder as jf  # noqa: E402

TODAY = dt.date.today().isoformat()

GREENHOUSE = {"jobs": [
    {"id": 1, "title": "Senior Data Engineer", "absolute_url": "https://boards.greenhouse.io/acme/jobs/1",
     "location": {"name": "Phoenix, AZ"}, "first_published": TODAY, "departments": [{"name": "Data"}],
     "content": "&lt;p&gt;Build pipelines with Spark and Airflow on Azure. Salary $140,000 - $170,000. "
                "We will sponsor H-1B visas.&lt;/p&gt;"},
    {"id": 2, "title": "Account Executive", "absolute_url": "https://boards.greenhouse.io/acme/jobs/2",
     "location": {"name": "Remote"}, "first_published": TODAY, "content": "Sell things."},
]}

LEVER = [
    {"id": "abc", "text": "Data Engineer II", "hostedUrl": "https://jobs.lever.co/globex/abc",
     "applyUrl": "https://jobs.lever.co/globex/abc/apply", "createdAt": 1767225600000,
     "categories": {"location": "Remote - United States", "department": "Engineering", "commitment": "Full-time"},
     "descriptionPlain": "Python, SQL and Spark. Unable to sponsor visas for this role.", "workplaceType": "remote"},
]


def fake_get_json(url, **kw):
    if "greenhouse.io" in url:
        return GREENHOUSE
    if "lever.co" in url:
        return LEVER
    raise AssertionError(f"unexpected URL {url}")


@pytest.fixture(autouse=True)
def offline(monkeypatch, tmp_path):
    monkeypatch.setattr(jf, "get_json", fake_get_json)
    monkeypatch.setattr(jf, "HERE", tmp_path)          # keep the ATS cache out of the repo


@pytest.fixture
def sources(tmp_path):
    p = tmp_path / "companies.csv"
    pd.DataFrame([
        {"company_name": "Acme", "careers_page_url": "https://boards.greenhouse.io/acme", "ai_agent_scraping_flag": "Allowed"},
        {"company_name": "Globex", "careers_page_url": "https://jobs.lever.co/globex", "ai_agent_scraping_flag": "Allowed"},
        {"company_name": "Initech", "careers_page_url": "https://initech.example/careers", "ai_agent_scraping_flag": "Restricted"},
    ]).to_csv(p, index=False)
    return p


def test_detect_ats_from_url():
    assert jf.detect_from_url("https://boards.greenhouse.io/acme") == ("greenhouse", "acme")
    assert jf.detect_from_url("https://jobs.lever.co/globex") == ("lever", "globex")
    assert jf.detect_from_url("https://example.com") is None


def test_title_matching_ranks_relevant_titles():
    q = jf.Query(role="Data Engineer", keywords=["spark"], similar=[])
    assert q.best_title("Senior Data Engineer")[0] >= 70
    assert q.best_title("Account Executive")[0] < 50


def test_sponsorship_detection():
    assert jf.detect_sponsorship("We will sponsor H-1B visas.")[0] == "Yes"
    assert jf.detect_sponsorship("Unable to sponsor visas for this role.")[0] == "No"


def test_end_to_end_writes_excel_and_csv(sources, tmp_path):
    out = tmp_path / "out"
    jf.main(["-r", "Data Engineer", "-k", "spark,airflow,python", "--sources", str(sources),
             "--out", str(out), "--workers", "2"])
    csvs = list(out.glob("*.csv"))
    xlsx = list(out.glob("*.xlsx"))
    assert csvs and xlsx
    df = pd.read_csv(csvs[0])
    assert set(df["company"]) == {"Acme", "Globex"}
    assert "Account Executive" not in set(df["role_title"])
    acme = df[df["company"] == "Acme"].iloc[0]
    assert acme["sponsorship"] == "Yes"
    assert "spark" in acme["keywords_matched"]
    sheets = pd.read_excel(xlsx[0], sheet_name=None)
    status = pd.concat(sheets.values()).astype(str).to_string()
    assert "Initech" in status          # restricted company is reported, not scanned


def test_sponsor_only_drops_no_sponsorship_jobs(sources, tmp_path):
    out = tmp_path / "out"
    jf.main(["-r", "Data Engineer", "-k", "spark", "--sources", str(sources), "--out", str(out), "--sponsor-only"])
    df = pd.read_csv(next(out.glob("*.csv")))
    assert "Globex" not in set(df["company"])
