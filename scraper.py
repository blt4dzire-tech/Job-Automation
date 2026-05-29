"""
Stage 1 — Job Discovery Scraper
Uses python-jobspy (free, open source) to pull from Indeed.de + LinkedIn
Targets Germany only, saves to SQLite, deduplicates automatically
"""

import sqlite3
import time
import random
import logging
from datetime import datetime, date
from pathlib import Path

import pandas as pd
from jobspy import scrape_jobs

# ── Logging setup ────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    handlers=[
        logging.FileHandler("scraper.log"),
        logging.StreamHandler()
    ]
)
log = logging.getLogger(__name__)

# ── Config — edit these to match your target roles ───────────────
SEARCH_QUERIES = [
    "Portfolio Manager IT",
    "IT Governance Manager",
    "Program Manager IT",
    "Lean Portfolio Management",
    "SAFe Portfolio Manager",
    "IT Innovation Manager",
    "Projektportfolio Manager",          # German variant
    "IT Portfoliomanager",               # German variant
]

LOCATIONS = [
    "Frankfurt am Main",
    "Frankfurt",
    "Dusseldorf",
    "Duisburg",
    "Cologne",
    "Remote Germany",
]

DB_PATH = "applications.db"
RESULTS_PER_QUERY = 50   # max per search
HOURS_OLD = 48            # only jobs posted in last 48h


# ── Database setup ───────────────────────────────────────────────
def init_db():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS jobs (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            job_id        TEXT UNIQUE,          -- dedup key (url hash)
            title         TEXT,
            company       TEXT,
            location      TEXT,
            site          TEXT,
            job_url       TEXT,
            description   TEXT,
            is_remote     INTEGER,
            date_posted   TEXT,
            date_scraped  TEXT,
            score         INTEGER DEFAULT 0,
            status        TEXT DEFAULT 'new'    -- new / reviewed / applied / rejected
        )
    """)
    conn.commit()
    conn.close()
    log.info("Database initialised: %s", DB_PATH)


# ── Scraping ─────────────────────────────────────────────────────
def scrape_query(query: str, location: str) -> pd.DataFrame:
    """Run one search query against Indeed.de + LinkedIn."""
    log.info("Scraping: '%s' in '%s'", query, location)
    try:
        jobs = scrape_jobs(
            site_name=["indeed", "linkedin"],
            search_term=query,
            location=location,
            results_wanted=RESULTS_PER_QUERY,
            hours_old=HOURS_OLD,
            country_indeed="Germany",           # targets de.indeed.com
            linkedin_fetch_description=True,     # gets full JD text
            verbose=0,
        )
        log.info("  → %d jobs found", len(jobs))
        return jobs
    except Exception as e:
        log.warning("  Failed (%s): %s", query, e)
        return pd.DataFrame()


# ── Filtering (Stage 2 baked in) ─────────────────────────────────
MUST_INCLUDE = [
    "portfolio", "governance", "programm", "program",
    "lean", "safe", "agile", "innovation", "transformation",
    "pmo", "projektportfolio", "portfoliomanag",
]

BLACKLIST = [
    "praktikum", "werkstudent", "ausbildung",   # internships / students
    "junior", "trainee",
    "verkauf", "vertrieb", "sales",              # sales roles
    "pflege", "krankenpflege",                   # nursing (common noise)
]

def score_job(row) -> int:
    """Return relevance score. Negative = filtered out."""
    text = " ".join([
        str(row.get("title", "")),
        str(row.get("description", "")),
    ]).lower()

    # Hard blacklist
    if any(b in text for b in BLACKLIST):
        return -1

    # Score on must-include keywords
    score = sum(2 for k in MUST_INCLUDE if k in text)

    # Bonus: remote
    if row.get("is_remote"):
        score += 3

    # Bonus: has salary info
    if pd.notna(row.get("min_amount")) and row.get("min_amount", 0) > 0:
        score += 2

    return score


def filter_jobs(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    df = df.copy()
    df["score"] = df.apply(score_job, axis=1)
    before = len(df)
    df = df[df["score"] >= 2]            # keep only relevant jobs
    log.info("  Filtered: %d → %d jobs (score ≥ 2)", before, len(df))
    return df


# ── Save to DB (with dedup) ───────────────────────────────────────
def save_jobs(df: pd.DataFrame) -> int:
    """Insert new jobs. Skip duplicates by job_url. Returns count inserted."""
    if df.empty:
        return 0

    conn = sqlite3.connect(DB_PATH)
    inserted = 0
    today = date.today().isoformat()

    for _, row in df.iterrows():
        job_url = str(row.get("job_url", ""))
        if not job_url:
            continue

        try:
            conn.execute("""
                INSERT OR IGNORE INTO jobs
                    (job_id, title, company, location, site,
                     job_url, description, is_remote,
                     date_posted, date_scraped, score)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                job_url,                                         # job_id = url
                str(row.get("title", ""))[:200],
                str(row.get("company", ""))[:200],
                str(row.get("location", ""))[:200],
                str(row.get("site", "")),
                job_url,
                str(row.get("description", ""))[:8000],          # cap at 8k chars
                1 if row.get("is_remote") else 0,
                str(row.get("date_posted", "")),
                today,
                int(row.get("score", 0)),
            ))
            if conn.execute("SELECT changes()").fetchone()[0] > 0:
                inserted += 1
        except Exception as e:
            log.debug("Row insert error: %s", e)

    conn.commit()
    conn.close()
    return inserted


# ── Main run ─────────────────────────────────────────────────────
def run_scraper():
    log.info("=" * 50)
    log.info("Scraper started: %s", datetime.now().strftime("%Y-%m-%d %H:%M"))
    init_db()

    total_new = 0

    for query in SEARCH_QUERIES:
        for location in LOCATIONS:
            raw = scrape_query(query, location)
            filtered = filter_jobs(raw)
            new = save_jobs(filtered)
            total_new += new
            log.info("  Saved %d new jobs (total new this run: %d)", new, total_new)

            # Polite delay — avoid rate limiting (429 errors)
            delay = random.uniform(8, 15)
            log.info("  Waiting %.1fs before next query...", delay)
            time.sleep(delay)

    log.info("Run complete. New jobs added: %d", total_new)
    log.info("=" * 50)
    return total_new


# ── Quick dashboard ───────────────────────────────────────────────
def show_dashboard():
    conn = sqlite3.connect(DB_PATH)
    df = pd.read_sql("""
        SELECT title, company, location, site, score, status, date_scraped
        FROM jobs
        WHERE status = 'new'
        ORDER BY score DESC, date_scraped DESC
        LIMIT 30
    """, conn)
    conn.close()

    if df.empty:
        print("No new jobs yet. Run the scraper first.")
        return

    pd.set_option("display.max_columns", None)
    pd.set_option("display.max_colwidth", 40)
    pd.set_option("display.width", 160)
    print(f"\n{'='*80}")
    print(f"  TOP NEW JOBS (sorted by relevance score)")
    print(f"{'='*80}")
    print(df.to_string(index=False))

    # Summary stats
    conn = sqlite3.connect(DB_PATH)
    stats = pd.read_sql("""
        SELECT status, COUNT(*) as count FROM jobs GROUP BY status
    """, conn)
    conn.close()
    print(f"\n--- Status summary ---")
    print(stats.to_string(index=False))


if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1 and sys.argv[1] == "dashboard":
        show_dashboard()
    else:
        run_scraper()
        show_dashboard()
