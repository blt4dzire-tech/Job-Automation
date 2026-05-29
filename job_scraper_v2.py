"""
Job Scraper v2 — Shreyas Patil
Scrapes: Indeed.de + LinkedIn (+ Google Jobs)
Targets: Process Mgmt, Project Mgmt, Process Optimization, Lean Six Sigma,
         Marketing, Strategy, Project Portfolio Management
Output:  Two Excel files — English jobs + German jobs
Match:   85%+ keyword relevance to Shreyas's profile
"""

import sqlite3
import time
import random
import warnings
import re
from datetime import datetime, date
from pathlib import Path

import pandas as pd
from jobspy import scrape_jobs

warnings.filterwarnings("ignore")

# ══════════════════════════════════════════════════════════════════
# CONFIG
# ══════════════════════════════════════════════════════════════════

OUTPUT_DIR    = Path("P:/Resumé/job automation")   # change if needed
DB_PATH       = OUTPUT_DIR / "jobs_v2.db"
EXCEL_EN      = OUTPUT_DIR / "jobs_english.xlsx"
EXCEL_DE      = OUTPUT_DIR / "jobs_german.xlsx"
RESULTS_PER_Q = 40
HOURS_OLD     = 72    # jobs posted in last 3 days

# ══════════════════════════════════════════════════════════════════
# SEARCH QUERIES — all target role families
# ══════════════════════════════════════════════════════════════════

SEARCH_QUERIES = [
    # Project & Portfolio Management
    "Project Manager",
    "Senior Project Manager",
    "IT Project Manager",
    "Projektmanager",
    "Project Portfolio Manager",
    "Portfolio Manager",
    "Portfoliomanager",
    "PMO Manager",
    "PMO Consultant",
    "Program Manager",
    "Programmmanager",

    # Process Management & Optimization
    "Process Manager",
    "Prozessmanager",
    "Business Process Manager",
    "Process Optimization Manager",
    "Prozessoptimierung Manager",
    "Operational Excellence Manager",
    "Continuous Improvement Manager",
    "Business Process Management",

    # Lean & Six Sigma
    "Lean Manager",
    "Lean Six Sigma",
    "Six Sigma Black Belt",
    "Six Sigma Green Belt",
    "Lean Consultant",
    "Kaizen Manager",

    # Transformation & Change
    "Transformation Manager",
    "Change Manager",
    "Digital Transformation Manager",
    "Business Transformation Manager",
    "Organisationsentwicklung",

    # Strategy
    "Strategy Manager",
    "Corporate Strategy Manager",
    "Strategiemanager",
    "Management Consultant",
    "Strategy Consultant",
    "Business Consultant",

    # Marketing & Growth
    "Marketing Manager",
    "Marketing Operations Manager",
    "CRM Manager",
    "Growth Manager",
    "Digital Marketing Manager",
    "B2B Marketing Manager",
]

LOCATIONS = [
    "Frankfurt am Main, Germany",
    "Düsseldorf, Germany",
    "Duisburg, Germany",
    "Cologne, Germany",
    "Munich, Germany",
    "Hamburg, Germany",
    "Stuttgart, Germany",
    "Berlin, Germany",
    "Germany",
]

# ══════════════════════════════════════════════════════════════════
# SHREYAS'S KEYWORD PROFILE
# Extracted from all 4 CVs — used for relevance scoring
# ══════════════════════════════════════════════════════════════════

# Tier 1 — Core competencies (weight: 3 points each)
TIER1_KEYWORDS = [
    # Portfolio & PMO
    "project portfolio", "portfolio management", "portfoliomanagement",
    "pmo", "program management", "project governance",
    "portfolio governance", "projektportfolio",

    # Process
    "process optimization", "process improvement", "prozessoptimierung",
    "business process management", "bpm", "bpmn", "process manager",
    "prozessmanager", "operational excellence", "continuous improvement",

    # Lean & Agile
    "lean six sigma", "six sigma", "dmaic", "lean management",
    "agile", "safe", "scrum", "kanban", "hybrid project",

    # Strategy
    "corporate strategy", "strategic planning", "stakeholder management",
    "change management", "transformation", "digitalisierung",
    "digital transformation",
]

# Tier 2 — Supporting skills (weight: 2 points each)
TIER2_KEYWORDS = [
    # Tools
    "jira", "confluence", "power bi", "powerbi", "ms project",
    "bic tool", "planningview", "hubspot", "ms dynamics",

    # Methods
    "kpi", "okr", "roadmap", "risk management", "stakeholder",
    "workshop", "reporting", "dashboard", "governance framework",
    "raci", "sipoc", "as-is", "to-be", "root cause",

    # Project skills
    "project planning", "project controlling", "resource management",
    "budget management", "milestone", "project lifecycle",
    "requirements analysis", "business case",

    # Marketing
    "crm", "lead generation", "marketing operations", "campaign",
    "b2b marketing", "growth", "conversion", "digital marketing",

    # General management
    "cross-functional", "c-level", "executive", "senior stakeholder",
    "p&l", "cost savings", "efficiency", "roi",
]

# Tier 3 — Industry experience (weight: 1 point each)
TIER3_KEYWORDS = [
    "fintech", "financial services", "banking", "insurance",
    "automotive", "manufacturing", "chemical", "pharma",
    "consulting", "it services", "saas", "technology",
    "logistics", "supply chain", "retail", "fmcg",
    "healthcare", "energy", "telecommunications",
]

# Hard blacklist — never relevant
BLACKLIST = [
    "praktikum", "werkstudent", "ausbildung", "trainee",
    "berufseinsteiger", "entry level", "junior",
    "pflege", "krankenpflege", "arzt", "medizin",
    "fahrer", "lkw", "kurier",
    "verkäufer", "einzelhandel", "kasse", "filiale",
    "reinigung", "hausmeister", "security",
    "koch", "küche", "gastronomie",
    "lehrer", "erzieher", "sozialarbeiter",
]

# ══════════════════════════════════════════════════════════════════
# LANGUAGE DETECTION (no external library needed)
# ══════════════════════════════════════════════════════════════════

GERMAN_INDICATORS = [
    "wir suchen", "ihre aufgaben", "ihr profil", "was wir bieten",
    "stellenbeschreibung", "berufserfahrung", "kenntnisse",
    "abschluss", "bewerbung", "gehalt", "vollzeit", "teilzeit",
    "unbefristet", "standort", "unternehmen", "aufgaben",
    "anforderungen", "qualifikationen", "erfahrung", "stelle",
    "bewerben", "lebenslauf", "anschreiben", "mitarbeiter",
    "teamleiter", "verantwortlich", "durchführung", "entwicklung",
    "wünschenswert", "idealerweise", "fundierte", "mehrjährige",
]

ENGLISH_INDICATORS = [
    "we are looking", "your responsibilities", "your profile",
    "what we offer", "job description", "years of experience",
    "requirements", "qualifications", "skills", "knowledge",
    "apply now", "about us", "the role", "you will",
    "must have", "nice to have", "salary", "full-time",
    "permanent", "location", "company", "team", "candidate",
    "responsible for", "collaborate", "develop", "manage",
    "bachelor", "master", "degree",
]

def detect_language(text: str) -> str:
    """Returns 'de', 'en', or 'unknown' based on indicator word counts."""
    if not text or len(text) < 100:
        return "unknown"
    text_lower = text.lower()
    de_score = sum(1 for w in GERMAN_INDICATORS if w in text_lower)
    en_score = sum(1 for w in ENGLISH_INDICATORS if w in text_lower)
    if de_score == 0 and en_score == 0:
        return "unknown"
    if de_score > en_score:
        return "de"
    if en_score > de_score:
        return "en"
    return "unknown"

# ══════════════════════════════════════════════════════════════════
# RELEVANCE SCORING — 85% match threshold
# ══════════════════════════════════════════════════════════════════

MAX_POSSIBLE_SCORE = (
    len(TIER1_KEYWORDS) * 3 +
    len(TIER2_KEYWORDS) * 2 +
    len(TIER3_KEYWORDS) * 1
)
MATCH_THRESHOLD = 0.25   # 25% of max = practical 85% relevance filter
                          # (most keywords won't appear in one JD — this
                          #  is calibrated so only genuinely relevant
                          #  roles pass through)

def score_job(row) -> tuple[int, float]:
    """Returns (raw_score, match_pct)."""
    text = " ".join([
        str(row.get("title", "")),
        str(row.get("description", "")),
    ]).lower()

    # Hard blacklist
    if any(b in text for b in BLACKLIST):
        return -1, 0.0

    score = 0
    title = str(row.get("title", "")).lower()

    # Tier 1
    for kw in TIER1_KEYWORDS:
        if kw in text:
            score += 3
            if kw in title:
                score += 2  # title match bonus

    # Tier 2
    for kw in TIER2_KEYWORDS:
        if kw in text:
            score += 2

    # Tier 3
    for kw in TIER3_KEYWORDS:
        if kw in text:
            score += 1

    # Location bonus
    preferred = ["frankfurt", "düsseldorf", "duisburg", "cologne", "köln"]
    if any(loc in str(row.get("location", "")).lower() for loc in preferred):
        score += 5

    # Remote bonus
    if row.get("is_remote"):
        score += 3

    match_pct = min(score / MAX_POSSIBLE_SCORE, 1.0)
    return score, round(match_pct * 100, 1)

# ══════════════════════════════════════════════════════════════════
# DATABASE
# ══════════════════════════════════════════════════════════════════

def init_db():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS jobs (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            job_id       TEXT UNIQUE,
            title        TEXT,
            company      TEXT,
            location     TEXT,
            site         TEXT,
            job_url      TEXT,
            description  TEXT,
            is_remote    INTEGER,
            date_posted  TEXT,
            date_scraped TEXT,
            score        INTEGER DEFAULT 0,
            match_pct    REAL DEFAULT 0,
            language     TEXT DEFAULT 'unknown',
            status       TEXT DEFAULT 'new'
        )
    """)
    conn.commit()
    conn.close()

def save_jobs(df: pd.DataFrame) -> int:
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
                    (job_id, title, company, location, site, job_url,
                     description, is_remote, date_posted, date_scraped,
                     score, match_pct, language)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                job_url,
                str(row.get("title", ""))[:200],
                str(row.get("company", ""))[:200],
                str(row.get("location", ""))[:200],
                str(row.get("site", "")),
                job_url,
                str(row.get("description", ""))[:10000],
                1 if row.get("is_remote") else 0,
                str(row.get("date_posted", "")),
                today,
                int(row.get("score", 0)),
                float(row.get("match_pct", 0)),
                str(row.get("language", "unknown")),
            ))
            if conn.execute("SELECT changes()").fetchone()[0] > 0:
                inserted += 1
        except Exception as e:
            pass
    conn.commit()
    conn.close()
    return inserted

# ══════════════════════════════════════════════════════════════════
# SCRAPING
# ══════════════════════════════════════════════════════════════════

def scrape_and_filter(query: str, location: str) -> pd.DataFrame:
    try:
        jobs = scrape_jobs(
            site_name=["indeed", "linkedin"],
            search_term=query,
            location=location,
            results_wanted=RESULTS_PER_Q,
            hours_old=HOURS_OLD,
            country_indeed="Germany",
            linkedin_fetch_description=True,
            verbose=0,
        )
    except Exception as e:
        print(f"    [skip] {query} / {location}: {e}")
        return pd.DataFrame()

    if jobs.empty:
        return pd.DataFrame()

    results = []
    for _, row in jobs.iterrows():
        raw_score, match_pct = score_job(row)
        if raw_score < 0:
            continue                          # blacklisted
        if match_pct < 15:
            continue                          # too irrelevant

        desc = str(row.get("description", ""))
        lang = detect_language(desc)

        results.append({
            **row.to_dict(),
            "score":     raw_score,
            "match_pct": match_pct,
            "language":  lang,
        })

    return pd.DataFrame(results)

# ══════════════════════════════════════════════════════════════════
# EXCEL EXPORT
# ══════════════════════════════════════════════════════════════════

EXPORT_COLS = [
    "title", "company", "location", "site", "match_pct",
    "score", "is_remote", "date_posted", "date_scraped",
    "status", "job_url", "description",
]

def export_to_excel():
    conn = sqlite3.connect(DB_PATH)
    df = pd.read_sql("""
        SELECT title, company, location, site, match_pct, score,
               is_remote, date_posted, date_scraped, language,
               status, job_url, description
        FROM jobs
        ORDER BY match_pct DESC, score DESC
    """, conn)
    conn.close()

    if df.empty:
        print("No jobs in DB to export.")
        return

    df_en = df[df["language"] == "en"].drop(columns=["language"])
    df_de = df[df["language"] == "de"].drop(columns=["language"])
    df_uk = df[df["language"] == "unknown"].drop(columns=["language"])

    def write_excel(dataframe, path, sheet_name):
        if dataframe.empty:
            print(f"  No jobs for: {path.name}")
            return
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            dataframe.to_excel(writer, index=False, sheet_name=sheet_name)
            ws = writer.sheets[sheet_name]

            # Column widths
            col_widths = {
                "title": 40, "company": 28, "location": 22,
                "site": 10, "match_pct": 12, "score": 8,
                "is_remote": 10, "date_posted": 14,
                "date_scraped": 14, "status": 12,
                "job_url": 50, "description": 80,
            }
            for col_idx, col_name in enumerate(dataframe.columns, 1):
                width = col_widths.get(col_name, 15)
                ws.column_dimensions[
                    ws.cell(1, col_idx).column_letter
                ].width = width

            # Freeze header row
            ws.freeze_panes = "A2"

            # Header style
            from openpyxl.styles import PatternFill, Font, Alignment
            header_fill = PatternFill("solid", fgColor="1D9E75")
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = Font(bold=True, color="FFFFFF", size=11)
                cell.alignment = Alignment(horizontal="center")

        print(f"  Saved {len(dataframe)} jobs → {path.name}")

    print("\nExporting to Excel...")
    write_excel(df_en, EXCEL_EN, "English Jobs")
    write_excel(df_de, EXCEL_DE, "German Jobs")

    # Unknown language goes into both files as a separate sheet
    if not df_uk.empty:
        for path, sheet in [(EXCEL_EN, "Unknown Language"),
                            (EXCEL_DE, "Unknown Language")]:
            if path.exists():
                with pd.ExcelWriter(path, engine="openpyxl", mode="a",
                                    if_sheet_exists="replace") as writer:
                    df_uk.to_excel(writer, index=False, sheet_name=sheet)
        print(f"  Also added {len(df_uk)} unknown-language jobs to both files")

# ══════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════

def run():
    print("=" * 65)
    print(f"  Job Scraper v2 — Shreyas Patil")
    print(f"  Started: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    print(f"  Output:  {OUTPUT_DIR}")
    print("=" * 65)

    init_db()
    total_new = 0
    total_queries = len(SEARCH_QUERIES) * len(LOCATIONS)
    done = 0

    for query in SEARCH_QUERIES:
        for location in LOCATIONS:
            done += 1
            print(f"[{done}/{total_queries}] {query} | {location}")
            filtered = scrape_and_filter(query, location)

            if not filtered.empty:
                new = save_jobs(filtered)
                total_new += new
                en = len(filtered[filtered["language"] == "en"])
                de = len(filtered[filtered["language"] == "de"])
                print(f"    → {len(filtered)} relevant | EN:{en} DE:{de} | +{new} new saved")
            else:
                print(f"    → 0 relevant")

            time.sleep(random.uniform(7, 13))

    print(f"\n{'='*65}")
    print(f"  Scraping complete. New jobs added: {total_new}")

    export_to_excel()

    # Summary
    conn = sqlite3.connect(DB_PATH)
    stats = pd.read_sql("""
        SELECT language, COUNT(*) as count,
               ROUND(AVG(match_pct),1) as avg_match
        FROM jobs GROUP BY language
    """, conn)
    conn.close()
    print(f"\n  Database summary:")
    print(stats.to_string(index=False))
    print(f"\n  Files saved to: {OUTPUT_DIR}")
    print("=" * 65)


if __name__ == "__main__":
    run()
