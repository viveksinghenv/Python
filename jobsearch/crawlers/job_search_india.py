"""
job_search_india.py
-------------------
India-focused job crawler for a GIS / remote sensing / hydrology /
environmental profile, with a CONSULTANCY lens. Same idea as your EU
crawler (job_search.py): runs each source one at a time, cleans, flags what
is new since the last run, and writes ONE file: results_india.xlsx.

Sources
  1. JobSpy  -> Naukri, LinkedIn (India), Indeed India
               (search terms interleaved across sites with per-site spacing,
               automatic back-off + retry when LinkedIn returns 429, and a
               site is skipped for the run if it stays blocked)
  2. Workday career portals of engineering/environmental consultancies
     (AECOM, Arcadis, Jacobs, ...) - these firms' India offices (Bengaluru,
     Gurugram, Mumbai, Pune...) hire GIS/water/environment staff here, and
     Workday exposes a public JSON search endpoint, so no browser needed.
  3. DevNetJobsIndia - development-sector portal where NGOs, World Bank /
     GIZ / UN-funded projects post consultant + GIS/water roles. Best effort.

Excel output (results_india.xlsx), three tabs:
  - "Consultancy"  : relevant to your profile AND a consultancy firm/role
  - "Relevant"     : relevant to your profile (any employer type)
  - "All Jobs"     : everything scraped, after cleaning
  New-since-last-run rows are highlighted green and sorted to the top.

What counts as "consultancy"
  - company name matches CONSULTANCY_FIRMS (WSP, AECOM, Mott MacDonald,
    WAPCOS, RITES, IPE Global, Deloitte, ...), OR
  - title/company/industry contains consult / advisory / "key expert" etc.
  Edit those lists below - they're plain Python lists.

NOTE ON TESTING
  The cleaning / Excel logic has been tested with sample data. The live
  scraping could NOT be tested from Claude's side (no network access to
  these sites), so on the first run watch the console: each source prints
  how many rows it got, and any Workday URL that is wrong prints a clear
  "fix this URL" message instead of crashing.

Install (same conda env as the EU crawler is fine):
    pip install -U python-jobspy pandas openpyxl plyer requests beautifulsoup4

Scheduling: same Windows Task Scheduler steps as job_search.py - just point
the .bat file at this script instead (see bottom of this file).
"""

import logging
import os
import random
import re
import time

import pandas as pd

# --- cloud mode (GitHub Actions) -------------------------------------------
# JOBSEARCH_CLOUD=1   -> no Excel auto-open / desktop popup
# JOBSEARCH_OUT_DIR   -> where results + history files are written
# JOBSPY_SITES        -> comma list of JobSpy sites allowed (e.g. "indeed").
#                        Unset = all sites in the script (normal PC behaviour).
CLOUD = os.getenv("JOBSEARCH_CLOUD") == "1"


def _site_ok(site):
    allowed = os.getenv("JOBSPY_SITES")
    if allowed is None:
        return True
    return site.lower() in {s.strip().lower() for s in allowed.split(",") if s.strip()}

# ---------------------------------------------------------------------------
# EDIT THESE FOR YOUR SEARCH
# ---------------------------------------------------------------------------
SEARCH_TERMS = [
    "GIS consultant",
    "remote sensing",
    "geospatial analyst",
    "hydrologist",
    "groundwater",
    "water resources consultant",
    "environmental consultant",
    "climate risk",
]
LOCATION = "India"
# "google" is OFF by default: JobSpy's Google Jobs scraper currently returns
# "no job data" for every query (Google changed its page) - that's a library
# limitation, not something delays can fix. Add it back if a future JobSpy
# release fixes it; the script auto-skips it after 2 empty answers anyway.
JOBSPY_SITES = ["naukri", "linkedin", "indeed"]

# LinkedIn blocks an IP after a handful of rapid searches, so instead of 8
# separate searches it gets 3 combined OR-searches (LinkedIn supports
# boolean OR). Same coverage, ~1/3 of the requests.
LINKEDIN_QUERIES = [
    'GIS OR "remote sensing" OR geospatial',
    'hydrologist OR groundwater OR "water resources"',
    '"environmental consultant" OR "climate risk" OR "climate change"',
]
RESULTS_PER_TERM = 25
HOURS_OLD = 24 * 30  # last 30 days

# --- Rate limiting (fixes LinkedIn "429 blocked") ------------------------
# Minimum seconds between two calls to the SAME site (+ random jitter).
# Terms are interleaved across sites, so LinkedIn calls are naturally spaced
# out by the Naukri/Indeed calls in between.
SITE_MIN_GAP = {"linkedin": 45, "naukri": 6, "indeed": 6, "google": 10}
JITTER = (2, 8)
# When a site answers 429 with no rows: wait, retry; give up for this run
# after MAX_RETRIES failed retries (other sites carry on).
BACKOFF_SECONDS = [90, 180]
MAX_RETRIES = len(BACKOFF_SECONDS)
# Optional: proxies for JobSpy, e.g. ["user:pass@host:port"]. Leave empty
# normally - with the spacing above you shouldn't need one.
PROXIES = []

# Workday careers pages of consultancies. Paste the URL you see in your
# browser when you open the firm's job search page - the script derives the
# API endpoint from it. These starter URLs are UNVERIFIED (Claude could not
# reach Workday to check them); if one fails the console tells you, and you
# just replace it with the URL from the firm's own "Careers" page.
WORKDAY_BOARDS = {
    "ERM": "https://erm.wd3.myworkdayjobs.com/ERM_Careers",   # confirmed working
    # Removed after HTTP 422 on a live run (20 Nov 2026) - these firms don't
    # appear to use Workday, so this source can't reach them. Their India
    # jobs still come in through Naukri/LinkedIn/Indeed and are flagged as
    # consultancy by CONSULTANCY_FIRMS. If you ever see a firm's careers page
    # on a *.myworkdayjobs.com address, paste it here.
    # "AECOM": "https://aecom.wd1.myworkdayjobs.com/AECOMCareers",
    # "Arcadis": "https://arcadis.wd3.myworkdayjobs.com/Arcadis_Careers",
    # "Jacobs": "https://jacobs.wd1.myworkdayjobs.com/External",
    # "Mott MacDonald": "https://mottmac.wd3.myworkdayjobs.com/MMCareers",
    # "WSP": "https://wsp.wd3.myworkdayjobs.com/WSPCareers",
}
WORKDAY_KEYWORDS = ["GIS", "remote sensing", "hydrology", "groundwater",
                    "water resources", "environmental"]

DEVNET_URLS = [
    "https://www.devnetjobsindia.org/",
]

PROFILE_TERMS = [
    r"\bgis\b", "remote sensing", "geospatial", "geo-spatial", "hydrolog",
    "hydrogeolog", "groundwater", "ground water", "water resource", "watershed",
    "catchment", "flood", "drainage", "irrigation", "land use", "land-use",
    "earth observation", "satellite", "environment", r"\beia\b", r"\besia\b",
    "climate", "geolog", "geograph", "sustainab", r"\bwater\b", "spatial",
]

CONSULTANCY_TERMS = [
    "consult", "advisory", "advisor", "adviser", "key expert",
    "technical expert", "team leader",
]

# Substring match on company name (case-insensitive). Mix of global
# engineering/environmental consultancies with India offices, Indian
# consultancies/PSU consultancies, and dev-sector/Big-4 advisory.
CONSULTANCY_FIRMS = [
    "wsp", "aecom", "jacobs", "arcadis", "mott macdonald", "atkins", "ramboll",
    "erm", "environmental resources management", "dhi", "tetra tech", "egis",
    "systra", "stantec", "ghd", "royal haskoning", "black & veatch",
    "black and veatch", "cdm smith", "ricardo", "sweco", "rina", "louis berger",
    "worley", "fichtner", "lahmeyer", "nippon koei", "pdco", "tractebel",
    "wapcos", "rites", "tata consulting engineers", "feedback infra",
    "ipe global", "lea associates", "voyants", "aarvee", "rodic",
    "intercontinental consultants", "scott wilson", "theme engineering",
    "deloitte", "kpmg", "ernst & young", " ey ", "pwc", "pricewaterhouse",
    "grant thornton", "accenture", "sambodhi", "dalberg", "sattva",
    "palladium", "dt global", "adam smith", "giz", "the energy and resources",
    "teri", "wri india", "world resources institute",
    "assystem", "burns & mcdonnell", "burns and mcdonnell", "walter p moore",
    "afry", "buro happold", "verdantas", "surbana jurong", "tüv süd", "tuv sud",
    "arup", "hdr", "hatch", "cowi", "wood plc", "ckinetics", "cleanbios",
    "balfour beatty", "aecom", "ramboll", "sweco", "egis",
]

EXCLUDE_TERMS = [
    r"\bphd\b", r"\bph\.d\b", "doctoral student", "doctoral candidate",
    "phd student", "phd position", "phd scholarship", "graduate student",
    r"\bintern\b", "internship", r"\bfresher", r"\btrainee\b",
]

INDIA_LOCATION_TERMS = [
    "india", "bengaluru", "bangalore", "mumbai", "delhi", "gurugram",
    "gurgaon", "noida", "hyderabad", "pune", "chennai", "kolkata",
    "ahmedabad", "vadodara", "jaipur", "lucknow", "bhubaneswar", "chandigarh",
    "kochi", "coimbatore", "thane", "navi mumbai", "dehradun", "ranchi",
    "patna", "bhopal", "guwahati",
]

SCRIPT_DIR = os.getenv("JOBSEARCH_OUT_DIR") or os.path.dirname(os.path.abspath(__file__))
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, "results_india.xlsx")
SEEN_URLS_PATH = os.path.join(SCRIPT_DIR, "seen_urls_india.csv")  # history, separate from the EU one

BROWSER_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}

COLUMNS = ["title", "company", "location", "date_posted", "experience",
           "url", "matched_keyword", "source"]


# ---------------------------------------------------------------------------
# 1. JobSpy - Naukri / LinkedIn / Indeed India / Google Jobs
# ---------------------------------------------------------------------------
class _JobSpyErrorCatcher(logging.Handler):
    """Captures JobSpy's own error log lines (e.g. 'response status code
    429') so the script can react to them instead of just printing them."""
    def __init__(self):
        super().__init__(level=logging.ERROR)
        self.messages = []

    def emit(self, record):
        self.messages.append(record.getMessage())


def _to_frame(jobs, term, site):
    def col(name):
        return jobs[name] if name in jobs.columns else None

    df = pd.DataFrame({
        "title": col("title"),
        "company": col("company"),
        "location": col("location"),
        "date_posted": col("date_posted"),
        "experience": col("experience_range"),
        "url": (jobs["job_url"] if "job_url" in jobs.columns else None),
        "company_industry": col("company_industry"),
    })
    if "job_url_direct" in jobs.columns:
        df["url"] = df["url"].fillna(jobs["job_url_direct"])
    df["matched_keyword"] = term
    df["source"] = site
    return df


def run_jobspy():
    print("\n=== [1/3] JobSpy (Naukri / LinkedIn / Indeed) ===", flush=True)
    try:
        from jobspy import scrape_jobs
    except ImportError:
        print("jobspy not installed. Run: pip install -U python-jobspy")
        return pd.DataFrame(columns=COLUMNS)

    # Route JobSpy's log lines to our catcher instead of the console
    # (a root handler makes JobSpy drop its own console printer).
    if not logging.root.handlers:
        logging.root.addHandler(logging.NullHandler())
    catcher = _JobSpyErrorCatcher()
    logging.getLogger("jobspy").addHandler(catcher)

    frames = []
    last_call = {}                         # site -> time of last request
    gap = dict(SITE_MIN_GAP)               # grows if a site keeps pushing back
    disabled = set()
    totals = {s: 0 for s in JOBSPY_SITES}
    empty_streak = {s: 0 for s in JOBSPY_SITES}

    def wait_turn(site):
        elapsed = time.time() - last_call.get(site, 0)
        pause = max(0, gap.get(site, 5) - elapsed) + random.uniform(*JITTER)
        if pause > 1 and site in last_call:
            time.sleep(pause)

    # Build the call schedule. Naukri/Indeed get every term; LinkedIn gets
    # the combined queries, spread evenly through the run so each LinkedIn
    # call has several minutes of other sites' calls in between.
    schedule = []
    li_queries = list(LINKEDIN_QUERIES) if "linkedin" in JOBSPY_SITES else []
    li_every = max(1, len(SEARCH_TERMS) // max(1, len(li_queries)))
    for i, term in enumerate(SEARCH_TERMS):
        for site in JOBSPY_SITES:
            if site == "linkedin":
                if li_queries and i % li_every == 0:
                    schedule.append((site, li_queries.pop(0)))
            else:
                schedule.append((site, term))
    schedule += [("linkedin", q) for q in li_queries]  # any leftovers

    for site, term in schedule:
            if site in disabled or not _site_ok(site):
                continue
            attempt = 0
            while True:
                wait_turn(site)
                catcher.messages.clear()
                try:
                    jobs = scrape_jobs(
                        site_name=[site],
                        search_term=term,
                        google_search_term=f"{term} jobs in India since last month",
                        location=LOCATION,
                        results_wanted=RESULTS_PER_TERM,
                        hours_old=HOURS_OLD,
                        country_indeed="India",
                        proxies=PROXIES or None,
                        verbose=0,
                    )
                    err = ""
                except Exception as e:
                    jobs, err = None, str(e)
                last_call[site] = time.time()

                log_text = " ".join(catcher.messages) + " " + err
                blocked = bool(re.search(r"\b(429|403)\b|blocked", log_text))
                n = 0 if jobs is None else len(jobs)

                if n:
                    frames.append(_to_frame(jobs, term, site))
                    totals[site] += n
                    empty_streak[site] = 0

                if blocked:
                    # Site is pushing back: slow this site down for the rest of the run
                    gap[site] = int(gap[site] * 1.5)
                    if n == 0 and attempt < MAX_RETRIES:
                        wait = BACKOFF_SECONDS[attempt]
                        attempt += 1
                        print(f"  {site:8s} | '{term}': rate-limited, waiting {wait}s "
                              f"then retrying ({attempt}/{MAX_RETRIES})", flush=True)
                        time.sleep(wait)
                        continue
                    if n == 0:
                        print(f"  {site:8s}: still blocked after {MAX_RETRIES} retries - "
                              f"skipping {site} for the rest of this run", flush=True)
                        disabled.add(site)
                    else:
                        print(f"  {site:8s} | '{term}': {n} rows (partly rate-limited, "
                              f"slowing down to {gap[site]}s between calls)", flush=True)
                else:
                    print(f"  {site:8s} | '{term}': {n} rows", flush=True)
                    if n == 0:
                        empty_streak[site] += 1
                        if empty_streak[site] >= 2 and re.search(r"no job data", log_text):
                            print(f"  {site:8s}: returns no data at all - skipping it this run",
                                  flush=True)
                            disabled.add(site)
                break

    logging.getLogger("jobspy").removeHandler(catcher)
    print("  " + "   ".join(f"{s}: {totals[s]}" for s in JOBSPY_SITES))
    out = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=COLUMNS)
    print(f"JobSpy total: {len(out)} rows")
    return out


# ---------------------------------------------------------------------------
# 2. Consultancy Workday portals (public JSON search endpoint)
# ---------------------------------------------------------------------------
_WD_RE = re.compile(
    r"https?://([^./]+)\.(wd\d+)\.myworkdayjobs\.com/(?:[a-z]{2}-[A-Z]{2}/)?([^/?#]+)"
)


_INDIA_RE = re.compile(r"\b(" + "|".join(map(re.escape, INDIA_LOCATION_TERMS)) + r")\b", re.I)


def _is_india(text: str) -> bool:
    # word boundaries matter: "Indianapolis, Indiana" must NOT count as India
    return bool(_INDIA_RE.search(text or ""))


def run_workday():
    print("\n=== [2/3] Consultancy career portals (Workday) ===", flush=True)
    try:
        import requests
    except ImportError:
        print("requests not installed. Run: pip install requests")
        return pd.DataFrame(columns=COLUMNS)

    rows = []
    for firm, board_url in WORKDAY_BOARDS.items():
        m = _WD_RE.match(board_url.strip())
        if not m:
            print(f"  {firm}: '{board_url}' doesn't look like a myworkdayjobs.com URL - skipped")
            continue
        tenant, wd, site = m.groups()
        base = f"https://{tenant}.{wd}.myworkdayjobs.com"
        api = f"{base}/wday/cxs/{tenant}/{site}/jobs"

        print(f"  {firm}: searching...", end="", flush=True)
        firm_rows, broken = 0, False
        for kw in WORKDAY_KEYWORDS:
            for offset in (0, 20, 40):  # up to 60 hits per keyword
                payload = {"appliedFacets": {}, "limit": 20, "offset": offset,
                           "searchText": kw}
                try:
                    r = requests.post(api, json=payload, timeout=(10, 20), headers={
                        **BROWSER_HEADERS,
                        "Accept": "application/json",
                        "Content-Type": "application/json",
                    })
                except Exception as e:
                    print(f" request error ({str(e)[:80]}) - skipped", flush=True)
                    broken = True
                    break
                if r.status_code != 200:
                    print(f" HTTP {r.status_code} from {api}\n"
                          f"      -> this careers URL is probably wrong. Open {firm}'s careers "
                          f"page, search any job, and paste that myworkdayjobs.com URL into "
                          f"WORKDAY_BOARDS.")
                    broken = True
                    break

                postings = r.json().get("jobPostings", []) or []
                for p in postings:
                    loc = p.get("locationsText", "")
                    if not _is_india(loc):
                        continue
                    path = p.get("externalPath", "")
                    rows.append({
                        "title": p.get("title"),
                        "company": firm,
                        "location": loc,
                        "date_posted": p.get("postedOn"),
                        "experience": None,
                        "url": f"{base}/en-US/{site}{path}",
                        "matched_keyword": kw,
                        "source": "workday",
                    })
                    firm_rows += 1
                if len(postings) < 20:
                    break
                time.sleep(1)
            if broken:
                break
        if not broken:
            print(f" {firm_rows} India postings", flush=True)

    df = pd.DataFrame(rows, columns=COLUMNS)
    df = df.drop_duplicates(subset="url")
    print(f"Workday total: {len(df)} unique India postings")
    return df


# ---------------------------------------------------------------------------
# 3. DevNetJobsIndia (development sector) - best effort, filtered locally
# ---------------------------------------------------------------------------
def run_devnet():
    print("\n=== [3/3] DevNetJobsIndia ===", flush=True)
    try:
        import requests
        from bs4 import BeautifulSoup
    except ImportError:
        print("requests/beautifulsoup4 not installed.")
        return pd.DataFrame(columns=COLUMNS)

    rows = []
    for url in DEVNET_URLS:
        try:
            r = requests.get(url, headers=BROWSER_HEADERS, timeout=30)
        except Exception as e:
            print(f"  {url}: request error ({e})")
            continue
        if r.status_code != 200:
            print(f"  {url}: HTTP {r.status_code}")
            continue
        soup = BeautifulSoup(r.text, "html.parser")
        found = 0
        for a in soup.find_all("a", href=re.compile(r"JobDescription", re.I)):
            title = a.get_text(" ", strip=True)
            if not title or len(title) < 5:
                continue
            href = requests.compat.urljoin(url, a["href"])
            rows.append({
                "title": title, "company": None, "location": "India",
                "date_posted": None, "experience": None, "url": href,
                "matched_keyword": None, "source": "devnetjobsindia",
            })
            found += 1
        print(f"  {url}: {found} listings (filtered for relevance later)")
        if found == 0:
            print("      -> page layout may have changed; this source is best-effort.")

    df = pd.DataFrame(rows, columns=COLUMNS).drop_duplicates(subset="url")
    print(f"DevNet total: {len(df)} rows")
    return df


# ---------------------------------------------------------------------------
# 4. Clean, flag, diff against history, write ONE Excel file
# ---------------------------------------------------------------------------
def load_seen_urls() -> set:
    if not os.path.exists(SEEN_URLS_PATH):
        print(f"History: no {os.path.basename(SEEN_URLS_PATH)} found - "
              f"every posting will count as new this run")
        return set()
    try:
        seen = set(pd.read_csv(SEEN_URLS_PATH)["url"].dropna().tolist())
        print(f"History: {len(seen)} previously seen postings loaded")
        return seen
    except Exception as e:
        print(f"!! History file could not be read ({e}) - every posting will count as new")
        return set()


def save_seen_urls(all_urls: set):
    # write to a temp file first, then swap - a crash mid-write can't wipe history
    tmp = SEEN_URLS_PATH + ".tmp"
    pd.DataFrame({"url": sorted(all_urls)}).to_csv(tmp, index=False)
    os.replace(tmp, SEEN_URLS_PATH)


_COMPANY_ALIASES = {"environmental resources management": "erm"}


def _norm_company(name) -> str:
    """'WSP in India' -> 'wsp', 'Environmental Resources Management (ERM)'
    -> 'erm', 'Assystem in India' -> 'assystem' - so the same job posted on
    Naukri, Indeed and LinkedIn collapses into one row."""
    n = str(name or "").lower()
    n = re.sub(r"\(.*?\)", " ", n)
    n = re.sub(r"\b(in india|india|private limited|pvt\.?|ltd\.?|limited|inc\.?|llp|"
               r"corporation|corp\.?|group)\b", " ", n)
    n = re.sub(r"\W+", " ", n).strip()
    return _COMPANY_ALIASES.get(n, n)


def _any_match(series: pd.Series, terms) -> pd.Series:
    return series.fillna("").str.contains("|".join(terms), case=False, regex=True)


def clean_and_export(combined: pd.DataFrame, output_path: str = OUTPUT_XLSX):
    print(f"\n=== Cleaning and writing {output_path} ===")
    if combined.empty:
        print("Nothing scraped - no file written.")
        return 0, 0

    df = combined.copy()
    for c in COLUMNS + ["company_industry"]:
        if c not in df.columns:
            df[c] = None
    for c in ["title", "company", "location", "company_industry", "experience"]:
        df[c] = df[c].astype("string")
    df["title"] = df["title"].str.strip()
    df["date_posted"] = df["date_posted"].astype(str).replace({"None": "", "NaT": "", "nan": ""})

    before = len(df)
    df = df.dropna(subset=["title", "url"])
    df = df[df["title"] != ""]
    df = df.drop_duplicates(subset="url")
    # Same job often appears on Naukri + LinkedIn + Google with different URLs
    df["_key"] = (df["title"].str.lower().str.replace(r"\W+", " ", regex=True).str.strip()
                  + "|" + df["company"].fillna("").map(_norm_company))
    df = df.drop_duplicates(subset="_key").drop(columns="_key")
    print(f"Rows: {before} -> {len(df)} after removing blanks and duplicates")

    # Drop PhD studentships / internships / fresher roles. Strip
    # "post(-)doctoral" first so genuine postdoc titles survive.
    title_scratch = df["title"].str.replace(r"post-?doctoral", "", case=False, regex=True)
    excl = _any_match(title_scratch, EXCLUDE_TERMS)
    print(f"Dropped {int(excl.sum())} PhD-studentship / intern / fresher postings")
    df = df[~excl]

    # Relevance score = number of distinct profile terms hit in the title
    title_l = df["title"].fillna("").str.lower()
    df["score"] = sum(title_l.str.contains(t, regex=True).astype(int) for t in PROFILE_TERMS)
    df["relevant"] = df["score"] > 0

    padded_company = " " + df["company"].fillna("").str.lower() + " "
    firm_hit = _any_match(padded_company, [re.escape(f) for f in CONSULTANCY_FIRMS])
    role_hit = (_any_match(df["title"], CONSULTANCY_TERMS)
                | _any_match(df["company"], CONSULTANCY_TERMS)
                | _any_match(df["company_industry"], ["consult"]))
    df["consultancy"] = firm_hit | role_hit | (df["source"] == "workday")

    seen = load_seen_urls()
    df["is_new"] = ~df["url"].isin(seen)
    new_count = int(df["is_new"].sum())
    new_consult = int((df["is_new"] & df["relevant"] & df["consultancy"]).sum())
    print(f"New since last run: {new_count} (relevant consultancy: {new_consult})")

    df = df.sort_values(
        by=["is_new", "consultancy", "score", "source", "title"],
        ascending=[False, False, False, True, True],
    ).reset_index(drop=True)

    out_cols = ["title", "company", "location", "experience", "date_posted",
                "url", "score", "consultancy", "is_new", "matched_keyword", "source"]
    consult_df = df[df["relevant"] & df["consultancy"]][out_cols]
    relevant_df = df[df["relevant"]][out_cols]
    all_df = df[out_cols]

    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            consult_df.to_excel(writer, sheet_name="Consultancy", index=False)
            relevant_df.to_excel(writer, sheet_name="Relevant", index=False)
            all_df.to_excel(writer, sheet_name="All Jobs", index=False)
    except PermissionError:
        print(f"\n!! Could not write {output_path} - it's probably open in Excel. "
              f"Close it and run again. (History NOT updated, so nothing is lost.)")
        return 0, -1

    _format_workbook(output_path)
    # Only record history once the file is safely written
    save_seen_urls(seen | set(df["url"].tolist()))

    print(f"Saved ONE file: {output_path}  "
          f"({len(consult_df)} consultancy, {len(relevant_df)} relevant, {len(all_df)} total)")
    return new_consult, 0


def _format_workbook(path):
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = load_workbook(path)
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="305496")
    body_font = Font(name="Arial", size=10)
    link_font = Font(name="Arial", size=10, color="0563C1", underline="single")
    new_fill = PatternFill("solid", fgColor="C6EFCE")
    widths = {"title": 60, "company": 28, "location": 24, "experience": 12,
              "date_posted": 16, "url": 45, "score": 7, "consultancy": 12,
              "is_new": 8, "matched_keyword": 24, "source": 14}

    for ws in wb.worksheets:
        idx = {}
        for cell in ws[1]:
            cell.font, cell.fill = header_font, header_fill
            cell.alignment = Alignment(vertical="center")
            ws.column_dimensions[get_column_letter(cell.column)].width = widths.get(cell.value, 18)
            idx[cell.value] = cell.column - 1
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for row in ws.iter_rows(min_row=2):
            is_new = row[idx["is_new"]].value
            for cell in row:
                cell.font = body_font
                if is_new:
                    cell.fill = new_fill
            url_cell = row[idx["url"]]
            if url_cell.value:
                url_cell.hyperlink = url_cell.value
                url_cell.font = link_font
    wb.save(path)


# ---------------------------------------------------------------------------
# 5. Notify + open
# ---------------------------------------------------------------------------
def notify_and_open(new_consult: int, output_path: str = OUTPUT_XLSX):
    if CLOUD:
        return
    try:
        from plyer import notification
        notification.notify(
            title="India job search updated",
            message=(f"{new_consult} new relevant consultancy posting(s)."
                     if new_consult else "No new relevant consultancy postings this run."),
            timeout=10,
        )
    except Exception as e:
        print(f"(Notification skipped: {e})")
    try:
        os.startfile(output_path)  # Windows only
    except Exception as e:
        print(f"(Could not auto-open: {e}. Open manually: {output_path})")


# ---------------------------------------------------------------------------
def main():
    jobspy_df = run_jobspy()
    workday_df = run_workday()
    devnet_df = run_devnet()

    combined = pd.concat([jobspy_df, workday_df, devnet_df], ignore_index=True, sort=False)
    print("\n=== SCRAPE DONE ===")
    print(f"JobSpy:  {len(jobspy_df)}   Workday: {len(workday_df)}   DevNet: {len(devnet_df)}")

    new_consult, status = clean_and_export(combined)
    if status == 0 and not combined.empty:
        notify_and_open(new_consult)


if __name__ == "__main__":
    main()

# ---------------------------------------------------------------------------
# RUN IT DAILY - WINDOWS TASK SCHEDULER (same as the EU crawler)
# ---------------------------------------------------------------------------
# run_job_search_india.bat:
#     call conda activate jobcrawler
#     python "D:\Python_automates\job_search_india.py"
#
# schtasks /create /tn "India Job Search" /tr "D:\Python_automates\run_job_search_india.bat" /sc daily /st 09:30
# schtasks /run    /tn "India Job Search"     (test now)
# schtasks /delete /tn "India Job Search" /f  (remove)
