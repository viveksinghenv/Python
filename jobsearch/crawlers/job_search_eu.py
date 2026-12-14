"""
job_search.py
--------------
Runs job sources ONE AT A TIME for a research/GIS/environmental profile,
cleans the results, and saves ONLY ONE output file: results_cleaned.xlsx.

Sources: JobSpy (LinkedIn/Indeed) + EURAXESS (Playwright-driven) +
ResearchGate (plain requests - see note below on why no browser is needed
for this one).

CHANGE (Nov 2026) - same robustness fixes as job_search_india.py:
  - LinkedIn 429 "blocked": LinkedIn and Indeed now run as separate calls
    with spacing, automatic back-off and RESUME (if LinkedIn blocks on page
    3, it waits and continues from where it stopped instead of losing those
    rows). JobSpy's raw INFO/ERROR lines are replaced by one clear line per
    search.
  - ResearchGate has returned HTTP 403 (bot protection) on every run since
    early October, so it is OFF by default (USE_RESEARCHGATE). If you turn it
    back on, it stops at the first 403 instead of trying every keyword.
  - Excel open while the script runs -> clear message instead of a crash,
    and the history file is only updated once the Excel is safely written.
  - History file written atomically + its size printed every run.
  - Same job posted on LinkedIn AND Indeed collapses into one row.

CHANGE - ResearchGate added as a third source.
ResearchGate's job search (researchgate.net/jobs/search/<keyword>) is
server-rendered - the free-text keyword filter actually works over a plain
GET request (verified: searching "GIS" vs "hydrology" returns genuinely
different result sets and counts, unlike EURAXESS which needed a real
browser). So this one is a much simpler `requests` + BeautifulSoup scraper,
no Playwright involved. robots.txt allows /jobs/ (checked).

CHANGE - re-applied "one file only" fix.
The version you sent back still had results_jobspy.csv / results_euraxess.csv
/ results_combined.csv being written alongside the cleaned Excel - that's
the exact multi-file sprawl you asked me to remove earlier, so it must have
come from an older copy. Removed again below. The only file this script
writes per run is results_cleaned.xlsx (plus seen_urls.csv, which is small
history bookkeeping, not a "results" file).

  - tracks which postings are NEW since your last run (persistent history
    in seen_urls.csv)
  - drops PhD-studentship postings (someone recruiting a PhD student) while
    correctly KEEPING postdoc listings
  - highlights new rows in the Excel and puts them at the top
  - pops a Windows desktop notification with the new count
  - opens the Excel file automatically so results land in front of you

--------------------------------------------------------------------------
IMPORTANT - ABOUT "RUNNING DAILY AUTOMATICALLY"
--------------------------------------------------------------------------
This script has to run on YOUR machine, not in Claude's cloud sandbox.
LinkedIn/Indeed/EURAXESS/ResearchGate scraping only works from your local
terminal - Claude's own sandbox network is blocked from reaching those
sites. The correct tool for "run this daily on my PC" is WINDOWS TASK
SCHEDULER. Setup instructions are at the bottom of this file.

Install:
    pip install python-jobspy playwright pandas openpyxl plyer requests beautifulsoup4
    playwright install chromium
"""

import logging
import os
import random
import re
import time
import urllib.parse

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
LOCATION = "Ireland"
COUNTRY_INDEED = "Ireland"
RESULTS_WANTED = 30
HOURS_OLD = 24 * 90  # last 90 days

# One search per entry. Kept as your original single "GIS" search; add more
# if you like (e.g. "hydrologist", "remote sensing"). LinkedIn understands
# boolean OR, so one combined LinkedIn query is cheaper than several -
# e.g. 'GIS OR "remote sensing" OR hydrology'.
INDEED_TERMS = ["GIS"]
LINKEDIN_QUERIES = ["GIS"]

# Rate limiting (fixes LinkedIn "429 blocked")
SITE_MIN_GAP = {"linkedin": 45, "indeed": 6}   # seconds between calls to the same site
JITTER = (2, 8)
BACKOFF_SECONDS = [90, 180]                     # waits before retry 1 and retry 2
PROXIES = []                                    # optional, e.g. ["user:pass@host:port"]

# ResearchGate answers HTTP 403 (bot protection) to scripts since Oct 2026.
USE_RESEARCHGATE = False

EURAXESS_KEYWORDS = ["remote sensing", "GIS", "hydrology", "environmental engineering"]
EURAXESS_PAGES_PER_KEYWORD = 5

RESEARCHGATE_KEYWORDS = ["remote sensing", "GIS", "hydrology", "environmental engineering"]
RESEARCHGATE_PAGES_PER_KEYWORD = 3

PROFILE_TERMS = [
    "gis", "remote sensing", "geospatial", "hydrolog", "groundwater",
    "land use", "land-use", "earth observation", "environmental",
    "climate", "postdoc", "post-doc", "research fellow", "catchment",
    "geograph", "geolog", "water resource", "flood", "sustainab",
]

# Titles matching any of these are DROPPED entirely (not just unflagged) -
# these are postings where someone is OFFERING a PhD studentship to a
# student, not a postdoc/researcher role for someone who already has a PhD.
EXCLUDE_TERMS = [
    r"\bphd\b", r"\bph\.d\b", "doctoral student", "doctoral candidate",
    "doctoral position", "doctoral studentship", "doctoral fellowship",
    "phd student", "phd candidate", "phd position", "phd studentship",
    "phd fellowship", "phd scholarship", "graduate student",
]

# Where results and run history live. Everything is relative to this
# script's own folder so Task Scheduler (which starts in a different
# working directory) still finds the right files.
SCRIPT_DIR = os.getenv("JOBSEARCH_OUT_DIR") or os.path.dirname(os.path.abspath(__file__))
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, "results_cleaned.xlsx")
SEEN_URLS_PATH = os.path.join(SCRIPT_DIR, "seen_urls.csv")  # persistent history, not a "result" file


# ---------------------------------------------------------------------------
# 1. JobSpy
# ---------------------------------------------------------------------------
class _JobSpyErrorCatcher(logging.Handler):
    """Captures JobSpy's own error lines (e.g. 'response status code 429')
    so the script can react to them instead of just printing them."""
    def __init__(self):
        super().__init__(level=logging.ERROR)
        self.messages = []

    def emit(self, record):
        self.messages.append(record.getMessage())


UNIFIED_COLS = ["title", "company", "location", "date_posted", "job_type",
                "url", "matched_keyword", "source"]


def _to_frame(jobs, term, site):
    def col(name):
        return jobs[name] if name in jobs.columns else None
    df = pd.DataFrame({
        "title": col("title"), "company": col("company"),
        "location": col("location"), "date_posted": col("date_posted"),
        "job_type": col("job_type"),
        "url": col("job_url"),
    })
    if "job_url_direct" in jobs.columns:
        df["url"] = df["url"].fillna(jobs["job_url_direct"])
    df["matched_keyword"] = term
    df["source"] = site
    return df


def run_jobspy():
    print("\n=== [1/3] Running JobSpy (LinkedIn/Indeed) ===", flush=True)
    try:
        from jobspy import scrape_jobs
    except ImportError:
        print("jobspy not installed. Run: pip install -U python-jobspy")
        return pd.DataFrame(columns=UNIFIED_COLS)

    # Route JobSpy's log lines to our catcher instead of the console
    if not logging.root.handlers:
        logging.root.addHandler(logging.NullHandler())
    catcher = _JobSpyErrorCatcher()
    logging.getLogger("jobspy").addHandler(catcher)

    schedule = [("indeed", t) for t in INDEED_TERMS] + [("linkedin", q) for q in LINKEDIN_QUERIES]
    # interleave so consecutive LinkedIn calls are separated by Indeed calls
    li = [x for x in schedule if x[0] == "linkedin"]
    ind = [x for x in schedule if x[0] == "indeed"]
    schedule = []
    while li or ind:
        if ind:
            schedule.append(ind.pop(0))
        if li:
            schedule.append(li.pop(0))

    frames, last_call, disabled = [], {}, set()
    gap = dict(SITE_MIN_GAP)
    totals = {"indeed": 0, "linkedin": 0}

    for site, term in schedule:
        if site in disabled or not _site_ok(site):
            continue
        got, attempt = 0, 0
        while True:
            if site in last_call:
                elapsed = time.time() - last_call[site]
                time.sleep(max(0, gap.get(site, 5) - elapsed) + random.uniform(*JITTER))
            catcher.messages.clear()
            try:
                jobs = scrape_jobs(
                    site_name=[site],
                    search_term=term,
                    location=LOCATION,
                    results_wanted=RESULTS_WANTED - got,
                    offset=got,                 # resume after a partial block
                    hours_old=HOURS_OLD,
                    country_indeed=COUNTRY_INDEED,
                    proxies=PROXIES or None,
                    verbose=0,
                )
                err = ""
            except Exception as e:
                jobs, err = None, str(e)
            last_call[site] = time.time()

            n = 0 if jobs is None else len(jobs)
            if n:
                frames.append(_to_frame(jobs, term, site))
                got += n
                totals[site] += n
            blocked = bool(re.search(r"\b(429|403)\b|blocked", " ".join(catcher.messages) + " " + err))

            if blocked and got < RESULTS_WANTED and attempt < len(BACKOFF_SECONDS):
                wait = BACKOFF_SECONDS[attempt]
                attempt += 1
                gap[site] = int(gap[site] * 1.5)
                print(f"  {site:8s} | '{term}': rate-limited after {got} rows - waiting {wait}s, "
                      f"then resuming ({attempt}/{len(BACKOFF_SECONDS)})", flush=True)
                time.sleep(wait)
                continue
            if blocked and got == 0:
                print(f"  {site:8s}: still blocked after retries - skipping {site} this run", flush=True)
                disabled.add(site)
            else:
                note = " (stopped early: rate-limited)" if blocked else ""
                print(f"  {site:8s} | '{term}': {got} rows{note}", flush=True)
            break

    logging.getLogger("jobspy").removeHandler(catcher)
    out = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=UNIFIED_COLS)
    print(f"JobSpy: {len(out)} jobs (Indeed {totals['indeed']}, LinkedIn {totals['linkedin']})")
    return out


# ---------------------------------------------------------------------------
# 2. EURAXESS (Playwright - a real browser is needed here, see the long
#    explanation from earlier iterations: plain requests + a guessed query
#    param kept returning the identical unfiltered listing regardless of
#    keyword.)
# ---------------------------------------------------------------------------
def run_euraxess():
    print("\n=== [2/3] Running EURAXESS scraper (Playwright) ===")
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print("playwright not installed. Run: pip install playwright && playwright install chromium")
        return pd.DataFrame()

    rows = []
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page(user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
            ))

            for kw in EURAXESS_KEYWORDS:
                print(f"--- EURAXESS keyword: '{kw}' ---")
                page.goto("https://euraxess.ec.europa.eu/jobs/search", timeout=60000)
                page.wait_for_load_state("networkidle")

                search_box = None
                for selector in [
                    'input[name="keywords"]',
                    'input#edit-keywords',
                    'input[type="search"]',
                    'input[placeholder*="keyword" i]',
                    'input[placeholder*="search" i]',
                ]:
                    loc = page.locator(selector).first
                    if loc.count() > 0:
                        search_box = loc
                        break
                if search_box is None:
                    print(f"  Could not find the search box for '{kw}' - skipping.")
                    continue

                search_box.fill(kw)
                search_box.press("Enter")
                page.wait_for_load_state("networkidle")
                page.wait_for_timeout(1500)

                text = page.content()
                m = re.search(r"Search results \((\d[\d,]*)\)", text)
                if m:
                    print(f"  reported total matches for '{kw}': {m.group(1)}")

                for page_num in range(EURAXESS_PAGES_PER_KEYWORD):
                    if page_num > 0:
                        next_link = page.locator('a:has-text("Next")').first
                        if next_link.count() == 0:
                            break
                        next_link.click()
                        page.wait_for_load_state("networkidle")
                        page.wait_for_timeout(1000)

                    links = page.locator('a[href^="/jobs/"]')
                    found_this_page = 0
                    for i in range(links.count()):
                        href = links.nth(i).get_attribute("href")
                        if not href or not re.match(r"^/jobs/\d+$", href):
                            continue
                        title = links.nth(i).inner_text().strip()
                        if not title:
                            continue
                        rows.append({
                            "title": title,
                            "url": "https://euraxess.ec.europa.eu" + href,
                            "matched_keyword": kw,
                            "source": "euraxess",
                        })
                        found_this_page += 1
                    print(f"  page {page_num}: {found_this_page} listings")

            browser.close()

        df = pd.DataFrame(rows)
        df = df.drop_duplicates(subset="url") if not df.empty else df
        print(f"EURAXESS: {len(df)} unique postings (kept in memory only, no CSV written)")
        return df
    except Exception as e:
        print(f"EURAXESS scrape failed: {e}")
        return pd.DataFrame()


# ---------------------------------------------------------------------------
# 3. ResearchGate -- plain requests + BeautifulSoup. Verified server-side:
#    /jobs/search/<url-encoded keyword>?page=<n>&regions= actually filters
#    (different keywords give different counts/results, page 2 gives
#    different postings than page 1 - confirmed by fetching it directly).
#    No Playwright needed here, unlike EURAXESS.
# ---------------------------------------------------------------------------
def run_researchgate():
    print("\n=== [3/3] Running ResearchGate scraper ===")
    try:
        import requests
        from bs4 import BeautifulSoup
    except ImportError:
        print("requests/beautifulsoup4 not installed. Run: pip install requests beautifulsoup4")
        return pd.DataFrame()

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
        ),
        "Accept-Language": "en-US,en;q=0.9",
    }

    rows = []
    try:
        for kw in RESEARCHGATE_KEYWORDS:
            print(f"--- ResearchGate keyword: '{kw}' ---")
            kw_encoded = urllib.parse.quote(kw)

            for page_num in range(1, RESEARCHGATE_PAGES_PER_KEYWORD + 1):
                url = f"https://www.researchgate.net/jobs/search/{kw_encoded}?page={page_num}&regions="
                r = requests.get(url, headers=headers, timeout=30)
                if r.status_code == 403:
                    print("  HTTP 403 - ResearchGate is blocking automated requests; "
                          "skipping ResearchGate for this run")
                    df = pd.DataFrame(rows)
                    return df.drop_duplicates(subset="url") if not df.empty else df
                if r.status_code != 200:
                    print(f"  page {page_num}: HTTP {r.status_code} - stopping this keyword")
                    break

                if page_num == 1:
                    m = re.search(r'"description":\s*"(\d[\d,]*) Research jobs', r.text)
                    if not m:
                        m = re.search(r"(\d[\d,]*) Research jobs containing", r.text)
                    if m:
                        print(f"  reported total matches for '{kw}': {m.group(1)}")

                soup = BeautifulSoup(r.text, "html.parser")
                found_this_page = 0
                # Job links look like /job/<numeric id>_<slug>. Each job
                # appears as 3 anchors sharing the same href (thumbnail
                # image link, title text link, "View" link) - the image
                # link has no text so it's skipped by `if not title`, and
                # the duplicate "View"-titled row gets removed later by
                # drop_duplicates(subset="url"), same pattern as EURAXESS.
                for a in soup.find_all("a", href=re.compile(r"^/job/\d+")):
                    title = a.get_text(strip=True)
                    if not title or title.lower() == "view":
                        continue
                    href = a["href"]
                    full_url = "https://www.researchgate.net" + href
                    rows.append({
                        "title": title,
                        "url": full_url,
                        "matched_keyword": kw,
                        "source": "researchgate",
                    })
                    found_this_page += 1
                print(f"  page {page_num}: {found_this_page} listings")
                time.sleep(1)  # be polite

        df = pd.DataFrame(rows)
        df = df.drop_duplicates(subset="url") if not df.empty else df
        print(f"ResearchGate: {len(df)} unique postings (kept in memory only, no CSV written)")
        return df
    except Exception as e:
        print(f"ResearchGate scrape failed: {e}")
        return pd.DataFrame()


# ---------------------------------------------------------------------------
# 4. Clean + diff against history + export ONE formatted Excel file
# ---------------------------------------------------------------------------
def load_seen_urls() -> set:
    if not os.path.exists(SEEN_URLS_PATH):
        print("History: no seen_urls.csv found - every posting will count as new this run")
        return set()
    try:
        seen = set(pd.read_csv(SEEN_URLS_PATH)["url"].dropna().tolist())
        print(f"History: {len(seen)} previously seen postings loaded")
        return seen
    except Exception as e:
        print(f"!! History file could not be read ({e}) - every posting will count as new")
        return set()


def save_seen_urls(all_urls: set):
    # temp file + swap, so a crash mid-write can never wipe the history
    tmp = SEEN_URLS_PATH + ".tmp"
    pd.DataFrame({"url": sorted(all_urls)}).to_csv(tmp, index=False)
    os.replace(tmp, SEEN_URLS_PATH)


def _norm_company(name) -> str:
    n = str(name or "").lower()
    n = re.sub(r"\(.*?\)", " ", n)
    n = re.sub(r"\b(ireland|in ireland|limited|ltd\.?|inc\.?|plc|dac|group)\b", " ", n)
    return re.sub(r"\W+", " ", n).strip()


def clean_and_export(combined: pd.DataFrame, output_path: str = OUTPUT_XLSX) -> int:
    """Cleans, diffs against history, writes the single Excel file.
    Returns count of new relevant rows."""
    print(f"\n=== [4/4] Cleaning data and writing {output_path} ===")
    if combined.empty:
        print("Nothing to clean - combined dataframe is empty.")
        return 0

    df = combined.copy()

    # All three sources now arrive with the same columns; make sure every
    # column exists and keep only those.
    clean = df.reindex(columns=UNIFIED_COLS)
    before = len(clean)
    clean = clean.dropna(subset=["title", "url"])
    clean = clean.drop_duplicates(subset="url")
    # Same job on LinkedIn and Indeed has two different URLs - collapse those
    # (only for rows that have a company; EURAXESS rows have none).
    key = (clean["title"].astype(str).str.lower().str.replace(r"\W+", " ", regex=True).str.strip()
           + "|" + clean["company"].map(_norm_company))
    has_company = clean["company"].notna()
    clean = clean[~(has_company & key.duplicated())]
    print(f"Rows: {before} -> {len(clean)} after dropping blanks and duplicates")

    # --- Drop PhD-studentship postings (someone offering a PhD, not a
    # postdoc/researcher role for someone who already has one).
    # IMPORTANT: "postdoctoral"/"post-doctoral" contain "doctoral position",
    # "doctoral fellowship", "doctoral student" etc. as substrings, so a
    # naive match wrongly nukes real postdoc listings. Strip post(-)doctoral
    # out of a scratch copy of the title before testing.
    exclude_pattern = "|".join(EXCLUDE_TERMS)
    title_for_exclusion = clean["title"].str.replace(
        r"post-?doctoral", "", case=False, regex=True
    )
    is_phd_offer = title_for_exclusion.str.contains(exclude_pattern, case=False, na=False, regex=True)
    dropped = int(is_phd_offer.sum())
    clean = clean[~is_phd_offer]
    print(f"Dropped {dropped} PhD-studentship postings (title matched PhD/doctoral-student terms)")

    # --- Relevance flag (title-only heuristic)
    pattern = "|".join(PROFILE_TERMS)
    clean["relevant"] = clean["title"].str.contains(pattern, case=False, na=False)

    # --- NEW-since-last-run flag, using persistent seen_urls.csv
    seen = load_seen_urls()
    clean["is_new"] = ~clean["url"].isin(seen)
    new_count = int(clean["is_new"].sum())
    new_relevant_count = int((clean["is_new"] & clean["relevant"]).sum())
    print(f"New postings since last run: {new_count} (of which relevant: {new_relevant_count})")

    clean = clean.sort_values(
        by=["is_new", "relevant", "source", "title"],
        ascending=[False, False, True, True],
    ).reset_index(drop=True)

    relevant_df = clean[clean["relevant"]].drop(columns="relevant")
    all_df = clean.drop(columns="relevant")

    # --- ONE Excel file, two tabs inside it.
    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            relevant_df.to_excel(writer, sheet_name="Relevant", index=False)
            all_df.to_excel(writer, sheet_name="All Jobs", index=False)
    except PermissionError:
        print(f"\n!! Could not write {output_path} - it's probably open in Excel. "
              f"Close it and run again. (History NOT updated, so nothing is lost.)")
        return -1

    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    wb = load_workbook(output_path)
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="305496")
    body_font = Font(name="Arial", size=10)
    link_font = Font(name="Arial", size=10, color="0563C1", underline="single")
    new_fill = PatternFill("solid", fgColor="C6EFCE")  # light green
    col_widths = {
        "title": 60, "company": 24, "location": 22, "date_posted": 14,
        "job_type": 14, "url": 48, "matched_keyword": 18, "source": 12,
        "is_new": 9,
    }

    for ws in wb.worksheets:
        header_cells = ws[1]
        url_col_idx = None
        is_new_col_idx = None
        for cell in header_cells:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(vertical="center")
            width = col_widths.get(str(cell.value), 20)
            ws.column_dimensions[get_column_letter(cell.column)].width = width
            if cell.value == "url":
                url_col_idx = cell.column
            if cell.value == "is_new":
                is_new_col_idx = cell.column

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for row in ws.iter_rows(min_row=2):
            is_new_val = row[is_new_col_idx - 1].value if is_new_col_idx else False
            for cell in row:
                cell.font = body_font
                if is_new_val:
                    cell.fill = new_fill
            if url_col_idx:
                url_cell = row[url_col_idx - 1]
                if url_cell.value:
                    url_cell.hyperlink = url_cell.value
                    url_cell.font = link_font

    wb.save(output_path)
    save_seen_urls(seen | set(clean["url"].tolist()))  # only after the Excel is safely written
    print(f"Saved ONE file: {output_path}  ({len(relevant_df)} relevant, {len(all_df)} total, {new_count} new)")
    return new_relevant_count


# ---------------------------------------------------------------------------
# 5. Notify + open the file so results land in front of you
# ---------------------------------------------------------------------------
def notify_and_open(new_relevant_count: int, output_path: str = OUTPUT_XLSX):
    if CLOUD:
        return
    try:
        from plyer import notification
        notification.notify(
            title="Job search updated",
            message=(
                f"{new_relevant_count} new relevant posting(s) found."
                if new_relevant_count
                else "No new relevant postings this run."
            ),
            timeout=10,
        )
    except Exception as e:
        print(f"(Notification skipped: {e}. Run: pip install plyer)")

    try:
        os.startfile(output_path)  # Windows-only
    except Exception as e:
        print(f"(Could not auto-open the file: {e}. Open it manually: {output_path})")


# ---------------------------------------------------------------------------
def main():
    jobspy_df = run_jobspy()
    euraxess_df = run_euraxess()
    researchgate_df = run_researchgate() if USE_RESEARCHGATE else pd.DataFrame(columns=UNIFIED_COLS)
    if not USE_RESEARCHGATE:
        print("\n=== [3/3] ResearchGate: off (USE_RESEARCHGATE = False - it blocks scripts) ===")

    combined = pd.concat([jobspy_df, euraxess_df, researchgate_df], ignore_index=True, sort=False)

    print("\n=== SCRAPE DONE ===")
    print(f"JobSpy:       {len(jobspy_df)} rows")
    print(f"EURAXESS:     {len(euraxess_df)} rows")
    print(f"ResearchGate: {len(researchgate_df)} rows")

    new_relevant_count = clean_and_export(combined)
    if new_relevant_count < 0:
        return
    notify_and_open(new_relevant_count)

    print(f"\nOnly file written this run: {OUTPUT_XLSX}")
    print(f"(plus {SEEN_URLS_PATH}, which is history bookkeeping, not a results file)")


if __name__ == "__main__":
    main()

# ---------------------------------------------------------------------------
# ABOUT API KEYS
# ---------------------------------------------------------------------------
# Nothing in this file needs any API key, from Claude or anyone else.

# ---------------------------------------------------------------------------
# HOW TO RUN THIS DAILY / EVERY 2 DAYS - WINDOWS TASK SCHEDULER
# ---------------------------------------------------------------------------
# Step 1: Create a .bat launcher next to this script (e.g. run_job_search.bat)
# containing:
#
#     call conda activate jobcrawler
#     python "D:\Python_automates\job_search.py"
#
# (adjust the conda env name and script path to match your setup)
#
# Step 2: Open Task Scheduler (Start menu -> "Task Scheduler") and either
# use the GUI ("Create Basic Task...") or run this once from an ordinary
# (non-admin) Command Prompt to create it from the command line:
#
#     schtasks /create /tn "GIS Job Search" /tr "D:\Python_automates\run_job_search.bat" /sc daily /st 09:00
#
# For every 2 days instead of daily:
#
#     schtasks /create /tn "GIS Job Search" /tr "D:\Python_automates\run_job_search.bat" /sc daily /mo 2 /st 09:00
#
# Step 3: Your PC needs to be on (not asleep) at 09:00 for this to fire. In
# Task Scheduler's GUI, under the task's Properties -> Conditions tab, you
# can tick "Wake the computer to run this task" if it usually sleeps.
#
# Step 4: Test it immediately without waiting a day:
#
#     schtasks /run /tn "GIS Job Search"
#
# To remove it later:
#
#     schtasks /delete /tn "GIS Job Search" /f
