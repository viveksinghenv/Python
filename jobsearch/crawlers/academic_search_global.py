"""
academic_search_global.py
-------------------------
Worldwide search for POSTDOC, RESEARCH FELLOW, ASSISTANT PROFESSOR and
LECTURER positions matched to your research area:
    groundwater / hydrology / hydrogeology, remote sensing & earth
    observation (optical, SAR, hyperspectral), GIS / geospatial modelling,
    land-use change, climate impacts & adaptation, environmental
    engineering, ML applied to water/earth science.

Sources (each runs separately - one failing source never stops the rest)
  Academic job boards, searched by keyword:
    jobs.ac.uk ............ UK + international universities
    ResearchGate .......... global research jobs (via browser - it blocks scripts)
    Nature Careers ........ global, strong for postdocs
    Science Careers ....... global (AAAS)
    Times Higher Ed ....... global, strong for lecturer / asst prof
    AcademicPositions ..... Europe-heavy, global
    HigherEdJobs .......... USA / Canada faculty
    AGU Career Center ..... earth & space science (hydrology!)
    EURAXESS .............. Europe (Playwright, same method as job_search_6)
  LinkedIn (worldwide) via JobSpy, with the same rate-limit / back-off /
  resume logic as your other crawlers.

How matching works
  role  : Postdoc / Research Fellow / Assistant Professor / Lecturer /
          Associate Professor - anything else (PhD studentships, full
          professor/chair, technicians, admin) is dropped.
  score : weighted keyword hits in title + listing snippet.
          Core terms (groundwater, hydrolog*, remote sensing, earth
          observation, GIS, geospatial, SAR, hyperspectral, land use,
          catchment, flood...) = 3 points; broader terms (environmental,
          climate, water, earth science, civil engineering...) = 1 point.
  fit   : Strong (>=6) / Good (3-5) / Possible (1-2).

Output: ONE file, results_academic_global.xlsx
  "Best matches"   Strong + Good fit, all roles
  "Postdoc & Fellow"
  "Faculty"        Assistant Prof / Lecturer / Associate Prof
  "All"            everything kept after cleaning
  "Sources"        rows found per source/keyword + any errors
  New-since-last-run rows are green and on top. History lives in
  seen_urls_academic_global.csv next to this script.

NOTE: the link formats of each board were checked against real postings,
but Claude could not run the scrape itself (no network access to these
sites). Check the "Sources" tab after the first run: a board showing 0 rows
or an error may have changed its layout or be blocking scripts.

Install (same jobcrawler env):
    pip install -U python-jobspy pandas openpyxl plyer requests beautifulsoup4 playwright
    playwright install chromium
Run:
    python "D:\\Python_automates\\Global\\academic_search_global.py"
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
# Keywords sent to every job board (one search each).
KEYWORDS = [
    "hydrology",
    "groundwater",
    "remote sensing",
    "geospatial",
    "GIS",
    "earth observation",
    "water resources",
    "climate adaptation",
    "environmental engineering",
]
PAGES_PER_KEYWORD = 2          # boards that support paging
REQUEST_PAUSE = (1.5, 3.0)     # seconds between requests to the same board
USE_BROWSER_FALLBACK = True    # retry blocked / JS pages with Playwright

# Boards: url uses {q} (keyword) and optionally {page}. job_re picks out the
# links that are individual job adverts on that board.
BOARDS = [
    {"name": "jobs.ac.uk",
     "url": "https://www.jobs.ac.uk/search/?keywords={q}&startIndex={start}&pageSize=25",
     "page_size": 25,
     "job_re": r"^/job/[A-Z0-9]+/"},
    {"name": "Nature Careers",
     "url": "https://www.nature.com/naturecareers/jobs/?keywords={q}&sort=Date&page={page}",
     "job_re": r"/naturecareers/job/"},
    {"name": "Science Careers",
     "url": "https://jobs.sciencecareers.org/jobs/?keywords={q}&sort=Date&page={page}",
     "job_re": r"/job/\d+/"},
    {"name": "Times Higher Ed",
     "url": "https://www.timeshighereducation.com/unijobs/listings/?keywords={q}&page={page}",
     "job_re": r"/unijobs/listing/\d+/"},
    {"name": "AcademicPositions",
     # field pages, e.g. academicpositions.com/jobs/field/hydrology
     "url": "https://academicpositions.com/jobs/field/{q}?page={page}",
     "quote": "slug",              # "remote sensing" -> remote-sensing
     "job_re": r"/ad/[^/]+/\d{4}/"},
    {"name": "HigherEdJobs",
     "url": "https://www.higheredjobs.com/search/advanced_action.cfm?Keyword={q}&PosType=1&InstType=1&Remote=1&SortBy=1&NumJobs=50",
     "job_re": r"details\.cfm\?JobCode=\d+"},
    {"name": "AGU Career Center",
     "url": "https://findajob.agu.org/jobs/?keywords={q}&page={page}",
     "job_re": r"/job/\d+/"},
    # ResearchGate answers plain scripts with HTTP 403, so this board relies
    # on the Playwright fallback. If it still shows 403 in the Sources tab,
    # ResearchGate is blocking the browser too - set it to "enabled": False.
    {"name": "ResearchGate",
     "url": "https://www.researchgate.net/jobs/search/{q}?page={page}&regions=",
     "quote": "path",              # keyword goes in the URL path: remote%20sensing
     "job_re": r"^/job/\d+",
     "enabled": True},
]

EURAXESS_KEYWORDS = ["hydrology", "groundwater", "remote sensing", "geospatial",
                     "climate adaptation", "environmental engineering"]
EURAXESS_PAGES_PER_KEYWORD = 3

# LinkedIn worldwide - boolean queries (few calls = fewer 429 blocks)
LINKEDIN_LOCATION = "Worldwide"
LINKEDIN_QUERIES = [
    '(postdoc OR postdoctoral OR "research fellow") AND (hydrology OR groundwater OR "remote sensing")',
    '(postdoc OR postdoctoral OR "research fellow") AND (geospatial OR GIS OR "earth observation" OR climate)',
    '("assistant professor" OR lecturer) AND (hydrology OR "remote sensing" OR geospatial OR "environmental engineering")',
]
LINKEDIN_RESULTS = 50
LINKEDIN_HOURS_OLD = 24 * 30
LINKEDIN_MIN_GAP = 45
BACKOFF_SECONDS = [90, 180]
PROXIES = []

# --- Matching ---------------------------------------------------------------
ROLE_PATTERNS = [   # first match wins
    ("Assistant Professor", r"assistant\s+professor|tenure[\s-]*track|junior\s+professor|"
                            r"\bw1\b|tenure\s+track|universitair\s+docent"),
    ("Associate Professor", r"associate\s+professor"),
    ("Lecturer", r"\blecturer\b|senior\s+lecturer|teaching\s+fellow"),
    ("Postdoc", r"post[\s-]*doc|postdoctoral|post-doctoral"),
    ("Research Fellow", r"research\s+fellow|research\s+associate|research\s+scientist|"
                        r"researcher\b|marie\s+(sk|cu)|msca"),
]
INCLUDE_ASSOCIATE_PROFESSOR = True

# Dropped even if a role word appears (PhD studentships, chairs, non-academic)
EXCLUDE_RE = re.compile(
    r"\bphd\s+(student|candidate|position|studentship|scholarship|fellowship|project)|"
    r"doctoral\s+(student|candidate|researcher|studentship)|\bphd\b(?!.*post)|"
    r"\bfull\s+professor|\bchair\s+(of|in)\b|\bw3\b|head\s+of\s+(school|department)|"
    r"technician|administrator|\bmanager\b|\bintern(ship)?\b|"
    r"master'?s?\s+(student|thesis)|early[\s-]stage\s+researcher|\besr\b|\bpre[\s-]?doc",
    re.I,
)

CORE_TERMS = [   # 3 points each
    r"groundwater", r"hydrogeolog", r"hydrolog", r"recharge", r"catchment",
    r"remote\s+sensing", r"earth\s+observation", r"\bsar\b", r"hyperspectral",
    r"satellite", r"\bgis\b", r"geospatial", r"geoinformati", r"land[\s-]use",
    r"land\s+cover", r"flood", r"drought", r"water\s+resource", r"watershed",
    r"climate\s+(impact|adaptation|risk)", r"hydro-?climat", r"eco-?hydrolog",
    r"environmental\s+engineering",
]
BROAD_TERMS = [  # 1 point each
    r"environment", r"climate", r"\bwater\b", r"earth\s+(system|science)",
    r"geograph", r"geoscien", r"civil\s+engineering", r"sustainab",
    r"machine\s+learning", r"\bai\b", r"spatial", r"soil", r"agricultur",
]

COUNTRIES = [
    "United Kingdom", "UK", "England", "Scotland", "Wales", "Ireland", "Northern Ireland",
    "United States", "USA", "Canada", "Australia", "New Zealand", "Germany",
    "Netherlands", "Belgium", "France", "Switzerland", "Austria", "Italy", "Spain",
    "Portugal", "Denmark", "Sweden", "Norway", "Finland", "Iceland", "Poland",
    "Czech Republic", "Czechia", "Luxembourg", "Estonia", "Greece", "Cyprus",
    "Singapore", "Hong Kong", "China", "Japan", "South Korea", "Korea", "Taiwan",
    "India", "Saudi Arabia", "United Arab Emirates", "UAE", "Qatar", "Israel",
    "South Africa", "Brazil", "Chile", "Mexico", "Malaysia", "Thailand", "Morocco",
]
US_STATES = ("Alabama|Alaska|Arizona|Arkansas|California|Colorado|Connecticut|Delaware|Florida|"
             "Georgia|Hawaii|Idaho|Illinois|Indiana|Iowa|Kansas|Kentucky|Louisiana|Maine|Maryland|"
             "Massachusetts|Michigan|Minnesota|Mississippi|Missouri|Montana|Nebraska|Nevada|"
             "New Hampshire|New Jersey|New Mexico|New York|North Carolina|North Dakota|Ohio|"
             "Oklahoma|Oregon|Pennsylvania|Rhode Island|South Carolina|South Dakota|Tennessee|"
             "Texas|Utah|Vermont|Virginia|Washington|West Virginia|Wisconsin|Wyoming")
_US_RE = re.compile(r"\b(" + US_STATES + r")\b|,\s*(A[KLRZ]|C[AOT]|D[CE]|FL|GA|HI|I[ADLN]|K[SY]|LA|"
                    r"M[ADEINOST]|N[CDEHJMVY]|O[HKR]|PA|RI|S[CD]|T[NX]|UT|V[AT]|W[AIVY])\b|\(US\)")
_CA_RE = re.compile(r"\b(Ontario|Quebec|Québec|British Columbia|Alberta|Manitoba|Saskatchewan|"
                    r"Nova Scotia|New Brunswick|Newfoundland)\b|,\s*(ON|QC|BC|AB|MB|SK|NS|NB)\b")
SOURCE_DEFAULT_COUNTRY = {"HigherEdJobs": "United States (likely)",
                          "jobs.ac.uk": "United Kingdom (likely)"}
_COUNTRY_RE = re.compile(r"\b(" + "|".join(map(re.escape, COUNTRIES)) + r")\b")
_COUNTRY_CANON = {"UK": "United Kingdom", "England": "United Kingdom", "Scotland": "United Kingdom",
                  "Wales": "United Kingdom", "Northern Ireland": "United Kingdom",
                  "USA": "United States", "UAE": "United Arab Emirates",
                  "Czechia": "Czech Republic", "Korea": "South Korea"}
_DEADLINE_RE = re.compile(
    r"(?:closing\s+date|closes|deadline|apply\s+by|application\s+deadline)\s*:?\s*"
    r"(\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]{3,9}\.?\s*\d{0,4}|[A-Za-z]{3,9}\.?\s+\d{1,2},?\s+\d{4}|\d{4}-\d{2}-\d{2}|\d{1,2}/\d{1,2}/\d{2,4})",
    re.I,
)

SCRIPT_DIR = os.getenv("JOBSEARCH_OUT_DIR") or os.path.dirname(os.path.abspath(__file__))
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, "results_academic_global.xlsx")
SEEN_URLS_PATH = os.path.join(SCRIPT_DIR, "seen_urls_academic_global.csv")

HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-GB,en;q=0.9",
}
COLUMNS = ["title", "employer", "location", "country", "role", "score", "fit",
           "deadline", "url", "keyword", "source", "snippet"]


# ---------------------------------------------------------------------------
# Fetching: requests first, Playwright fallback (one shared browser)
# ---------------------------------------------------------------------------
class Fetcher:
    def __init__(self):
        import requests
        self.session = requests.Session()
        self.session.headers.update(HEADERS)
        self._pw = self._browser = self._page = None
        self.browser_ok = USE_BROWSER_FALLBACK

    def get(self, url, need_re=None):
        """Return (html, how) where how is 'requests' / 'browser' / error text."""
        html, err = None, ""
        try:
            r = self.session.get(url, timeout=(10, 30))
            if r.status_code == 200:
                html = r.text
            else:
                err = f"HTTP {r.status_code}"
        except Exception as e:
            err = str(e)[:80]
        if html is not None and (need_re is None or re.search(need_re, html)):
            return html, "requests"
        if not self.browser_ok:
            return html, err or "no job links in page"
        b_html = self._browser_get(url)
        if b_html:
            return b_html, "browser"
        return html, err or "no job links in page"

    def _browser_get(self, url):
        try:
            if self._page is None:
                from playwright.sync_api import sync_playwright
                self._pw = sync_playwright().start()
                self._browser = self._pw.chromium.launch(headless=True)
                ctx = self._browser.new_context(user_agent=HEADERS["User-Agent"], locale="en-GB")
                self._page = ctx.new_page()
            self._page.goto(url, timeout=45000, wait_until="domcontentloaded")
            try:
                self._page.wait_for_load_state("networkidle", timeout=12000)
            except Exception:
                pass
            return self._page.content()
        except ImportError:
            print("  (Playwright not installed - browser fallback disabled)")
            self.browser_ok = False
        except Exception as e:
            print(f"  (browser fetch failed: {str(e)[:80]})")
        return None

    def close(self):
        try:
            if self._browser:
                self._browser.close()
            if self._pw:
                self._pw.stop()
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Matching helpers
# ---------------------------------------------------------------------------
def classify_role(text):
    for name, pat in ROLE_PATTERNS:
        if re.search(pat, text or "", re.I):
            if name == "Associate Professor" and not INCLUDE_ASSOCIATE_PROFESSOR:
                return None
            return name
    return None


def field_score(text):
    t = text or ""
    return (3 * sum(bool(re.search(p, t, re.I)) for p in CORE_TERMS)
            + sum(bool(re.search(p, t, re.I)) for p in BROAD_TERMS))


def fit_label(score):
    return "Strong" if score >= 6 else "Good" if score >= 3 else "Possible" if score >= 1 else "Weak"


def find_country(text):
    t = text or ""
    m = _COUNTRY_RE.search(t)
    if m:
        return _COUNTRY_CANON.get(m.group(1), m.group(1))
    if _CA_RE.search(t):
        return "Canada"
    if _US_RE.search(t):
        return "United States"
    return ""


def find_deadline(text):
    m = _DEADLINE_RE.search(text or "")
    return m.group(1).strip() if m else ""


# ---------------------------------------------------------------------------
# 1. Academic job boards (generic link extraction)
# ---------------------------------------------------------------------------
def _extract(html, base_url, job_re, keyword, source):
    from bs4 import BeautifulSoup
    soup = BeautifulSoup(html, "html.parser")
    rx = re.compile(job_re, re.I)
    out = {}
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        path = urllib.parse.urlparse(href).path + ("?" + urllib.parse.urlparse(href).query
                                                   if urllib.parse.urlparse(href).query else "")
        if not (rx.search(href) or rx.search(path)):
            continue
        url = urllib.parse.urljoin(base_url, href).split("#")[0]
        title = a.get_text(" ", strip=True)
        # the listing "card" around the link: gives employer, location, deadline
        card = a.find_parent(["li", "article", "tr"]) or a.find_parent("div")
        snippet = card.get_text(" ", strip=True) if card else title
        if len(snippet) > 700:
            snippet = snippet[:700]
        if len(title) < 8:                     # "View", "Apply", logo links
            h = card.find(["h2", "h3", "h4"]) if card else None
            title = h.get_text(" ", strip=True) if h else ""
        if not title or url in out and len(out[url]["title"]) >= len(title):
            continue
        employer = ""
        if card:
            emp = card.find(class_=re.compile(r"employer|recruiter|institution|organi[sz]ation|company", re.I))
            employer = emp.get_text(" ", strip=True)[:120] if emp else ""
        loc = ""
        if card:
            le = card.find(class_=re.compile(r"location", re.I))
            loc = le.get_text(" ", strip=True)[:120] if le else ""
        out[url] = {"title": title[:250], "employer": employer, "location": loc,
                    "url": url, "keyword": keyword, "source": source, "snippet": snippet}
    return list(out.values())


def run_boards(fetcher):
    print("\n=== [1/3] Academic job boards ===", flush=True)
    rows, status = [], []
    for b in BOARDS:
        if not b.get("enabled", True):
            continue
        board_rows, errors, how_used = 0, [], set()
        print(f"  {b['name']:18s} ", end="", flush=True)
        for kw in KEYWORDS:
            if b.get("quote") == "path":
                q = urllib.parse.quote(kw)
            elif b.get("quote") == "slug":
                q = re.sub(r"[^a-z0-9]+", "-", kw.lower()).strip("-")
            else:
                q = urllib.parse.quote_plus(kw)
            pages = PAGES_PER_KEYWORD if ("{page}" in b["url"] or "{start}" in b["url"]) else 1
            for p in range(1, pages + 1):
                url = b["url"].format(q=q, page=p, start=(p - 1) * b.get("page_size", 25))
                html, how = fetcher.get(url, need_re=b["job_re"].lstrip("^"))
                time.sleep(random.uniform(*REQUEST_PAUSE))
                if not html:
                    errors.append(f"{kw}: {how}")
                    break
                found = _extract(html, url, b["job_re"], kw, b["name"])
                if how in ("requests", "browser"):
                    how_used.add(how)
                    if not found and p == 1:
                        errors.append(f"{kw}: page loaded but no job links "
                                      f"(blocked, or layout changed)")
                elif not found:
                    errors.append(f"{kw}: {how}")
                rows += found
                board_rows += len(found)
                if not found:
                    break
            if len(errors) >= 2 and board_rows == 0:
                errors.append("gave up after 2 failed keywords")
                break
        print(f"{board_rows:4d} listings" + (f"  ({len(errors)} problems)" if errors else ""), flush=True)
        status.append({"source": b["name"], "rows": board_rows,
                       "fetched_with": ", ".join(sorted(how_used)),
                       "problems": "; ".join(errors[:6])})
    return rows, status


# ---------------------------------------------------------------------------
# 2. EURAXESS (same Playwright approach that works in job_search_6.py)
# ---------------------------------------------------------------------------
def run_euraxess():
    print("\n=== [2/3] EURAXESS (Playwright) ===", flush=True)
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print("  playwright not installed - skipped")
        return [], {"source": "EURAXESS", "rows": 0, "problems": "playwright not installed"}
    rows, problems = [], []
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page(user_agent=HEADERS["User-Agent"])
            for kw in EURAXESS_KEYWORDS:
                page.goto("https://euraxess.ec.europa.eu/jobs/search", timeout=60000)
                page.wait_for_load_state("networkidle")
                box = None
                for sel in ['input[name="keywords"]', 'input#edit-keywords', 'input[type="search"]',
                            'input[placeholder*="keyword" i]', 'input[placeholder*="search" i]']:
                    loc = page.locator(sel).first
                    if loc.count() > 0:
                        box = loc
                        break
                if box is None:
                    problems.append(f"{kw}: search box not found")
                    continue
                box.fill(kw)
                box.press("Enter")
                page.wait_for_load_state("networkidle")
                page.wait_for_timeout(1500)
                n_kw = 0
                for pn in range(EURAXESS_PAGES_PER_KEYWORD):
                    if pn > 0:
                        nxt = page.locator('a:has-text("Next")').first
                        if nxt.count() == 0:
                            break
                        nxt.click()
                        page.wait_for_load_state("networkidle")
                        page.wait_for_timeout(1000)
                    links = page.locator('a[href^="/jobs/"]')
                    for i in range(links.count()):
                        href = links.nth(i).get_attribute("href")
                        if not href or not re.match(r"^/jobs/\d+$", href):
                            continue
                        title = links.nth(i).inner_text().strip()
                        if not title:
                            continue
                        try:
                            snippet = links.nth(i).locator(
                                "xpath=ancestor::*[self::article or self::li][1]").inner_text(timeout=1000)
                        except Exception:
                            snippet = title
                        rows.append({"title": title, "employer": "", "location": "",
                                     "url": "https://euraxess.ec.europa.eu" + href,
                                     "keyword": kw, "source": "EURAXESS", "snippet": snippet[:700]})
                        n_kw += 1
                print(f"  '{kw}': {n_kw} listings", flush=True)
            browser.close()
    except Exception as e:
        problems.append(str(e)[:120])
        print(f"  EURAXESS failed: {str(e)[:120]}")
    return rows, {"source": "EURAXESS", "rows": len(rows), "fetched_with": "browser",
                  "problems": "; ".join(problems)}


# ---------------------------------------------------------------------------
# 3. LinkedIn worldwide via JobSpy (rate-limit safe)
# ---------------------------------------------------------------------------
class _JobSpyErrorCatcher(logging.Handler):
    def __init__(self):
        super().__init__(level=logging.ERROR)
        self.messages = []

    def emit(self, record):
        self.messages.append(record.getMessage())


def run_linkedin():
    print("\n=== [3/3] LinkedIn (worldwide) ===", flush=True)
    if not _site_ok("linkedin"):
        print("  skipped in cloud mode (LinkedIn blocks cloud servers - use LinkedIn job-alert emails)")
        return [], {"source": "LinkedIn", "rows": 0, "problems": "off in cloud mode"}
    try:
        from jobspy import scrape_jobs
    except ImportError:
        print("  jobspy not installed - skipped")
        return [], {"source": "LinkedIn", "rows": 0, "problems": "jobspy not installed"}
    if not logging.root.handlers:
        logging.root.addHandler(logging.NullHandler())
    catcher = _JobSpyErrorCatcher()
    logging.getLogger("jobspy").addHandler(catcher)

    rows, problems, last = [], [], 0.0
    for q in LINKEDIN_QUERIES:
        got, attempt = 0, 0
        while True:
            if last:
                time.sleep(max(0, LINKEDIN_MIN_GAP - (time.time() - last)) + random.uniform(2, 8))
            catcher.messages.clear()
            try:
                jobs = scrape_jobs(site_name=["linkedin"], search_term=q,
                                   location=LINKEDIN_LOCATION, results_wanted=LINKEDIN_RESULTS - got,
                                   offset=got, hours_old=LINKEDIN_HOURS_OLD,
                                   proxies=PROXIES or None, verbose=0)
                err = ""
            except Exception as e:
                jobs, err = None, str(e)
            last = time.time()
            n = 0 if jobs is None else len(jobs)
            for _, j in (jobs if n else pd.DataFrame()).iterrows():
                rows.append({"title": str(j.get("title") or ""), "employer": str(j.get("company") or ""),
                             "location": str(j.get("location") or ""),
                             "url": j.get("job_url") or j.get("job_url_direct"),
                             "keyword": q, "source": "LinkedIn",
                             "snippet": f"{j.get('title') or ''} {j.get('company') or ''} {j.get('location') or ''}"})
            got += n
            blocked = bool(re.search(r"\b(429|403)\b|blocked", " ".join(catcher.messages) + " " + err))
            if blocked and got < LINKEDIN_RESULTS and attempt < len(BACKOFF_SECONDS):
                wait = BACKOFF_SECONDS[attempt]
                attempt += 1
                print(f"  rate-limited after {got} rows - waiting {wait}s then resuming "
                      f"({attempt}/{len(BACKOFF_SECONDS)})", flush=True)
                time.sleep(wait)
                continue
            print(f"  query {LINKEDIN_QUERIES.index(q) + 1}: {got} rows"
                  + (" (stopped early: rate-limited)" if blocked else ""), flush=True)
            if blocked:
                problems.append(f"query {LINKEDIN_QUERIES.index(q) + 1} rate-limited")
            break
    logging.getLogger("jobspy").removeHandler(catcher)
    return rows, {"source": "LinkedIn", "rows": len(rows), "fetched_with": "jobspy",
                  "problems": "; ".join(problems)}


# ---------------------------------------------------------------------------
# Clean, classify, score, export
# ---------------------------------------------------------------------------
def load_seen():
    if not os.path.exists(SEEN_URLS_PATH):
        print("History: no history file yet - every posting counts as new this run")
        return set()
    try:
        seen = set(pd.read_csv(SEEN_URLS_PATH)["url"].dropna())
        print(f"History: {len(seen)} previously seen postings loaded")
        return seen
    except Exception as e:
        print(f"!! History file unreadable ({e}) - every posting counts as new")
        return set()


def save_seen(urls):
    tmp = SEEN_URLS_PATH + ".tmp"
    pd.DataFrame({"url": sorted(urls)}).to_csv(tmp, index=False)
    os.replace(tmp, SEEN_URLS_PATH)


def clean(rows):
    df = pd.DataFrame(rows)
    for c in ["title", "employer", "location", "url", "keyword", "source", "snippet"]:
        if c not in df.columns:
            df[c] = ""
    df = df.fillna("")
    df["title"] = (df["title"].astype(str).str.replace(r"\s+", " ", regex=True)
                   .str.replace(r"^(view\s+details|view\s+job|new|featured)\s*[:\-]?\s+", "",
                                case=False, regex=True)
                   .str.strip())
    df = df[(df["title"] != "") & (df["url"] != "")]
    before = len(df)

    # keep the first keyword that found each URL, but remember all of them
    kw = df.groupby("url")["keyword"].agg(lambda s: ", ".join(dict.fromkeys(s)))
    df = df.drop_duplicates(subset="url").copy()
    df["keyword"] = df["url"].map(kw)

    text = df["title"] + " " + df["snippet"]
    df["role"] = df["title"].map(classify_role)
    df.loc[df["role"].isna(), "role"] = text[df["role"].isna()].map(classify_role)
    excluded = (df["title"].map(lambda t: bool(EXCLUDE_RE.search(t)))
                & ~df["title"].map(lambda t: bool(re.search(r"post[\s-]*doc", t, re.I))))
    # EURAXESS: "First Stage Researcher (R1)" with no R2/R3 = PhD-level post
    r1_only = (df["snippet"].str.contains(r"First Stage Researcher \(R1\)", regex=True)
               & ~df["snippet"].str.contains(r"\(R[234]\)", regex=True))
    excluded = excluded | r1_only
    n_excl, n_norole = int(excluded.sum()), int((df["role"].isna() & ~excluded).sum())
    df = df[~excluded & df["role"].notna()].copy()

    text = df["title"] + " " + df["snippet"]
    # title hits count double: a hydrology postdoc beats a page that merely mentions water
    df["score"] = df["title"].map(field_score) * 2 + df["snippet"].map(field_score)
    df["fit"] = df["score"].map(lambda s: fit_label(s / 2))
    df["country"] = (df["location"] + " " + text).map(find_country)
    blank = df["country"] == ""
    df.loc[blank, "country"] = df.loc[blank, "source"].map(SOURCE_DEFAULT_COUNTRY).fillna("")
    df["deadline"] = df["snippet"].map(find_deadline)

    # Same advert on several boards -> keep one, preferring the copy with
    # the most info, and list every board it appeared on. Long, specific
    # titles are matched on title alone (employer names differ between
    # boards: "UM6P" vs "Mohammed VI Polytechnic University"); short
    # generic titles ("Postdoctoral Research Associate") also need the
    # employer to match.
    t_norm = df["title"].str.lower().str.replace(r"\W+", " ", regex=True).str.strip()
    e_norm = df["employer"].str.lower().str.replace(r"\W+", " ", regex=True).str.strip()
    df["_k"] = t_norm.where(t_norm.str.len() >= 35, t_norm + "|" + e_norm)
    df["_info"] = ((df["employer"] != "").astype(int) + (df["deadline"] != "").astype(int)
                   + (~df["country"].str.contains("likely|^$", regex=True)).astype(int))
    seen_on = df.groupby("_k")["source"].agg(lambda s: ", ".join(dict.fromkeys(s)))
    df = df.sort_values("_info", ascending=False).drop_duplicates("_k")
    df["source"] = df["_k"].map(seen_on)
    df = df.drop(columns=["_k", "_info"])

    df = df[df["score"] > 0]
    print(f"Rows: {before} -> {len(df)} "
          f"(dropped {n_excl} PhD/chair/non-academic, {n_norole} with no target role, "
          f"duplicates and zero-match adverts)")
    return df


def export(df, status_rows, output_path=OUTPUT_XLSX):
    print(f"\n=== Writing {output_path} ===")
    seen = load_seen()
    df = df.copy()
    df["is_new"] = ~df["url"].isin(seen)
    fit_rank = {"Strong": 0, "Good": 1, "Possible": 2, "Weak": 3}
    df["_r"] = df["fit"].map(fit_rank)
    df = df.sort_values(["is_new", "_r", "score"], ascending=[False, True, False]).drop(columns="_r")
    cols = ["title", "employer", "country", "location", "role", "fit", "score",
            "deadline", "is_new", "url", "source", "keyword", "snippet"]
    df = df[cols]
    best = df[df["fit"].isin(["Strong", "Good"])]
    post = df[df["role"].isin(["Postdoc", "Research Fellow"])]
    fac = df[df["role"].isin(["Assistant Professor", "Lecturer", "Associate Professor"])]
    src = pd.DataFrame(status_rows)

    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as w:
            best.to_excel(w, sheet_name="Best matches", index=False)
            post.to_excel(w, sheet_name="Postdoc & Fellow", index=False)
            fac.to_excel(w, sheet_name="Faculty", index=False)
            df.to_excel(w, sheet_name="All", index=False)
            src.to_excel(w, sheet_name="Sources", index=False)
    except PermissionError:
        print(f"!! Could not write {output_path} - it's probably open in Excel. "
              f"Close it and run again. (History NOT updated, so nothing is lost.)")
        return -1
    _format(output_path)
    save_seen(seen | set(df["url"]))
    new_best = int(best["is_new"].sum())
    print(f"Saved: {len(best)} best matches ({new_best} new) | {len(post)} postdoc/fellow | "
          f"{len(fac)} faculty | {len(df)} total")
    print("By role:", ", ".join(f"{k} {v}" for k, v in df["role"].value_counts().items()))
    top_c = df["country"].replace("", "unknown").value_counts().head(8)
    print("Top countries:", ", ".join(f"{k} {v}" for k, v in top_c.items()))
    return new_best


def _format(path):
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = load_workbook(path)
    hf, hfill = Font(name="Arial", bold=True, color="FFFFFF", size=11), PatternFill("solid", fgColor="305496")
    bf = Font(name="Arial", size=10)
    lf = Font(name="Arial", size=10, color="0563C1", underline="single")
    newf = PatternFill("solid", fgColor="C6EFCE")
    fit_fill = {"Strong": PatternFill("solid", fgColor="63BE7B"), "Good": PatternFill("solid", fgColor="FFEB84")}
    widths = {"title": 65, "employer": 30, "country": 16, "location": 24, "role": 18, "fit": 9,
              "score": 7, "deadline": 14, "is_new": 8, "url": 40, "source": 16, "keyword": 22,
              "snippet": 60, "rows": 8, "fetched_with": 16, "problems": 80}
    for ws in wb.worksheets:
        idx = {}
        for c in ws[1]:
            c.font, c.fill = hf, hfill
            ws.column_dimensions[get_column_letter(c.column)].width = widths.get(c.value, 18)
            idx[c.value] = c.column - 1
        ws.freeze_panes = "B2"
        ws.auto_filter.ref = ws.dimensions
        for row in ws.iter_rows(min_row=2):
            new = "is_new" in idx and row[idx["is_new"]].value
            for c in row:
                c.font = bf
                c.alignment = Alignment(vertical="top")
                if new:
                    c.fill = newf
            if "fit" in idx and row[idx["fit"]].value in fit_fill:
                row[idx["fit"]].fill = fit_fill[row[idx["fit"]].value]
            if "url" in idx and str(row[idx["url"]].value or "").startswith("http"):
                row[idx["url"]].hyperlink = row[idx["url"]].value
                row[idx["url"]].font = lf
    wb.save(path)


def notify_and_open(new_best):
    if CLOUD:
        return
    try:
        from plyer import notification
        notification.notify(title="Global academic search updated",
                            message=f"{new_best} new strong/good matches.", timeout=10)
    except Exception:
        pass
    try:
        os.startfile(OUTPUT_XLSX)
    except Exception:
        print(f"Open manually: {OUTPUT_XLSX}")


def main():
    t0 = time.time()
    fetcher = Fetcher()
    try:
        board_rows, status = run_boards(fetcher)
    finally:
        fetcher.close()
    eu_rows, eu_status = run_euraxess()
    li_rows, li_status = run_linkedin()
    status += [eu_status, li_status]

    all_rows = board_rows + eu_rows + li_rows
    print(f"\n=== SCRAPE DONE in {int((time.time() - t0) / 60)} min: {len(all_rows)} raw listings ===")
    if not all_rows:
        print("Nothing found - check your internet connection / the Sources messages above.")
        return
    df = clean(all_rows)
    res = export(df, status)
    if res >= 0:
        notify_and_open(res)


if __name__ == "__main__":
    main()

# Weekly is plenty for academic adverts (they stay open for weeks):
#   run_academic_search.bat:
#       call conda activate jobcrawler
#       python "D:\Python_automates\Global\academic_search_global.py"
#   schtasks /create /tn "Global Academic Search" /tr "D:\Python_automates\Global\run_academic_search.bat" /sc weekly /d MON /st 09:50
