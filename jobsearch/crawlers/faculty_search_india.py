"""
faculty_search_india.py
-----------------------
Crawls Indian institutes (IITs, NITs, IISc/IISERs, central & private
universities) plus Naukri/LinkedIn/Indeed for FACULTY openings in:
    Civil Engineering, Environmental Engineering/Science,
    Climate Change & Adaptation, Water/Hydrology, Geoinformatics/RS.

How the institute crawl works (no per-site code needed):
  1. Opens each institute's homepage (list in INSTITUTES below).
  2. Finds its Recruitment / Careers / Jobs links (and one level deeper,
     e.g. Careers -> "Faculty Recruitment").
  3. On those pages, picks out faculty adverts (assistant/associate
     professor, rolling advertisement, faculty recruitment...) and drops
     non-teaching / JRF / project posts.
  4. Tags each advert with the disciplines it mentions (Civil,
     Environmental, Climate, Water/Hydrology, Geo/RS). IIT/NIT "rolling
     advertisements" usually cover ALL departments, so those are kept and
     marked "General (all depts)" - open them and check the Civil / Env
     section.
  If a site is JavaScript-heavy, it retries with Playwright (headless
  Chrome), which you already have installed for the EURAXESS crawler.

RECENT ADVERTS ONLY (Nov 2026): old adverts (e.g. 2023/2024), adverts whose
last date has passed, results / selection lists of past recruitments,
non-faculty posts and news items are removed - see MAX_AGE_DAYS below.

Output: ONE file, results_faculty_india.xlsx
  - "Relevant"    : faculty adverts matching your disciplines + general
                    all-department faculty calls. New ones green, on top.
  - "All Faculty Ads": every faculty advert found
  - "Institutes"  : the list of colleges checked, which recruitment pages
                    were found, how many adverts, and any errors - so you
                    can see at a glance which colleges are hiring.

NOTE: tested with local sample pages; live sites could not be reached from
Claude's side. Institute websites change often, so if a college shows
"no recruitment page found" in the Institutes tab, paste its real faculty
recruitment URL into RECRUITMENT_PAGES and it'll be used directly.

Install:
    pip install -U python-jobspy pandas openpyxl plyer requests beautifulsoup4 playwright
    playwright install chromium
"""

import datetime as dt
import os
import re
import time
import urllib.parse
from concurrent.futures import ThreadPoolExecutor, as_completed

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
# INSTITUTES - (name, type, homepage). Add/remove freely.
# ---------------------------------------------------------------------------
INSTITUTES = [
    # IISc / IITs
    ("IISc Bangalore", "IISc", "https://iisc.ac.in"),
    ("IIT Bombay", "IIT", "https://www.iitb.ac.in"),
    ("IIT Delhi", "IIT", "https://home.iitd.ac.in"),
    ("IIT Madras", "IIT", "https://www.iitm.ac.in"),
    ("IIT Kanpur", "IIT", "https://www.iitk.ac.in"),
    ("IIT Kharagpur", "IIT", "https://www.iitkgp.ac.in"),
    ("IIT Roorkee", "IIT", "https://www.iitr.ac.in"),
    ("IIT Guwahati", "IIT", "https://www.iitg.ac.in"),
    ("IIT Hyderabad", "IIT", "https://www.iith.ac.in"),
    ("IIT (BHU) Varanasi", "IIT", "https://www.iitbhu.ac.in"),
    ("IIT (ISM) Dhanbad", "IIT", "https://www.iitism.ac.in"),
    ("IIT Gandhinagar", "IIT", "https://iitgn.ac.in"),
    ("IIT Ropar", "IIT", "https://www.iitrpr.ac.in"),
    ("IIT Bhubaneswar", "IIT", "https://www.iitbbs.ac.in"),
    ("IIT Indore", "IIT", "https://www.iiti.ac.in"),
    ("IIT Mandi", "IIT", "https://www.iitmandi.ac.in"),
    ("IIT Patna", "IIT", "https://www.iitp.ac.in"),
    ("IIT Jodhpur", "IIT", "https://www.iitj.ac.in"),
    ("IIT Tirupati", "IIT", "https://www.iittp.ac.in"),
    ("IIT Palakkad", "IIT", "https://iitpkd.ac.in"),
    ("IIT Bhilai", "IIT", "https://www.iitbhilai.ac.in"),
    ("IIT Dharwad", "IIT", "https://www.iitdh.ac.in"),
    ("IIT Goa", "IIT", "https://www.iitgoa.ac.in"),
    ("IIT Jammu", "IIT", "https://www.iitjammu.ac.in"),
    # NITs
    ("NIT Tiruchirappalli", "NIT", "https://www.nitt.edu"),
    ("NIT Karnataka Surathkal", "NIT", "https://www.nitk.ac.in"),
    ("NIT Warangal", "NIT", "https://www.nitw.ac.in"),
    ("NIT Rourkela", "NIT", "https://www.nitrkl.ac.in"),
    ("NIT Calicut", "NIT", "https://nitc.ac.in"),
    ("VNIT Nagpur", "NIT", "https://vnit.ac.in"),
    ("MNIT Jaipur", "NIT", "https://www.mnit.ac.in"),
    ("MNNIT Allahabad", "NIT", "https://www.mnnit.ac.in"),
    ("MANIT Bhopal", "NIT", "https://www.manit.ac.in"),
    ("NIT Durgapur", "NIT", "https://nitdgp.ac.in"),
    ("NIT Jamshedpur", "NIT", "https://www.nitjsr.ac.in"),
    ("NIT Patna", "NIT", "https://www.nitp.ac.in"),
    ("NIT Kurukshetra", "NIT", "https://nitkkr.ac.in"),
    ("NIT Jalandhar", "NIT", "https://www.nitj.ac.in"),
    ("NIT Hamirpur", "NIT", "https://nith.ac.in"),
    ("NIT Srinagar", "NIT", "https://nitsri.ac.in"),
    ("NIT Silchar", "NIT", "https://www.nits.ac.in"),
    ("NIT Raipur", "NIT", "https://www.nitrr.ac.in"),
    ("SVNIT Surat", "NIT", "https://www.svnit.ac.in"),
    ("NIT Delhi", "NIT", "https://nitdelhi.ac.in"),
    ("NIT Uttarakhand", "NIT", "https://nituk.ac.in"),
    # IISERs / research-teaching institutes with earth/climate depts
    ("IISER Pune", "IISER", "https://www.iiserpune.ac.in"),
    ("IISER Kolkata", "IISER", "https://www.iiserkol.ac.in"),
    ("IISER Bhopal", "IISER", "https://www.iiserb.ac.in"),
    ("IISER Mohali", "IISER", "https://www.iisermohali.ac.in"),
    ("TERI School of Advanced Studies", "Deemed", "https://www.terisas.ac.in"),
    ("IIEST Shibpur", "Institute of National Importance", "https://www.iiests.ac.in"),
    ("CEPT University", "Private", "https://cept.ac.in"),
    # Central / state universities
    ("Jawaharlal Nehru University", "Central Univ", "https://www.jnu.ac.in"),
    ("Banaras Hindu University", "Central Univ", "https://www.bhu.ac.in"),
    ("Aligarh Muslim University", "Central Univ", "https://www.amu.ac.in"),
    ("Jamia Millia Islamia", "Central Univ", "https://www.jmi.ac.in"),
    ("University of Delhi", "Central Univ", "https://www.du.ac.in"),
    ("Delhi Technological University", "State Univ", "https://dtu.ac.in"),
    ("Anna University", "State Univ", "https://www.annauniv.edu"),
    ("Jadavpur University", "State Univ", "https://jadavpuruniversity.in"),
    # Private universities
    ("BITS Pilani", "Private", "https://www.bits-pilani.ac.in"),
    ("Thapar Institute", "Private", "https://www.thapar.edu"),
    ("VIT Vellore", "Private", "https://vit.ac.in"),
    ("Manipal Academy of Higher Education", "Private", "https://manipal.edu"),
    ("SRM Institute of Science and Technology", "Private", "https://www.srmist.edu.in"),
    ("Shiv Nadar University", "Private", "https://snu.edu.in"),
    ("Amity University", "Private", "https://www.amity.edu"),
    ("Ashoka University", "Private", "https://www.ashoka.edu.in"),
    ("Azim Premji University", "Private", "https://azimpremjiuniversity.edu.in"),
    ("Plaksha University", "Private", "https://plaksha.edu.in"),
]

# Optional: exact recruitment pages, used INSTEAD of auto-discovery for that
# institute. Fill this in for any college the Institutes tab says it
# couldn't find a recruitment page for. Example:
#   "IIT Madras": ["https://facapp.iitm.ac.in/"],
RECRUITMENT_PAGES = {
}

# Naukri / LinkedIn / Indeed searches (private colleges advertise heavily here)
JOBSPY_TERMS = [
    "Assistant Professor Civil Engineering",
    "Assistant Professor Environmental Engineering",
    "Assistant Professor Environmental Science",
    "Assistant Professor Climate Change",
    "Faculty Civil Engineering",
    "Faculty Environmental Engineering",
]
JOBSPY_SITES = ["naukri", "linkedin", "indeed"]
RESULTS_PER_TERM = 25
HOURS_OLD = 24 * 45

# ---------------------------------------------------------------------------
# Matching rules
# ---------------------------------------------------------------------------
CAREERS_LINK_RE = re.compile(
    r"recruit|career|\bjobs?\b|vacanc|employment|opportunit|join\s+us|"
    r"work\s+with\s+us|advertisement|faculty\s+position|openings",
    re.I,
)
FACULTY_RE = re.compile(
    r"assistant\s+professor|associate\s+professor|\bprofessor|faculty|"
    r"teaching\s+position|\blecturer|rolling\s+advert",
    re.I,
)
RECRUIT_RE = re.compile(
    r"recruit|advertisement|\badvt\b|vacanc|position|opening|appl(y|ication)|"
    r"rolling|post\s+of|walk[\s-]*in|invit|hiring|career|notification",
    re.I,
)
EXCLUDE_RE = re.compile(
    r"non[\s-]*teaching|junior\s+research\s+fellow|\bjrf\b|\bsrf\b|"
    r"project\s+(assistant|associate|staff|engineer|scientist)|research\s+associate|"
    r"tender|admission|\bphd\s+(admission|programme|program)|guest\s+house|"
    r"faculty\s+(directory|profile|list|members)|our\s+faculty|faculty\s+&\s+staff",
    re.I,
)
DISCIPLINES = {
    "Civil": r"civil",
    "Environmental": r"environment",
    "Climate": r"climate|adaptation",
    "Water/Hydrology": r"water\s+resource|hydrolog|hydraulic|hydro",
    "Geo/RS": r"geoinformatic|geo-informatic|remote\s+sensing|geospatial|\bgis\b|earth\s+science",
    "Sustainability": r"sustainab|disaster",
}
GENERAL_RE = re.compile(r"rolling|all\s+(the\s+)?departments|various\s+departments|"
                        r"faculty\s+recruitment|faculty\s+positions|recruitment\s+of\s+faculty", re.I)

# ---------------------------------------------------------------------------
# Recency filter - keep only CURRENT openings
# ---------------------------------------------------------------------------
# Each advert's dates are read from its title, surrounding text and link
# (e.g. "Last date: 15.12.2026", "Advt. No. 01/2024", ".../uploads/2023/...").
#  - a deadline (last date / closing date / on or before ...) that has
#    passed -> dropped
#  - otherwise the newest date found must be within MAX_AGE_DAYS
#  - "rolling" adverts (open all year) get ROLLING_MAX_AGE_DAYS
#  - no date in the text -> the file's "Last-Modified" date from the
#    web server is checked; if still unknown the advert is kept but marked
#    "Undated - check" and listed last (set DROP_UNDATED = True to drop them)
MAX_AGE_DAYS = 180
ROLLING_MAX_AGE_DAYS = 365
DROP_UNDATED = False

# Not openings at all: results / selection lists of past recruitments,
# non-faculty posts, archive pages and news items.
NOT_OPENING_RE = re.compile(
    r"result|short[\s-]*list|selected\s+(candidate|applicant)|provisionally\s+selected|"
    r"list\s+of\s+(candidate|applicant|eligible|selected)|interview\s+schedule|"
    r"call\s+(letter|for\s+(the\s+)?(personal\s+)?interview)|answer\s+key|"
    r"non[\s-]*faculty|archive|\bold\b|expired|closed|"
    r"congratulat|felicitat|award|condolence|obituary|webinar|workshop|conference|symposium",
    re.I,
)

MAX_CAREERS_PAGES = 5      # per institute, from the homepage
MAX_SUBPAGES = 4           # extra pages one level deeper
REQUEST_TIMEOUT = 25
WORKERS = 8
USE_PLAYWRIGHT_FALLBACK = True

SCRIPT_DIR = os.getenv("JOBSEARCH_OUT_DIR") or os.path.dirname(os.path.abspath(__file__))
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, "results_faculty_india.xlsx")
SEEN_URLS_PATH = os.path.join(SCRIPT_DIR, "seen_urls_faculty.csv")

HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"),
    "Accept-Language": "en-US,en;q=0.9",
}


# ---------------------------------------------------------------------------
# Fetching
# ---------------------------------------------------------------------------
def requests_fetch(url):
    """Returns (final_url, html) or raises. Many .ac.in sites have broken
    certificate chains, so on an SSL error we retry without verification
    (read-only fetch of a public page)."""
    import requests
    import urllib3
    try:
        r = requests.get(url, headers=HEADERS, timeout=REQUEST_TIMEOUT)
    except requests.exceptions.SSLError:
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
        r = requests.get(url, headers=HEADERS, timeout=REQUEST_TIMEOUT, verify=False)
    r.raise_for_status()
    ctype = r.headers.get("Content-Type", "")
    if "html" not in ctype and "text" not in ctype:
        return r.url, ""  # PDF etc. - nothing to parse
    r.encoding = r.apparent_encoding or r.encoding
    return r.url, r.text


def make_playwright_fetch(page):
    def _fetch(url):
        resp = page.goto(url, timeout=45000, wait_until="domcontentloaded")
        try:
            page.wait_for_load_state("networkidle", timeout=10000)
        except Exception:
            pass
        if resp is not None and resp.status >= 400:
            raise RuntimeError(f"HTTP {resp.status}")
        return page.url, page.content()
    return _fetch


# ---------------------------------------------------------------------------
# Parsing helpers
# ---------------------------------------------------------------------------
def _soup(html):
    from bs4 import BeautifulSoup
    return BeautifulSoup(html, "html.parser")


def _links(soup, base_url):
    out = []
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if href.startswith(("mailto:", "javascript:", "tel:", "#")):
            continue
        absu = urllib.parse.urljoin(base_url, href).split("#")[0]
        text = a.get_text(" ", strip=True)
        parent = a.find_parent(["li", "tr", "p", "td", "h3", "h4"])
        ctx = parent.get_text(" ", strip=True) if parent else text
        if len(ctx) > 400:
            ctx = text
        out.append((absu, text, ctx))
    return out


def _site_key(url):
    host = urllib.parse.urlparse(url).netloc.lower().split(":")[0]
    parts = host.split(".")
    # e.g. home.iitd.ac.in -> iitd.ac.in ; www.nitt.edu -> nitt.edu
    if len(parts) >= 3 and parts[-2] in ("ac", "edu", "gov", "res", "co"):
        return ".".join(parts[-3:])
    return ".".join(parts[-2:])


def disciplines_in(text):
    hits = [name for name, pat in DISCIPLINES.items() if re.search(pat, text or "", re.I)]
    return ", ".join(hits)


def _is_faculty_ad(text, href):
    blob = f"{text} {urllib.parse.unquote(href)}"
    if EXCLUDE_RE.search(blob) or NOT_OPENING_RE.search(blob):
        return False
    if re.search(r"assistant\s+professor|associate\s+professor|rolling\s+advert", blob, re.I):
        return True
    return bool(FACULTY_RE.search(blob) and RECRUIT_RE.search(blob))


# ---------------------------------------------------------------------------
# Date detection
# ---------------------------------------------------------------------------
_MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}
_MON = r"(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?"
_DATE_PATTERNS = [
    # 15.12.2026 / 15-12-2026 / 15/12/2026  (Indian day-first)
    (re.compile(r"\b(\d{1,2})[./-](\d{1,2})[./-](20\d{2})\b"), "dmy"),
    # 2026-12-15
    (re.compile(r"\b(20\d{2})-(\d{1,2})-(\d{1,2})\b"), "ymd"),
    # 15th December 2026 / 15 Dec, 2026
    (re.compile(r"\b(\d{1,2})(?:st|nd|rd|th)?\s+" + _MON + r",?\s+(20\d{2})\b", re.I), "dMy"),
    # December 15, 2026
    (re.compile(r"\b" + _MON + r"\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(20\d{2})\b", re.I), "Mdy"),
    # December 2026 (no day)
    (re.compile(r"\b" + _MON + r",?\s+(20\d{2})\b", re.I), "My"),
]
_DEADLINE_KW = re.compile(
    r"(last\s+date|closing\s+date|deadline|on\s+or\s+before|apply\s+(by|before)|"
    r"\btill\b|\buntil\b|extended\s+(up\s*)?to|due\s+date)[^0-9a-z]{0,6}[a-z ]{0,35}[^0-9a-z]{0,6}$",
    re.I,
)
_YEAR_RE = re.compile(r"(?<![\d])(20(1\d|2\d))(?:\s*[-/–]\s*(\d{2}))?(?![\d])")
ROLLING_RE = re.compile(r"rolling|open\s+(throughout|all\s+(the\s+)?year)", re.I)


def _mk(y, m, d):
    try:
        return dt.date(int(y), int(m), int(d))
    except ValueError:
        return None


def find_dates(text):
    """Returns (deadlines, other_dates, years) found in text."""
    text = text or ""
    deadlines, dates, spans = [], [], []
    for rx, kind in _DATE_PATTERNS:
        for m in rx.finditer(text):
            if any(a <= m.start() < b for a, b in spans):
                continue                      # already matched by a fuller pattern
            g = m.groups()
            if kind == "dmy":
                d = _mk(g[2], g[1], g[0])
            elif kind == "ymd":
                d = _mk(g[0], g[1], g[2])
            elif kind == "dMy":
                d = _mk(g[2], _MONTHS[g[1][:3].lower()], g[0])
            elif kind == "Mdy":
                d = _mk(g[2], _MONTHS[g[0][:3].lower()], g[1])
            else:
                d = _mk(g[1], _MONTHS[g[0][:3].lower()], 15)
            if not d or not (2010 <= d.year <= 2035):
                continue
            spans.append((m.start(), m.end()))
            before = text[max(0, m.start() - 45):m.start()]
            is_deadline = bool(_DEADLINE_KW.search(before)) and not re.search(
                r"(posted|dated|published|issued|w\.?e\.?f)\W*$", before, re.I)
            (deadlines if is_deadline else dates).append(d)
    years = []
    for m in _YEAR_RE.finditer(text):
        y = int(m.group(1))
        if m.group(3):                         # academic year "2025-26" -> 2026
            y2 = 2000 + int(m.group(3))
            if y2 == y + 1:
                y = y2
        years.append(y)
    return deadlines, dates, years


def judge_recency(text, today=None):
    """-> (keep: bool|None, date or None, basis str). None = undated."""
    today = today or dt.date.today()
    rolling = bool(ROLLING_RE.search(text or ""))
    max_age = ROLLING_MAX_AGE_DAYS if rolling else MAX_AGE_DAYS
    cutoff = today - dt.timedelta(days=max_age)
    deadlines, dates, years = find_dates(text)
    if deadlines:
        d = max(deadlines)
        if d < today:
            return False, d, f"deadline passed ({d:%d %b %Y})"
        return True, d, f"open until {d:%d %b %Y}"
    dates = [d for d in dates if d <= today + dt.timedelta(days=60)]
    if dates:
        d = max(dates)
        return (d >= cutoff), d, f"dated {d:%d %b %Y}" + (" (rolling)" if rolling else "")
    years = [y for y in years if y <= today.year + 1]
    if years:
        y = max(years)
        return (y >= cutoff.year), dt.date(y, 1, 1), f"year {y} in advert" + (" (rolling)" if rolling else "")
    return None, None, "no date found"


def last_modified(url):
    """Web server's Last-Modified date for a file/page, or None."""
    import requests
    from email.utils import parsedate_to_datetime
    try:
        r = requests.head(url, headers=HEADERS, timeout=12, allow_redirects=True)
    except requests.exceptions.SSLError:
        try:
            r = requests.head(url, headers=HEADERS, timeout=12, allow_redirects=True, verify=False)
        except Exception:
            return None
    except Exception:
        return None
    lm = r.headers.get("Last-Modified")
    try:
        return parsedate_to_datetime(lm).date() if lm else None
    except Exception:
        return None


def apply_recency(items):
    """Adds advert_date / date_basis / freshness to each item and drops old ones."""
    today = dt.date.today()
    kept, dropped, undated = [], {"old": 0, "expired": 0}, []
    for it in items:
        text = it.pop("_date_text", "") or ""
        if it.get("source") != "institute site":
            # job boards: posting date from the board (already limited by HOURS_OLD)
            d = it.get("_posted")
            it["advert_date"] = d if isinstance(d, dt.date) else None
            it["date_basis"] = f"posted {d:%d %b %Y}" if isinstance(d, dt.date) else "job board (recent)"
            it["freshness"] = "Recent"
            kept.append(it)
            continue
        keep, d, basis = judge_recency(text, today)
        it["advert_date"], it["date_basis"] = d, basis
        if keep is None:
            undated.append(it)
        elif keep:
            it["freshness"] = "Open" if basis.startswith("open until") else "Recent"
            kept.append(it)
        else:
            dropped["expired" if "passed" in basis else "old"] += 1

    # undated: ask the web server when the file/page was last changed
    if undated:
        with ThreadPoolExecutor(max_workers=WORKERS) as ex:
            lms = list(ex.map(lambda it: last_modified(it["url"]), undated))
        cutoff = today - dt.timedelta(days=MAX_AGE_DAYS)
        for it, lm in zip(undated, lms):
            rolling_cut = today - dt.timedelta(days=ROLLING_MAX_AGE_DAYS)
            lim = rolling_cut if ROLLING_RE.search(it["title"]) else cutoff
            if lm and lm >= lim:
                it.update(advert_date=lm, date_basis=f"file updated {lm:%d %b %Y}", freshness="Recent")
                kept.append(it)
            elif lm:
                dropped["old"] += 1
            elif not DROP_UNDATED:
                it.update(freshness="Undated - check")
                kept.append(it)
            else:
                dropped["old"] += 1
    print(f"Recency filter: kept {len(kept)}, dropped {dropped['old']} old and "
          f"{dropped['expired']} past-deadline adverts "
          f"(window: {MAX_AGE_DAYS} days, rolling ads {ROLLING_MAX_AGE_DAYS} days)")
    return kept


# ---------------------------------------------------------------------------
# Per-institute crawl
# ---------------------------------------------------------------------------
def crawl_institute(name, itype, home, fetch):
    status = {"institute": name, "type": itype, "homepage": home,
              "pages_checked": "", "faculty_ads_found": 0, "matching_ads": 0,
              "status": ""}
    items = []
    site = _site_key(home)

    # Step 1: decide which recruitment pages to read
    if name in RECRUITMENT_PAGES:
        start_pages = list(RECRUITMENT_PAGES[name])
    else:
        try:
            final_home, html = fetch(home)
        except Exception as e:
            status["status"] = f"homepage failed: {str(e)[:100]}"
            return items, status
        links = _links(_soup(html), final_home)
        if len(links) < 15:
            status["status"] = "homepage had very few links (JS site?)"
            status["_needs_browser"] = True
        cands, seen_c = [], set()
        for u, text, _ in links:
            blob = f"{text} {u}"
            if not CAREERS_LINK_RE.search(blob) or u in seen_c:
                continue
            if EXCLUDE_RE.search(text) or re.search(r"facebook|twitter|linkedin|youtube|instagram", u, re.I):
                continue
            # stay on the institute's own domain, unless the link text is an
            # explicit faculty-recruitment portal (some use external portals)
            if _site_key(u) != site and not re.search(r"faculty", text, re.I):
                continue
            seen_c.add(u)
            score = 2 * bool(re.search(r"faculty", blob, re.I)) + bool(re.search(r"recruit", blob, re.I))
            cands.append((score, u))
        cands.sort(key=lambda x: -x[0])
        start_pages = [u for _, u in cands[:MAX_CAREERS_PAGES]]
        # The homepage itself often lists "Faculty recruitment" news items
        items += _harvest(name, itype, final_home, links)
        if not start_pages:
            status["status"] = status["status"] or "no recruitment page found on homepage"

    # Step 2: read those pages, plus one level deeper for faculty subpages
    checked, queue, visited = [], list(start_pages), set()
    sub_budget = MAX_SUBPAGES
    while queue:
        u = queue.pop(0)
        if u in visited:
            continue
        visited.add(u)
        if re.search(r"\.(pdf|docx?|xlsx?|zip)$", u, re.I):
            continue
        try:
            final_u, html = fetch(u)
        except Exception as e:
            checked.append(f"{u} (failed: {str(e)[:60]})")
            continue
        checked.append(final_u)
        if not html:
            continue
        soup = _soup(html)
        links = _links(soup, final_u)
        items += _harvest(name, itype, final_u, links)

        # page-level item: the page itself is a faculty recruitment page
        page_title = (soup.title.get_text(" ", strip=True) if soup.title else "") or final_u
        h = soup.find(["h1", "h2"])
        heading = h.get_text(" ", strip=True) if h else ""
        body = soup.get_text(" ", strip=True)
        page_label = f"{page_title} {heading} {urllib.parse.unquote(final_u)}"
        if re.search(r"faculty|professor", f"{page_title} {heading}", re.I) and RECRUIT_RE.search(body) \
                and not NOT_OPENING_RE.search(page_label) and not EXCLUDE_RE.search(page_label):
            # dates: page heading/URL first (e.g. "Faculty Recruitment 2024"),
            # then the page body
            items.append(_row(name, itype, f"[Recruitment page] {heading or page_title}",
                              final_u, final_u, body[:20000],
                              date_text=f"{page_label} {body[:20000]}"))

        if sub_budget > 0:
            for lu, text, _ in links:
                if lu in visited or _site_key(lu) != site and not re.search(r"faculty", text, re.I):
                    continue
                if re.search(r"faculty", text, re.I) and re.search(r"recruit|position|opening|career|job", f"{text} {lu}", re.I) \
                        and not EXCLUDE_RE.search(text) and not NOT_OPENING_RE.search(f"{text} {lu}") \
                        and not re.search(r"\.pdf$", lu, re.I):
                    queue.append(lu)
                    sub_budget -= 1
                    if sub_budget == 0:
                        break

    status["pages_checked"] = "\n".join(checked)
    uniq = {it["url"]: it for it in items}
    items = list(uniq.values())
    status["faculty_ads_found"] = len(items)
    status["matching_ads"] = sum(1 for it in items if it["disciplines"])
    if items:
        status["status"] = "ok"
    elif not status["status"]:
        status["status"] = "recruitment pages found, but no current faculty adverts detected"
    return items, status


def _row(name, itype, title, url, found_on, text_for_tags, date_text=None):
    disc = disciplines_in(text_for_tags)
    general = bool(GENERAL_RE.search(title or "")) or title.startswith("[Recruitment page]")
    return {
        "institute": name, "type": itype, "title": (title or "")[:300],
        "disciplines": disc,
        "scope": "Discipline match" if disc else ("General (all depts) - check Civil/Env" if general else "Other dept"),
        "url": url, "found_on": found_on, "source": "institute site",
        "_date_text": date_text if date_text is not None else text_for_tags,
    }


def _harvest(name, itype, page_url, links):
    out = []
    for u, text, ctx in links:
        if not _is_faculty_ad(ctx, u):
            continue
        title = text if len(text) >= 15 else ctx
        out.append(_row(name, itype, title, u, page_url, f"{ctx} {urllib.parse.unquote(u)}"))
    return out


def run_institutes():
    print(f"\n=== [1/2] Crawling {len(INSTITUTES)} institutes ===")
    try:
        import requests  # noqa: F401
        from bs4 import BeautifulSoup  # noqa: F401
    except ImportError:
        print("Run: pip install requests beautifulsoup4")
        return [], []

    all_items, statuses = [], {}
    with ThreadPoolExecutor(max_workers=WORKERS) as ex:
        futs = {ex.submit(crawl_institute, n, t, h, requests_fetch): n for n, t, h in INSTITUTES}
        for f in as_completed(futs):
            n = futs[f]
            try:
                items, st = f.result()
            except Exception as e:
                items, st = [], {"institute": n, "status": f"crashed: {e}"}
            all_items += items
            statuses[n] = st
            print(f"  {n:40s} {st.get('faculty_ads_found', 0):3d} ads  | {st.get('status', '')}")

    # Retry weak results in a real browser
    retry = [(n, t, h) for n, t, h in INSTITUTES
             if statuses[n].get("faculty_ads_found", 0) == 0
             and (statuses[n].get("_needs_browser") or "failed" in statuses[n].get("status", "")
                  or "no recruitment page" in statuses[n].get("status", ""))]
    if retry and USE_PLAYWRIGHT_FALLBACK:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            print("(Playwright not installed - skipping browser retry)")
            retry = []
        if retry:
            print(f"\n  Retrying {len(retry)} institutes with a headless browser...")
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                ctx = browser.new_context(user_agent=HEADERS["User-Agent"], ignore_https_errors=True)
                page = ctx.new_page()
                pw_fetch = make_playwright_fetch(page)
                for n, t, h in retry:
                    try:
                        items, st = crawl_institute(n, t, h, pw_fetch)
                        st["status"] = f"(browser) {st['status']}"
                    except Exception as e:
                        items, st = [], {**statuses[n], "status": f"browser retry failed: {str(e)[:80]}"}
                    all_items += items
                    statuses[n] = st
                    print(f"  {n:40s} {st.get('faculty_ads_found', 0):3d} ads  | {st.get('status', '')}")
                browser.close()

    status_rows = []
    for n, t, h in INSTITUTES:
        st = statuses.get(n, {})
        st.pop("_needs_browser", None)
        status_rows.append({"institute": n, "type": t, "homepage": h, **st})
    print(f"Institute crawl: {len(all_items)} faculty adverts")
    return all_items, status_rows


# ---------------------------------------------------------------------------
# 2. Job boards via JobSpy
# ---------------------------------------------------------------------------
def run_jobspy():
    print("\n=== [2/2] Naukri / LinkedIn / Indeed ===")
    try:
        from jobspy import scrape_jobs
    except ImportError:
        print("jobspy not installed. Run: pip install -U python-jobspy")
        return []
    rows = []
    for site in JOBSPY_SITES:
        if not _site_ok(site):
            continue
        n_site = 0
        for term in JOBSPY_TERMS:
            try:
                jobs = scrape_jobs(site_name=[site], search_term=term, location="India",
                                   results_wanted=RESULTS_PER_TERM, hours_old=HOURS_OLD,
                                   country_indeed="India", verbose=0)
            except Exception as e:
                print(f"  {site:8s} | '{term}': failed ({str(e)[:100]})")
                time.sleep(3)
                continue
            for _, j in (jobs if jobs is not None else pd.DataFrame()).iterrows():
                title = str(j.get("title") or "")
                if not FACULTY_RE.search(title) or EXCLUDE_RE.search(title):
                    continue
                text = f"{title} {j.get('company') or ''}"
                disc = disciplines_in(title) or disciplines_in(term)
                rows.append({
                    "institute": j.get("company"), "type": "job board",
                    "title": title, "disciplines": disc,
                    "scope": "Discipline match" if disciplines_in(text) else "From search term",
                    "url": j.get("job_url") or j.get("job_url_direct"),
                    "found_on": j.get("location"), "source": site,
                    "_posted": j.get("date_posted") if isinstance(j.get("date_posted"), dt.date) else None,
                })
                n_site += 1
            time.sleep(3)
        print(f"  {site:8s}: {n_site} faculty postings")
    return rows


# ---------------------------------------------------------------------------
# Clean + export
# ---------------------------------------------------------------------------
def load_seen():
    try:
        return set(pd.read_csv(SEEN_URLS_PATH)["url"].dropna())
    except Exception:
        return set()


def export(items, status_rows, output_path=OUTPUT_XLSX):
    print(f"\n=== Writing {output_path} ===")
    items = apply_recency(items)
    cols = ["institute", "type", "title", "disciplines", "scope", "freshness", "advert_date",
            "date_basis", "url", "found_on", "source"]
    df = pd.DataFrame(items, columns=cols)
    df = df.dropna(subset=["url"]).drop_duplicates(subset="url")
    df["title"] = df["title"].fillna("").str.replace(r"\s+", " ", regex=True).str.strip()
    df = df.drop_duplicates(subset=["institute", "title"])

    seen = load_seen()
    df["is_new"] = ~df["url"].isin(seen)
    scope_rank = {"Discipline match": 0, "General (all depts) - check Civil/Env": 1,
                  "From search term": 2, "Other dept": 3}
    df["_r"] = df["scope"].map(scope_rank).fillna(4)
    df["_u"] = (df["freshness"] == "Undated - check").astype(int)
    df["_d"] = pd.to_datetime(df["advert_date"], errors="coerce")
    df = df.sort_values(["is_new", "_u", "_r", "_d"],
                        ascending=[False, True, True, False]).drop(columns=["_r", "_u", "_d"])
    df["advert_date"] = pd.to_datetime(df["advert_date"], errors="coerce").dt.date
    out_cols = ["institute", "type", "title", "disciplines", "scope", "freshness", "advert_date",
                "date_basis", "is_new", "url", "found_on", "source"]
    relevant = df[df["scope"] != "Other dept"][out_cols]
    all_df = df[out_cols]

    inst = pd.DataFrame(status_rows)
    for c in ["institute", "type", "homepage", "faculty_ads_found", "matching_ads", "status", "pages_checked"]:
        if c not in inst.columns:
            inst[c] = None
    inst = inst[["institute", "type", "homepage", "faculty_ads_found", "matching_ads", "status", "pages_checked"]]
    inst = inst.sort_values(["matching_ads", "faculty_ads_found"], ascending=False, na_position="last")

    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as w:
            relevant.to_excel(w, sheet_name="Relevant", index=False)
            all_df.to_excel(w, sheet_name="All Faculty Ads", index=False)
            inst.to_excel(w, sheet_name="Institutes", index=False)
    except PermissionError:
        print(f"!! {output_path} is open in Excel - close it and run again (history not updated).")
        return -1

    _format(output_path)
    pd.DataFrame({"url": sorted(seen | set(df["url"]))}).to_csv(SEEN_URLS_PATH, index=False)
    new_rel = int((relevant["is_new"]).sum())
    print(f"Saved: {len(relevant)} relevant ({new_rel} new), {len(all_df)} total ads, "
          f"{len(inst)} institutes listed")
    return new_rel


def _format(path):
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = load_workbook(path)
    hf, hfill = Font(name="Arial", bold=True, color="FFFFFF", size=11), PatternFill("solid", fgColor="305496")
    bf = Font(name="Arial", size=10)
    lf = Font(name="Arial", size=10, color="0563C1", underline="single")
    newf = PatternFill("solid", fgColor="C6EFCE")
    widths = {"institute": 32, "type": 14, "title": 70, "disciplines": 26, "scope": 30,
              "freshness": 16, "advert_date": 13, "date_basis": 28,
              "is_new": 8, "url": 45, "found_on": 40, "source": 14, "homepage": 30,
              "faculty_ads_found": 12, "matching_ads": 12, "status": 45, "pages_checked": 60}
    for ws in wb.worksheets:
        idx = {}
        for c in ws[1]:
            c.font, c.fill = hf, hfill
            ws.column_dimensions[get_column_letter(c.column)].width = widths.get(c.value, 18)
            idx[c.value] = c.column - 1
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for row in ws.iter_rows(min_row=2):
            new = "is_new" in idx and row[idx["is_new"]].value
            for c in row:
                c.font = bf
                c.alignment = Alignment(vertical="top", wrap_text=(ws.title == "Institutes"))
                if new:
                    c.fill = newf
            for key in ("url", "homepage"):
                if key in idx and row[idx[key]].value and str(row[idx[key]].value).startswith("http"):
                    row[idx[key]].hyperlink = row[idx[key]].value
                    row[idx[key]].font = lf
    wb.save(path)


def notify_and_open(new_rel):
    if CLOUD:
        return
    try:
        from plyer import notification
        notification.notify(title="Faculty search (India) updated",
                            message=f"{new_rel} new relevant faculty advert(s).", timeout=10)
    except Exception:
        pass
    try:
        os.startfile(OUTPUT_XLSX)
    except Exception:
        print(f"Open manually: {OUTPUT_XLSX}")


def main():
    inst_items, status_rows = run_institutes()
    board_items = run_jobspy()
    res = export(inst_items + board_items, status_rows)
    if res >= 0:
        notify_and_open(res)


if __name__ == "__main__":
    main()

# Schedule like the other crawlers (Task Scheduler), e.g. weekly is plenty -
# faculty adverts stay open for weeks:
#   schtasks /create /tn "India Faculty Search" /tr "D:\Python_automates\run_faculty_search.bat" /sc weekly /d MON /st 09:40
