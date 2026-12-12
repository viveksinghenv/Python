"""
remote_search.py
----------------
Finds REMOTE, PAID jobs that match your CV, posted DIRECTLY BY THE EMPLOYER,
open to people outside the Americas (Europe, Asia, Middle East, Africa,
Oceania, or worldwide).

Job types (each job gets a "role_type" column):
  Geo / Earth observation / Water   - your core field (best matches)
  Data science, ML & analytics      - Python, ML, data pipelines, SQL
  Research & scientific writing     - research scientist/analyst, technical
                                      & science writing, editing
  Environment, climate & ESG        - sustainability, carbon, energy, agri
  Teaching & training               - online instructor, curriculum (GIS,
                                      Earth Engine, Python...)
  Python / scientific software

What it deliberately does NOT do
  - No bidding / token / "connects" marketplaces (Upwork, Fiverr,
    Freelancer, PeoplePerHour, Guru, Toptal ...). They are not searched,
    and any listing that points to one is removed.
  - No recruiters / staffing agencies / job resellers ("our client",
    "on behalf of", Hays, Randstad, Jobgether, Lensa, Crossover ...).
  - No pay-to-apply, "training fee", Telegram/WhatsApp-only contact,
    unpaid, volunteer, commission-only or internship listings.
  - No jobs restricted to the Americas only (US / Canada / LATAM).
    Everything else is kept and labelled in the "open_to" column
    (Worldwide / Europe / Asia / Middle East / Africa / Oceania); a job
    whose location is unclear is kept but marked "Unclear - check".
    Country-only jobs (e.g. "Germany only", "India only") are kept but
    labelled with that country so you can judge eligibility.
  - Listings that need a language other than English are kept but flagged
    in the "language" column (e.g. "German required?").
  Every removed listing is shown in the "Filtered out" tab with the
  reason, so you can see nothing useful was thrown away.

Sources (employer-posted remote boards with official public feeds)
  Himalayas (search API)   Remotive (API, one call)   Jobicy (API)
  RemoteOK (API)           We Work Remotely (RSS)     Arbeitnow (API, Europe)
  Working Nomads (API)     EU Remote Jobs (RSS)
  LinkedIn (remote filter: EU, Ireland, UK, India, Singapore, UAE) and
  Indeed (remote: Ireland, UK, India, Germany, Netherlands) via JobSpy, with the same
  rate-limit / back-off / resume handling as your other crawlers.
  Boards' terms: each job links back to the board it came from (the
  "listing" column) - please keep that if you share the results.

Output: ONE file, results_remote_jobs.xlsx  (dated copy if it's open in Excel)
  "Best matches"   Strong + Good fit to your CV
  "All matches"    everything relevant that passed the filters
  "Filtered out"   agency / marketplace / region / scam / unpaid removals
  "Sources"        rows per source + any errors
  New-since-last-run rows green and on top; history in
  seen_urls_remote.csv. Only jobs from the last MAX_AGE_DAYS days.

Run:  python "D:\\Python_automates\\Remote\\remote_search.py"
      or double-click run_remote.bat in this folder.
      Kept separate from the permanent-job crawlers (run_all_crawlers.py).
NOTE: feed formats were taken from each board's official API docs, but
Claude could not call them itself - check the "Sources" tab after the
first run.
"""

import datetime as dt
import logging
import os
import random
import re
import time
import xml.etree.ElementTree as ET
from email.utils import parsedate_to_datetime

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
# EDIT THESE
# ---------------------------------------------------------------------------
# Searched on boards that support search (others are fetched whole and
# filtered locally against the role lists below).
KEYWORDS = [
    # your core field
    "GIS", "geospatial", "remote sensing", "earth observation", "hydrology", "climate",
    # transferable skills
    "data scientist", "data analyst", "machine learning", "python",
    "research scientist", "technical writer", "environmental", "sustainability", "ESG",
]
MAX_AGE_DAYS = 30                    # only jobs posted in the last N days
KEEP_UNCLEAR_LOCATION = True         # keep "Remote" with no region info (marked check)
INCLUDE_AI_TRAINING_GIGS = False     # Outlier / DataAnnotation / Mercor-style task platforms
MIN_FIT = "Possible"                 # "Good" = only show Strong + Good matches

# LinkedIn / Indeed (JobSpy) - remote filter on
LINKEDIN_LOCATIONS = ["European Union", "Ireland", "United Kingdom", "India",
                      "Singapore", "United Arab Emirates"]
LINKEDIN_QUERIES = [
    'GIS OR geospatial OR "remote sensing" OR "earth observation" OR hydrology OR climate',
    '"data scientist" OR "data analyst" OR "machine learning" OR "research scientist" OR "technical writer"',
]
INDEED_COUNTRIES = ["Ireland", "UK", "India", "Germany", "Netherlands"]
INDEED_TERMS = ["GIS", "remote sensing", "data scientist", "environmental"]
JOBSPY_RESULTS = 30
LINKEDIN_MIN_GAP = 45
BACKOFF_SECONDS = [90, 180]
PROXIES = []

# --- Relevance to your CV ----------------------------------------------------
# Your core field: any of these in the TITLE = strong candidate.
CORE_TERMS = [
    r"\bgis\b", r"geospatial", r"geo-spatial", r"remote\s+sensing", r"earth\s+observation",
    r"satellite", r"\bsar\b", r"hyperspectral", r"lidar", r"photogrammetr",
    r"hydrolog", r"hydrogeolog", r"groundwater", r"water\s+resource", r"flood",
    r"climate\s+(data|risk|model|scien|analy)", r"land[\s-]+(use|cover)", r"spatial",
    r"google\s+earth\s+engine", r"\bgee\b", r"postgis", r"\bqgis\b", r"arcgis", r"\besri\b",
    r"\bgdal\b", r"rasterio", r"xarray", r"geopandas", r"cartograph", r"geoscien", r"geograph",
    r"environmental\s+(data|model|scien|engineer)", r"catchment", r"watershed", r"\bmapping\b",
]
# Transferable roles: the TITLE must match one of these (or a core term)
# for a job to be considered at all - this keeps out sales, support,
# marketing, frontend etc.
ROLE_TYPES = [
    ("Geo / EO / Water", r"\bgis\b|geospatial|geo-spatial|remote\s+sensing|earth\s+observation|"
                         r"satellite|hydrolog|hydrogeolog|groundwater|\bwater\b|flood|cartograph|"
                         r"geoscien|geograph|\bmapping\b|spatial|lidar|photogrammetr"),
    ("Environment / Climate / ESG", r"environment|climate|sustainab|\besg\b|carbon|emission|"
                                    r"energy\s+(analyst|scien|model)|renewable|agri|forest|"
                                    r"ecolog|biodiversity|conservation|nature[\s-]based"),
    ("Data / ML / Analytics", r"data\s+(scien|analy|engineer)|machine\s+learning|\bml\b|"
                              r"\bai\b\s+(engineer|scien|research)|analytics|statistic|"
                              r"quantitative|business\s+intelligence|\bbi\b\s+analyst|"
                              r"data\s+(specialist|consultant|manager)|modell?er|modell?ing"),
    ("Research / Writing", r"research\s+(scien|analyst|associate|fellow|engineer)|\bresearcher\b|"
                           r"\bscientist\b|technical\s+writ|science\s+writ|scientific\s+writ|"
                           r"\beditor\b|documentation|grant\s+writ|proposal\s+writ|"
                           r"subject\s+matter\s+expert"),
    ("Teaching / Training", r"instructor|lecturer|teacher|curriculum|course\s+(author|creator|developer)|"
                            r"learning\s+designer|trainer\b|educator|faculty"),
    ("Python / Scientific software", r"python|scientific\s+(software|programm|comput)|"
                                     r"research\s+software|numerical|simulation"),
]
BROAD_TERMS = [
    r"python", r"\bsql\b|postgres", r"data\s+scien", r"machine\s+learning|deep\s+learning",
    r"climate", r"environment", r"sustainab", r"research", r"statistic", r"model(l)?ing",
    r"scientific", r"\bphd\b|doctorate", r"scikit|sklearn|pandas|numpy", r"random\s+forest",
    r"agri", r"forest", r"energy", r"carbon", r"water",
]
LANGUAGE_RE = re.compile(
    r"(fluent|fluency|native|proficien\w*|business[\s-]level|c1|c2)\s+(in\s+)?"
    r"(german|french|dutch|spanish|italian|portuguese|polish|swedish|danish|norwegian|finnish|"
    r"japanese|mandarin|chinese|korean|arabic)|"
    r"(german|french|dutch|spanish|italian|portuguese|japanese|mandarin|arabic)\s+"
    r"(is\s+)?(required|mandatory|essential|native|c1|c2|fluent)|\(m/w/d\)|\(w/m/d\)",
    re.I)

# --- Middlemen / marketplaces / scams ---------------------------------------
MARKETPLACES_RE = re.compile(
    r"upwork|fiverr|freelancer\.com|peopleperhour|\bguru\.com|toptal|contra\.com|"
    r"braintrust|truelancer|workana|99designs|bark\.com|"
    # tutoring / homework marketplaces (they sit between you and the client)
    r"preply|chegg|cambly|italki|varsity\s+tutors|wyzant|course\s+hero|superprof|"
    r"studypool|tutor\.com|bartleby", re.I)
INTERMEDIARY_COMPANY_RE = re.compile(
    r"recruit|staffing|personnel|headhunt|resourcing|placement|manpower|"
    r"talent\s+(solutions|partners|group|acquisition|network|hub)|"
    r"\bhays\b|randstad|adecco|robert\s+half|michael\s+page|page\s*group|harvey\s+nash|"
    r"\bcpl\b|morgan\s+mckinley|sigmar|\breed\b|kelly\s+services|teksystems|insight\s+global|"
    r"apex\s+systems|jobgether|lensa|jooble|talentify|\bdice\b|ziprecruiter|jobot|crossover|"
    r"\bturing\b|andela|arc\.dev|proxify|lemon\.io|\bhired\b|remote\s+people|clickjobs|"
    r"jobs\s+via|job\s+board|recruitics|appcast", re.I)
AI_GIG_RE = re.compile(r"outlier|dataannotation|data\s+annotation\s+tech|mercor|remotasks|"
                       r"alignerr|\bmicro1\b|scale\s+ai|surge\s*ai|invisible\s+technologies|"
                       r"\bprolific\b|\bappen\b|telus\s+(international|digital)\s+ai|"
                       r"(ai|llm)\s+(trainer|tutor|rater)|rlhf", re.I)
INTERMEDIARY_TEXT_RE = re.compile(
    r"our\s+client|on\s+behalf\s+of\s+(a|our|the)\s+client|we\s+are\s+recruiting\s+for|"
    r"recruitment\s+agency|staffing\s+agency|for\s+one\s+of\s+our\s+clients|"
    r"my\s+client\s+(is|are)|client\s+of\s+ours", re.I)
SCAM_RE = re.compile(
    r"application\s+fee|registration\s+fee|training\s+fee|pay\s+(a\s+)?(fee|deposit)|"
    r"purchase\s+(your\s+own\s+)?equipment\s+.*reimburs|whatsapp\s+only|telegram\s+only|"
    r"contact\s+(us\s+)?(on|via)\s+(telegram|whatsapp)|check\s+(will\s+be\s+)?mailed|"
    r"mlm|multi[\s-]level\s+marketing|crypto\s+investment", re.I)
UNPAID_RE = re.compile(
    r"\bunpaid\b|\bvolunteer\b|commission[\s-]+only|equity[\s-]+only|no\s+salary|"
    r"\bintern(ship)?\b|\btrainee\b|\bapprentice", re.I)

# --- Where the job is open to ------------------------------------------------
REGION_PATTERNS = [
    ("Worldwide", r"worldwide|anywhere|global|international|all\s+countries|any\s+location|"
                  r"work\s+from\s+anywhere"),
    ("Europe", r"europe|\beu\b|\beea\b|emea|\bcet\b|\bcest\b|\bgmt\b|\bwet\b|\beet\b|"
               r"\buk\b|united\s+kingdom|britain|england|scotland|wales|ireland|germany|france|"
               r"spain|portugal|netherlands|belgium|luxembourg|switzerland|austria|italy|poland|"
               r"czech|slovakia|hungary|romania|bulgaria|greece|croatia|serbia|slovenia|"
               r"sweden|norway|denmark|finland|iceland|estonia|latvia|lithuania|ukraine|"
               r"cyprus|malta|berlin|london|dublin|amsterdam|paris|madrid|lisbon|warsaw|"
               r"utc\s*[+]?\s*0?[0-3](:00)?\b"),
    ("Middle East", r"middle\s+east|\bmena\b|uae|united\s+arab|dubai|abu\s+dhabi|saudi|qatar|"
                    r"bahrain|kuwait|oman|israel|jordan|turkey|t[üu]rkiye"),
    ("Asia", r"\basia\b|\bapac\b|asia[\s-]pacific|india|pakistan|bangladesh|sri\s+lanka|nepal|"
             r"singapore|malaysia|indonesia|philippines|vietnam|thailand|japan|korea|china|"
             r"hong\s+kong|taiwan|\bist\b|bengaluru|bangalore|mumbai|delhi|hyderabad|pune|"
             r"utc\s*\+\s*0?[4-9]"),
    ("Africa", r"africa|nigeria|kenya|egypt|morocco|ghana|ethiopia|tanzania|uganda|rwanda|"
               r"tunisia|cameroon"),
    ("Oceania", r"australia|new\s+zealand|oceania|\baest\b|sydney|melbourne"),
]
AMERICAS_RE = re.compile(
    r"\bus\b|\busa\b|u\.s\.|united\s+states|america|canada|latam|latin|brazil|mexico|"
    r"argentina|colombia|chile|peru|\b(est|edt|pst|pdt|cst|cdt|mst|mdt|et|pt)\b|"
    r"utc\s*-\s*0?[3-9]|"
    r"\b(alabama|alaska|arizona|arkansas|california|colorado|connecticut|delaware|florida|"
    r"georgia|hawaii|idaho|illinois|indiana|iowa|kansas|kentucky|louisiana|maine|maryland|"
    r"massachusetts|michigan|minnesota|mississippi|missouri|montana|nebraska|nevada|"
    r"new\s+(hampshire|jersey|mexico|york)|north\s+(carolina|dakota)|ohio|oklahoma|oregon|"
    r"pennsylvania|rhode\s+island|south\s+(carolina|dakota)|tennessee|texas|utah|vermont|"
    r"virginia|washington|wisconsin|wyoming|ontario|quebec|british\s+columbia|alberta)\b|"
    r",\s*(A[KLRZ]|C[AOT]|D[CE]|FL|GA|HI|I[ADLN]|K[SY]|LA|M[ADEINOST]|N[CDEHJMVY]|O[HKR]|PA|RI|"
    r"S[CD]|T[NX]|UT|V[AT]|W[AIVY]|ON|QC|BC|AB)\b",
    re.I)

SCRIPT_DIR = os.getenv("JOBSEARCH_OUT_DIR") or os.path.dirname(os.path.abspath(__file__))
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, "results_remote_jobs.xlsx")
SEEN_URLS_PATH = os.path.join(SCRIPT_DIR, "seen_urls_remote.csv")
HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"),
    "Accept": "application/json, application/rss+xml, text/xml, */*",
}
COLS = ["title", "company", "location", "posted", "salary", "job_type",
        "apply_link", "listing", "source", "keyword", "text"]


# ---------------------------------------------------------------------------
# HTTP helper (polite: retries 429 with Retry-After, never hammers a board)
# ---------------------------------------------------------------------------
_session = None


def http_get(url, params=None, as_json=True, tries=3):
    global _session
    import requests
    if _session is None:
        _session = requests.Session()
        _session.headers.update(HEADERS)
    last = ""
    for attempt in range(tries):
        try:
            r = _session.get(url, params=params, timeout=(10, 40))
        except Exception as e:
            last = str(e)[:100]
            time.sleep(3)
            continue
        if r.status_code == 429:
            wait = min(int(r.headers.get("Retry-After", "30") or 30), 120)
            print(f"    (rate limited, waiting {wait}s)", flush=True)
            time.sleep(wait)
            last = "HTTP 429"
            continue
        if r.status_code != 200:
            raise RuntimeError(f"HTTP {r.status_code}")
        return r.json() if as_json else r.text
    raise RuntimeError(last or "failed")


def _to_date(v):
    """epoch seconds / ISO string / RFC-822 / date -> date (or None)."""
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    try:
        if isinstance(v, (int, float)) or str(v).isdigit():
            x = float(v)
            return dt.datetime.fromtimestamp(x / 1000 if x > 1e11 else x, tz=dt.timezone.utc).date()
    except Exception:
        pass
    s = str(v)
    try:
        return dt.datetime.fromisoformat(s.replace("Z", "+00:00")[:25]).date()
    except Exception:
        pass
    try:
        return parsedate_to_datetime(s).date()
    except Exception:
        return None


def _strip_html(s):
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", str(s or ""))).strip()


def _row(**kw):
    r = {c: kw.get(c, "") for c in COLS}
    r["text"] = _strip_html(r["text"])[:6000]
    return r


# ---------------------------------------------------------------------------
# Sources
# ---------------------------------------------------------------------------
def src_himalayas():
    rows = []
    for kw in KEYWORDS:
        for page in (1, 2):
            data = http_get("https://himalayas.app/jobs/api/search",
                            {"q": kw, "sort": "recent", "page": page})
            jobs = data.get("jobs") or []
            for j in jobs:
                lr = j.get("locationRestrictions") or []
                names = [x.get("name", "") if isinstance(x, dict) else str(x) for x in lr]
                sal = ""
                if j.get("minSalary") or j.get("maxSalary"):
                    sal = f"{j.get('minSalary') or ''}-{j.get('maxSalary') or ''} {j.get('currency') or ''} {j.get('salaryPeriod') or ''}"
                exp = _to_date(j.get("expiryDate"))
                if exp and exp < dt.date.today():
                    continue
                rows.append(_row(
                    title=j.get("title"), company=j.get("companyName"),
                    location=", ".join(names) if names else "Worldwide",
                    posted=_to_date(j.get("pubDate")), salary=sal.strip(" -"),
                    job_type=j.get("employmentType"),
                    apply_link=j.get("applicationLink"),
                    listing=f"https://himalayas.app/companies/{j.get('companySlug')}/jobs" if j.get("companySlug") else "",
                    source="Himalayas", keyword=kw,
                    text=f"{j.get('excerpt') or ''} {j.get('description') or ''} {' '.join(j.get('categories') or [])}"))
            if len(jobs) < 20:
                break
            time.sleep(1.2)
        time.sleep(1.2)
    return rows


def src_remotive():
    # One call for the whole feed (Remotive asks for max ~4 calls/day and
    # blocks >2/minute); filtered locally against the role lists.
    data = http_get("https://remotive.com/api/remote-jobs")
    rows = []
    for j in data.get("jobs") or []:
        rows.append(_row(
            title=j.get("title"), company=j.get("company_name"),
            location=j.get("candidate_required_location"),
            posted=_to_date(j.get("publication_date")), salary=j.get("salary"),
            job_type=j.get("job_type"), apply_link=j.get("url"), listing=j.get("url"),
            source="Remotive", keyword="(all)",
            text=f"{j.get('category') or ''} {' '.join(j.get('tags') or [])} {j.get('description') or ''}"))
    return rows


def src_jobicy():
    rows = []
    for kw in KEYWORDS:
        try:
            data = http_get("https://jobicy.com/api/jobs", {"tag": kw, "count": 100})
        except Exception:
            data = http_get("https://jobicy.com/api/v2/remote-jobs", {"tag": kw, "count": 50})
        for j in data.get("jobs") or []:
            sal = ""
            if j.get("salaryMin") or j.get("salaryMax"):
                sal = f"{j.get('salaryMin') or ''}-{j.get('salaryMax') or ''} {j.get('salaryCurrency') or ''} {j.get('salaryPeriod') or ''}"
            rows.append(_row(
                title=j.get("jobTitle"), company=j.get("companyName"), location=j.get("jobGeo"),
                posted=_to_date(j.get("pubDate")), salary=sal.strip(" -"),
                job_type=", ".join(j.get("jobType")) if isinstance(j.get("jobType"), list) else j.get("jobType"),
                apply_link=j.get("url"), listing=j.get("url"), source="Jobicy", keyword=kw,
                text=f"{j.get('jobExcerpt') or ''} {j.get('jobDescription') or ''} {j.get('jobIndustry') or ''}"))
        time.sleep(1.5)                            # board limit: 1 request/second
    return rows


def src_remoteok():
    data = http_get("https://remoteok.com/api")
    rows = []
    for j in data if isinstance(data, list) else []:
        if not isinstance(j, dict) or not j.get("position"):
            continue                               # first element is the legal notice
        sal = f"{j.get('salary_min') or ''}-{j.get('salary_max') or ''} USD" if j.get("salary_max") else ""
        rows.append(_row(
            title=j.get("position"), company=j.get("company"), location=j.get("location"),
            posted=_to_date(j.get("date") or j.get("epoch")), salary=sal,
            apply_link=j.get("apply_url") or j.get("url"), listing=j.get("url"),
            source="RemoteOK", keyword="(all)",
            text=f"{' '.join(j.get('tags') or [])} {j.get('description') or ''}"))
    return rows


def src_weworkremotely():
    xml = http_get("https://weworkremotely.com/remote-jobs.rss", as_json=False)
    root = ET.fromstring(xml.encode("utf-8") if isinstance(xml, str) else xml)
    rows = []
    for it in root.iter("item"):
        g = lambda tag: (it.findtext(tag) or "").strip()
        title = g("title")
        company, _, job = title.partition(":")
        rows.append(_row(
            title=job.strip() or title, company=company.strip() if job else "",
            location=g("region") or g("country"), posted=_to_date(g("pubDate")),
            job_type=g("type"), apply_link=g("link"), listing=g("link"),
            source="We Work Remotely", keyword="(all)",
            text=f"{g('category')} {g('description')}"))
    return rows


def src_arbeitnow():
    rows = []
    for page in range(1, 6):
        data = http_get("https://www.arbeitnow.com/api/job-board-api", {"page": page})
        jobs = data.get("data") or []
        for j in jobs:
            if not j.get("remote"):
                continue
            rows.append(_row(
                title=j.get("title"), company=j.get("company_name"),
                location=j.get("location") or "Remote (Europe)",
                posted=_to_date(j.get("created_at")),
                job_type=", ".join(j.get("job_types") or []), apply_link=j.get("url"),
                listing=j.get("url"), source="Arbeitnow", keyword="(all)",
                text=f"{' '.join(j.get('tags') or [])} {j.get('description') or ''}"))
        if not jobs:
            break
        time.sleep(1.5)
    return rows


def src_workingnomads():
    data = http_get("https://www.workingnomads.com/api/exposed_jobs/")
    rows = []
    for j in data if isinstance(data, list) else []:
        rows.append(_row(
            title=j.get("title"), company=j.get("company_name") or j.get("company"),
            location=j.get("location"), posted=_to_date(j.get("pub_date")),
            apply_link=j.get("url"), listing=j.get("url"), source="Working Nomads",
            keyword="(all)",
            text=f"{j.get('category_name') or ''} {j.get('tags') or ''} {j.get('description') or ''}"))
    return rows


def src_euremotejobs():
    # WordPress job board RSS (Europe-focused remote jobs)
    xml = http_get("https://euremotejobs.com/feed/?post_type=job_listing", as_json=False)
    root = ET.fromstring(xml.encode("utf-8") if isinstance(xml, str) else xml)
    ns = {"job": "https://euremotejobs.com"}
    rows = []
    for it in root.iter("item"):
        g = lambda tag: (it.findtext(tag) or "").strip()
        company = location = ""
        for child in it:                       # job_listing:company / job_listing:location
            tag = child.tag.split("}")[-1].lower()
            if tag == "company":
                company = (child.text or "").strip()
            elif tag == "location":
                location = (child.text or "").strip()
        rows.append(_row(
            title=g("title"), company=company, location=location or "Europe",
            posted=_to_date(g("pubDate")), apply_link=g("link"), listing=g("link"),
            source="EU Remote Jobs", keyword="(all)", text=g("description")))
    return rows


class _JobSpyErrorCatcher(logging.Handler):
    def __init__(self):
        super().__init__(level=logging.ERROR)
        self.messages = []

    def emit(self, record):
        self.messages.append(record.getMessage())


def src_jobspy():
    from jobspy import scrape_jobs
    if not logging.root.handlers:
        logging.root.addHandler(logging.NullHandler())
    catcher = _JobSpyErrorCatcher()
    logging.getLogger("jobspy").addHandler(catcher)
    calls = [("linkedin", q, loc) for q in LINKEDIN_QUERIES for loc in LINKEDIN_LOCATIONS]
    calls += [("indeed", t, c) for c in INDEED_COUNTRIES for t in INDEED_TERMS]
    # interleave so LinkedIn calls are spaced out by Indeed calls
    li = [c for c in calls if c[0] == "linkedin"]
    ind = [c for c in calls if c[0] == "indeed"]
    calls = []
    while li or ind:
        if li:
            calls.append(li.pop(0))
        if ind:
            calls.append(ind.pop(0))

    rows, last, disabled = [], {}, set()
    for site, term, loc in calls:
        if site in disabled or not _site_ok(site):
            continue
        got, attempt = 0, 0
        while True:
            gap = LINKEDIN_MIN_GAP if site == "linkedin" else 6
            if site in last:
                time.sleep(max(0, gap - (time.time() - last[site])) + random.uniform(2, 6))
            catcher.messages.clear()
            try:
                jobs = scrape_jobs(site_name=[site], search_term=term,
                                   location=loc if site == "linkedin" else None,
                                   is_remote=True, results_wanted=JOBSPY_RESULTS - got, offset=got,
                                   hours_old=24 * MAX_AGE_DAYS,
                                   country_indeed=loc if site == "indeed" else "Ireland",
                                   linkedin_fetch_description=False,
                                   proxies=PROXIES or None, verbose=0)
                err = ""
            except Exception as e:
                jobs, err = None, str(e)
            last[site] = time.time()
            n = 0 if jobs is None else len(jobs)
            for _, j in (jobs if n else pd.DataFrame()).iterrows():
                rows.append(_row(
                    title=j.get("title"), company=j.get("company"),
                    location=f"{j.get('location') or ''} (remote, searched from {loc})",
                    posted=_to_date(j.get("date_posted")), job_type=j.get("job_type"),
                    apply_link=j.get("job_url_direct") or j.get("job_url"), listing=j.get("job_url"),
                    source=site.capitalize(), keyword=term,
                    text=f"{j.get('description') or ''} {j.get('company_industry') or ''}"))
            got += n
            blocked = bool(re.search(r"\b(429|403)\b|blocked", " ".join(catcher.messages) + " " + err))
            if blocked and got < JOBSPY_RESULTS and attempt < len(BACKOFF_SECONDS):
                wait = BACKOFF_SECONDS[attempt]
                attempt += 1
                print(f"    {site}: rate-limited after {got} rows - waiting {wait}s, then resuming", flush=True)
                time.sleep(wait)
                continue
            if blocked and got == 0:
                print(f"    {site}: still blocked - skipping {site} for this run", flush=True)
                disabled.add(site)
            else:
                print(f"    {site:8s} | {loc:15s} | {term[:45]}: {got}", flush=True)
            break
    logging.getLogger("jobspy").removeHandler(catcher)
    return rows


SOURCES = [
    ("Himalayas", src_himalayas),
    ("Remotive", src_remotive),
    ("Jobicy", src_jobicy),
    ("RemoteOK", src_remoteok),
    ("We Work Remotely", src_weworkremotely),
    ("Arbeitnow", src_arbeitnow),
    ("Working Nomads", src_workingnomads),
    ("EU Remote Jobs", src_euremotejobs),
    ("LinkedIn + Indeed (JobSpy)", src_jobspy),
]


# ---------------------------------------------------------------------------
# Filters + scoring
# ---------------------------------------------------------------------------
def _hits(patterns, text):
    return sum(bool(re.search(p, text or "", re.I)) for p in patterns)


def score_job(title, text):
    """-> (relevant, score, fit, role_type)."""
    rt = role_type(title)
    if not rt:
        return False, 0, "", ""
    tc, tb = _hits(CORE_TERMS, title), _hits(BROAD_TERMS, title)
    dc, db = _hits(CORE_TERMS, text), _hits(BROAD_TERMS, text)
    if len(str(text or "").strip()) < 60:       # no description (e.g. LinkedIn): judge on title
        dc, db = 0, 0
    score = tc * 8 + tb * 2 + min(dc, 5) * 2 + min(db, 6)
    if rt == "Geo / EO / Water" or tc:
        fit = "Strong" if (tc and (dc >= 1 or db >= 2 or len(str(text)) < 60)) else "Good"
    elif dc >= 2 or (dc >= 1 and db >= 3):
        fit = "Strong"                          # e.g. data scientist job that uses satellite / GIS data
    elif dc >= 1 or db >= 3:
        fit = "Good"
    else:
        fit = "Possible"
    return True, score, fit, rt


def open_to(location):
    """Label the regions a job is open to. Returns (label, allowed)."""
    full = str(location or "").strip()
    loc = full.split(" (remote, searched from")[0].strip()
    searched = full[len(loc):]
    if not loc or re.fullmatch(r"(?i)remote|remote\s*-?\s*|n/?a|-", loc):
        # LinkedIn/Indeed remote search in a non-American location
        if "searched from" in searched:
            where = re.search(r"searched from ([^)]*)", searched).group(1)
            return f"Unclear - listed for {where}", True
        return "Unclear - check", KEEP_UNCLEAR_LOCATION
    regions = [name for name, pat in REGION_PATTERNS if re.search(pat, loc, re.I)]
    americas = bool(AMERICAS_RE.search(loc))
    if "Worldwide" in regions:
        return "Worldwide", True
    if regions:
        label = ", ".join(regions) + (" (+ Americas)" if americas else "")
        # name the country when it's a single-country restriction
        if len(loc) <= 40 and not re.search(r"europe|\beu\b|emea|asia|apac|africa|middle|oceania", loc, re.I):
            label = f"{label}: {loc}"
        return label, True
    if americas:
        return "Americas only", False
    return "Unclear - check", KEEP_UNCLEAR_LOCATION


def role_type(title):
    for name, pat in ROLE_TYPES:
        if re.search(pat, title or "", re.I):
            return name
    return ""


def reject_reason(r):
    title, company, text = str(r["title"]), str(r["company"]), str(r["text"])
    links = f"{r['apply_link']} {r['listing']}"
    if MARKETPLACES_RE.search(f"{company} {links}"):
        return "Bidding/freelance marketplace"
    if INTERMEDIARY_COMPANY_RE.search(company):
        return "Recruiter / staffing agency / job reseller"
    if INTERMEDIARY_TEXT_RE.search(text[:2500]):
        return "Posted by a recruiter for a client"
    if not INCLUDE_AI_TRAINING_GIGS and AI_GIG_RE.search(f"{company} {title}"):
        return "AI-training task platform (gig intermediary)"
    if SCAM_RE.search(f"{title} {text}"):
        return "Scam signals (fees / Telegram / WhatsApp)"
    if UNPAID_RE.search(title) or re.search(
            r"(this\s+is\s+an?\s+)?unpaid\s+(position|role|internship|opportunity)|"
            r"commission[\s-]+only|volunteer\s+(position|role|opportunity)", text[:2500], re.I):
        return "Unpaid / internship / commission-only"
    return ""


def process(rows):
    today = dt.date.today()
    df = pd.DataFrame(rows, columns=COLS).fillna("")
    df["title"] = df["title"].astype(str).str.replace(r"\s+", " ", regex=True).str.strip()
    df = df[(df["title"] != "") & ((df["apply_link"] != "") | (df["listing"] != ""))]
    df["url"] = df["listing"].where(df["listing"] != "", df["apply_link"])
    kws = df.groupby("url")["keyword"].agg(lambda s: ", ".join(dict.fromkeys(s)))
    df = df.drop_duplicates("url").copy()
    df["keyword"] = df["url"].map(kws)
    n_raw = len(df)

    rel = df.apply(lambda r: score_job(r["title"], r["text"]), axis=1)
    df["relevant"] = [x[0] for x in rel]
    df["score"] = [x[1] for x in rel]
    df["fit"] = [x[2] for x in rel]
    df["role_type"] = [x[3] for x in rel]
    df = df[df["relevant"]].copy()
    if MIN_FIT == "Good":
        df = df[df["fit"].isin(["Strong", "Good"])].copy()
    n_rel = len(df)
    df["language"] = (df["title"] + " " + df["text"]).map(
        lambda t: (lambda m: f"{m.group(0)} - check" if m else "")(LANGUAGE_RE.search(t)))

    df["posted"] = df["posted"].map(_to_date)
    too_old = df["posted"].map(lambda d: bool(d) and d < today - dt.timedelta(days=MAX_AGE_DAYS))
    ot = df["location"].map(open_to)
    df["open_to"] = [x[0] for x in ot]
    df["_allowed"] = [x[1] for x in ot]
    df["reason"] = df.apply(reject_reason, axis=1)
    df.loc[(df["reason"] == "") & too_old, "reason"] = f"Older than {MAX_AGE_DAYS} days"
    df.loc[(df["reason"] == "") & ~df["_allowed"], "reason"] = (
        df["open_to"].where(df["open_to"] != "Americas only", "Americas-only job")
        .map(lambda x: x if x == "Americas-only job" else "Location unclear"))
    df = df.drop(columns="_allowed")

    # same job on several boards -> keep one (prefer a direct employer apply link)
    df["_k"] = (df["title"].str.lower().str.replace(r"\W+", " ", regex=True).str.strip() + "|"
                + df["company"].astype(str).str.lower().str.replace(r"\W+", " ", regex=True).str.strip())
    df["_direct"] = (df["apply_link"] != df["listing"]).astype(int)
    seen_on = df.groupby("_k")["source"].agg(lambda s: ", ".join(dict.fromkeys(s)))
    df = df.sort_values(["_direct", "score"], ascending=False).drop_duplicates("_k")
    df["source"] = df["_k"].map(seen_on)
    df = df.drop(columns=["_k", "_direct"])

    kept, dropped = df[df["reason"] == ""].copy(), df[df["reason"] != ""].copy()
    print(f"\n{n_raw} unique listings -> {n_rel} match your profile -> "
          f"{len(kept)} kept, {len(dropped)} filtered out:")
    for reason, n in dropped["reason"].value_counts().items():
        print(f"    {n:4d}  {reason}")
    return kept, dropped


# ---------------------------------------------------------------------------
# Export (Excel-open safe, history only after a successful write)
# ---------------------------------------------------------------------------
def _locked(path):
    if not os.path.exists(path):
        return False
    try:
        with open(path, "r+b"):
            return False
    except OSError:
        return True


def load_seen():
    if not os.path.exists(SEEN_URLS_PATH):
        print("History: no history file yet - every posting counts as new this run")
        return set()
    try:
        s = set(pd.read_csv(SEEN_URLS_PATH)["url"].dropna())
        print(f"History: {len(s)} previously seen postings loaded")
        return s
    except Exception as e:
        print(f"!! History file unreadable ({e}) - every posting counts as new")
        return set()


def save_seen(urls):
    tmp = SEEN_URLS_PATH + ".tmp"
    pd.DataFrame({"url": sorted(urls)}).to_csv(tmp, index=False)
    os.replace(tmp, SEEN_URLS_PATH)


def export(kept, dropped, status, output_path=OUTPUT_XLSX):
    if _locked(output_path):
        root, ext = os.path.splitext(output_path)
        output_path = f"{root} ({dt.datetime.now():%Y-%m-%d %H%M}){ext}"
        print(f"Results file is open in Excel - writing to '{os.path.basename(output_path)}' instead")
    print(f"\n=== Writing {output_path} ===")
    seen = load_seen()
    kept = kept.copy()
    kept["is_new"] = ~kept["url"].isin(seen)
    rank = {"Strong": 0, "Good": 1, "Possible": 2}
    kept["_r"] = kept["fit"].map(rank)
    kept["_d"] = pd.to_datetime(kept["posted"], errors="coerce")
    kept = kept.sort_values(["is_new", "_r", "score", "_d"],
                            ascending=[False, True, False, False]).drop(columns=["_r", "_d"])
    cols = ["title", "company", "role_type", "fit", "score", "open_to", "location", "language",
            "posted", "salary", "job_type", "is_new", "apply_link", "listing", "source", "keyword"]
    best = kept[kept["fit"].isin(["Strong", "Good"])][cols]
    allm = kept[cols]
    filt = dropped[["reason", "title", "company", "open_to", "location", "posted", "listing",
                    "source"]].sort_values("reason")
    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as w:
            best.to_excel(w, sheet_name="Best matches", index=False)
            allm.to_excel(w, sheet_name="All matches", index=False)
            filt.to_excel(w, sheet_name="Filtered out", index=False)
            pd.DataFrame(status).to_excel(w, sheet_name="Sources", index=False)
    except PermissionError:
        print(f"!! Could not write {output_path} (permission denied). History not updated.")
        return -1, None
    _format(output_path)
    save_seen(seen | set(kept["url"]))
    new_best = int(best["is_new"].sum())
    print(f"Saved: {len(best)} best matches ({new_best} new), {len(allm)} matches in total, "
          f"{len(filt)} filtered out")
    return new_best, output_path


def _format(path):
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = load_workbook(path)
    hf, hfill = Font(name="Arial", bold=True, color="FFFFFF", size=11), PatternFill("solid", fgColor="305496")
    bf = Font(name="Arial", size=10)
    lf = Font(name="Arial", size=10, color="0563C1", underline="single")
    newf = PatternFill("solid", fgColor="C6EFCE")
    fitf = {"Strong": PatternFill("solid", fgColor="63BE7B"), "Good": PatternFill("solid", fgColor="FFEB84")}
    widths = {"title": 55, "company": 26, "role_type": 24, "open_to": 26, "language": 26,
              "fit": 9, "score": 7, "location": 30,
              "posted": 12, "salary": 22, "job_type": 14, "is_new": 8, "apply_link": 40,
              "listing": 40, "source": 22, "keyword": 22, "reason": 40, "rows": 8, "problem": 60}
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
            if "fit" in idx and row[idx["fit"]].value in fitf:
                row[idx["fit"]].fill = fitf[row[idx["fit"]].value]
            for k in ("apply_link", "listing"):
                if k in idx and str(row[idx[k]].value or "").startswith("http"):
                    row[idx[k]].hyperlink, row[idx[k]].font = row[idx[k]].value, lf
    wb.save(path)


def notify_and_open(new_best, path):
    if CLOUD:
        return
    try:
        from plyer import notification
        notification.notify(title="Remote job search updated",
                            message=f"{new_best} new strong/good remote matches.", timeout=10)
    except Exception:
        pass
    try:
        os.startfile(path)
    except Exception:
        print(f"Open manually: {path}")


def main():
    t0 = time.time()
    rows, status = [], []
    for i, (name, fn) in enumerate(SOURCES, 1):
        print(f"\n=== [{i}/{len(SOURCES)}] {name} ===", flush=True)
        try:
            got = fn()
            print(f"  {name}: {len(got)} listings", flush=True)
            status.append({"source": name, "rows": len(got), "problem": ""})
            rows += got
        except ImportError as e:
            print(f"  {name}: skipped (missing package: {e})")
            status.append({"source": name, "rows": 0, "problem": f"missing package: {e}"})
        except Exception as e:
            print(f"  {name}: FAILED ({str(e)[:120]}) - continuing with other sources")
            status.append({"source": name, "rows": 0, "problem": str(e)[:200]})
    print(f"\n=== SCRAPE DONE in {int((time.time() - t0) / 60)} min: {len(rows)} raw listings ===")
    if not rows:
        print("Nothing found - check your internet connection / the messages above.")
        return
    kept, dropped = process(rows)
    new_best, path = export(kept, dropped, status)
    if path:
        notify_and_open(new_best, path)


if __name__ == "__main__":
    main()

# Weekly or twice a week is plenty (Remotive asks for max ~4 calls/day):
#   schtasks /create /tn "Remote Job Search" /tr "D:\Python_automates\Remote\run_remote.bat" /sc weekly /d MON,THU /st 08:20
# (kept separate from run_all_crawlers.py, which is for permanent jobs only)
