"""
consultancy_search_global.py
----------------------------
Worldwide search for CONSULTANCY jobs that fit your profile
(hydrology / hydrogeology / water resources / flood risk, GIS & remote
sensing, environmental consulting & EIA, climate risk, geospatial data
science), scored the career-ops way - WITHOUT any AI/LLM or API key.

WHERE IT LOOKS
  1. Consultancies' own careers systems (career-ops "zero-token" method):
     the same public job APIs career-ops' scanner uses -
       Workday ........ ERM, AtkinsRealis, SLR, ICF, Fugro, Stantec units,
                        Guidehouse, UKCEH   (addresses verified Dec 2026)
       SmartRecruiters  AECOM, Egis, RESPEC
       Greenhouse / Lever / Ashby / Workable / Recruitee - plus an
       AUTO-DISCOVERY step that tries ~40 more consultancies and climate /
       earth-observation firms on these systems (like career-ops'
       `discover` mode) and remembers which ones exist (ats_boards_cache.json).
  2. LinkedIn (8 regions, one combined consulting query each) and Indeed
     (UK, Ireland, India, Australia, Germany, Netherlands, UAE, Saudi Arabia,
     Singapore, South Africa, New Zealand) via JobSpy - with the same
     rate-limit / back-off / resume handling as your other crawlers.
  3. ReliefWeb (UN / World Bank / NGO consultancies worldwide) - optional:
     needs a free "appname" from ReliefWeb (see RELIEFWEB_APPNAME below).

ONLY CONSULTANCY JOBS ARE KEPT
  employer is a consultancy (list of ~120 firms, or "consult/advisory" in the
  company or title, or found on a consultancy's own careers site, or a
  ReliefWeb "Consultancy" post). Recruitment agencies, staffing firms and job
  resellers are removed even if their name contains "consultants".

SCORING - career-ops rubric, rule-based (no AI)
  Uses your career-ops files when found (CAREER_OPS_DIR):
    config/profile.yml   -> your target archetypes (North Star)
    lib/score-action.mjs -> the score bands (Strong apply 4.5 / Apply 4.0 /
                            Maybe 3.0 / Skip), so both stay in sync
  The five career-ops dimensions:
    CV match ......... 1-5  your skills/tools found in the title + description
    North Star ....... 1-5  which of your archetypes the role is (primary 5,
                            secondary 4, adjacent 3, none -> 1, as career-ops)
    Comp, Culture .... unknown -> do NOT move the score (career-ops rule)
    Red flags ........ deductions: security clearance / citizenship (hard
                       stop), no visa sponsorship outside India/Ireland,
                       non-English language, Director/VP level, 10+ years,
                       driving licence, chartership/PE licence
  Global = 0.55 x CV match + 0.45 x North Star - red flags (0-5), then the
  career-ops band and decision. "why" explains every score.
  This is a quick triage. For the full A-H evaluation of the best ones, use
  career-ops itself: the "career-ops inbox" tab has ready-made pipeline lines.

OUTPUT  ->  results_consultancies_global.xlsx (next to this script)
  "Apply (4.0+)"      career-ops Apply / Strong apply
  "Maybe (3.0-3.9)"
  "All scored"        every consultancy job that matches your field
  "career-ops inbox"  lines to paste under "## Pending" in data/pipeline.md
  "Firms & sources"   which careers sites were found / searched, row counts
  "Filtered out"      agencies, non-consultancies, old, internships - with reason
  New-since-last-run rows are green and on top. If the file is open in Excel,
  a dated copy is written instead. History: seen_urls_consultancies.csv.

RUN
  python "D:\\Python_automates\\Consultancies\\consultancy_search_global.py"
  (or double-click run_consultancies.bat in the same folder)
  Takes ~25-40 min (LinkedIn waits are the slow part). Weekly is plenty.

NOTE: every careers-API address and format was taken from career-ops' own
provider code or confirmed against real postings, but Claude could not call
them itself. Check "Firms & sources" after the first run.
"""

import datetime as dt
import html
import json
import logging
import os
import random
import re
import time
import urllib.parse
from concurrent.futures import ThreadPoolExecutor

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
CAREER_OPS_DIR = os.getenv("CAREER_OPS_DIR", r"E:\Jobs applied from Dec2025 onwards\Claude_Jobs\career-ops")

# Words that make a job relevant to you (used to search the careers sites and
# to filter everything else). Keep them short - careers sites match substrings.
SEARCH_KEYWORDS = [
    "hydrolog", "hydrogeolog", "groundwater", "water resources", "flood",
    "GIS", "geospatial", "remote sensing", "earth observation",
    "environmental consultant", "EIA", "climate risk", "catchment", "water",
]
MAX_AGE_DAYS = 60                  # drop postings older than this (when a date is known)
AUTHORIZED_COUNTRIES = ["India", "Ireland"]   # "no sponsorship" is not a red flag here

# --- Consultancies' own careers systems (zero-token, career-ops style) -------
WORKDAY_BOARDS = {     # verified addresses
    "ERM": ["https://erm.wd3.myworkdayjobs.com/ERM_Careers",
            "https://erm.wd3.myworkdayjobs.com/ERM_ExperiencedProfessionals"],
    "AtkinsRealis": ["https://slihrms.wd3.myworkdayjobs.com/Careers"],
    "SLR Consulting": ["https://slrconsulting.wd103.myworkdayjobs.com/SLRCareers"],
    "ICF": ["https://icf.wd5.myworkdayjobs.com/ICFExternal_Career_Site"],
    "Fugro": ["https://fugro.wd3.myworkdayjobs.com/Careers"],
    "Stantec (Cardno)": ["https://cardno.wd3.myworkdayjobs.com/Cardno_Careers"],
    "Stantec (Morrison Hershfield)": ["https://morrisonhershfield.wd3.myworkdayjobs.com/morrisonhershfieldcareers"],
    "Guidehouse": ["https://guidehouse.wd1.myworkdayjobs.com/External"],
    "UKCEH": ["https://ceh.wd3.myworkdayjobs.com/CEH_Careers"],
}
SMARTRECRUITERS_BOARDS = {"AECOM": "AECOM2", "Egis": "EgisGroup", "RESPEC": "RESPECInc"}
GREENHOUSE_BOARDS = {"EnSafe": "ensafeinc", "Current Hydro": "currenthydro",
                     "Muon Space": "muonspace", "Urban Sky": "urbansky"}
LEVER_BOARDS = {"Foth": "foth", "Rainmaker": "make-rain"}

# Auto-discovery: each name is tried on Greenhouse / Lever / Ashby /
# SmartRecruiters / Workable / Recruitee (results cached for 30 days).
# Add any consultancy you like - if it isn't found it's listed in
# "Firms & sources" so you can add its careers URL by hand above.
DISCOVER_FIRMS = [
    "Ramboll", "Mott MacDonald", "Royal HaskoningDHV", "Sweco", "COWI", "Arcadis",
    "WSP", "Jacobs", "Tetra Tech", "GHD", "Arup", "DHI", "Deltares", "HR Wallingford",
    "JBA Consulting", "RPS", "Wood", "Hatch", "Worley", "Ricardo", "Black & Veatch",
    "CDM Smith", "Hydro-Logic", "Stillwater Sciences", "Integral Consulting",
    "Geosyntec", "Haley & Aldrich", "Brown and Caldwell", "Hazen and Sawyer",
    "Montrose Environmental", "Fathom", "Jupiter Intelligence", "XDI", "Climate X",
    "Kayrros", "ICEYE", "Planet", "EarthDaily", "Mitiga Solutions", "Cervest",
    "Floodbase", "ClimateAi", "Sylvera", "Pachama", "Cloud to Street", "Vortexa",
    "Satellogic", "Spire Global", "Overstory", "Gravity Climate",
]
# When a firm's board name differs from its company name
DISCOVER_SLUG_HINTS = {"Planet": ["planetlabs"], "Spire Global": ["spire"],
                       "Royal HaskoningDHV": ["royalhaskoningdhv", "haskoningdhv"],
                       "Mott MacDonald": ["mottmacdonald", "mottmac"],
                       "Cloud to Street": ["cloudtostreet", "floodbase"],
                       "Jupiter Intelligence": ["jupiterintel", "jupiterintelligence"]}
ATS_CACHE_DAYS = 30

# --- Job boards ---------------------------------------------------------------
LINKEDIN_LOCATIONS = ["European Union", "United Kingdom", "Ireland", "India",
                      "United Arab Emirates", "Saudi Arabia", "Singapore", "Australia"]
LINKEDIN_QUERY = ('(consultant OR consulting OR consultancy) AND (hydrology OR hydrologist OR '
                  'hydrogeologist OR groundwater OR "water resources" OR "flood risk" OR GIS OR '
                  'geospatial OR "remote sensing" OR "climate risk" OR environmental)')
INDEED_COUNTRIES = ["UK", "Ireland", "India", "Australia", "Germany", "Netherlands",
                    "united arab emirates", "saudi arabia", "Singapore", "south africa",
                    "New Zealand"]
INDEED_TERMS = ["hydrologist consultant", "GIS consultant", "environmental consultant",
                "water resources consultant"]
JOBSPY_RESULTS = 30
JOBSPY_HOURS_OLD = 24 * 30
LINKEDIN_MIN_GAP = 45
BACKOFF_SECONDS = [90, 180]
PROXIES = []

# ReliefWeb (UN / NGO / development consultancies). Free, but ReliefWeb must
# approve an app name first: fill the form linked at https://apidoc.reliefweb.int/
# (e.g. "vivek-jobsearch-x7k2"), wait for their email, then paste it here.
RELIEFWEB_APPNAME = os.getenv("RELIEFWEB_APPNAME", "")
RELIEFWEB_QUERIES = ["hydrology", "water resources", "GIS", "remote sensing",
                     "climate risk", "environmental"]

# --- Consultancy definition -------------------------------------------------
CONSULTANCY_FIRMS = [
    "wsp", "aecom", "jacobs", "arcadis", "mott macdonald", "atkins", "ramboll", "erm",
    "environmental resources management", "dhi", "tetra tech", "egis", "systra",
    "stantec", "ghd", "royal haskoning", "haskoningdhv", "black & veatch", "black and veatch",
    "cdm smith", "ricardo", "sweco", "rina", "louis berger", "worley", "fichtner",
    "lahmeyer", "nippon koei", "tractebel", "wapcos", "rites", "tata consulting engineers",
    "ipe global", "lea associates", "voyants", "deloitte", "kpmg", "ernst & young",
    " ey ", "pwc", "pricewaterhouse", "grant thornton", "accenture", "palladium",
    "dt global", "adam smith", "giz", "dalberg", "assystem", "burns & mcdonnell",
    "walter p moore", "afry", "buro happold", "verdantas", "surbana jurong",
    "tüv süd", "tuv sud", "arup", "hdr", "hatch", "cowi", "wood plc", "slr", "icf",
    "fugro", "rps", "jba", "hr wallingford", "deltares", "geosyntec", "haley & aldrich",
    "brown and caldwell", "hazen", "montrose", "golder", "amec", "mwh", "parsons",
    "kbr", "dar al-handasah", "dar group", "khatib & alami", "ecorys", "niras",
    "particip", "aecom", "binnies", "stantec", "integral consulting", "ramboll",
    "hydro-logic", "stillwater", "cardno", "morrison hershfield", "guidehouse",
    "respec", "ensafe", "foth", "eptisa", "typsa", "ineco", "idom", "ayesa",
    "artelia", "setec", "suez consulting", "sener", "ch2m", "dorsch", "gopa",
    "gauff", "hydroconseil", "hydrophil", "witteveen", "tauw", "antea", "grontmij",
    "fichtner", "sweco", "afry", "norconsult", "multiconsult", "rambøll", "cowi",
    "mcdermott", "kpmg", "ckinetics", "sambodhi", "intercontinental consultants",
    "feedback infra", "egis india", "aarvee", "theme engineering", "scott wilson",
]
CONSULT_WORDS_RE = re.compile(r"consult|advisory|advisor|adviser|key\s+expert|technical\s+assistance", re.I)

# Agencies / resellers - removed even when called "... Consultants"
INTERMEDIARY_RE = re.compile(
    r"recruit|staffing|personnel|headhunt|resourcing|placement|manpower|"
    r"talent\s+(solutions|partners|group|acquisition|network|hub)|search\s+partners|"
    r"\bhays\b|randstad|adecco|robert\s+half|michael\s+page|page\s*group|harvey\s+nash|"
    r"\bcpl\b|morgan\s+mckinley|sigmar|\breed\b|kelly\s+services|teksystems|"
    r"insight\s+global|apex\s+systems|jobgether|lensa|jooble|talentify|\bdice\b|"
    r"ziprecruiter|jobot|crossover|\bturing\b|andela|jobs\s+via|nrl\b|hydrogen\s+group|"
    r"matchtech|samuel\s+frank|allen\s*&\s*york|carrington\s+west|sanderson|"
    r"spencer\s+ogden|orion\s+group|airswift|brunel|nes\s+fircroft|fircroft", re.I)
INTERMEDIARY_TEXT_RE = re.compile(
    r"our\s+client|on\s+behalf\s+of\s+(a|our|the)\s+client|we\s+are\s+recruiting\s+for|"
    r"recruitment\s+agency|staffing\s+agency|for\s+one\s+of\s+our\s+clients|my\s+client\s+(is|are)",
    re.I)

# --- Relevance / CV match ----------------------------------------------------
DOMAIN_TERMS = [   # your field (title hits count most)
    r"hydrolog", r"hydrogeolog", r"groundwater", r"water\s+resource", r"\bwater\b", r"flood",
    r"drainage", r"catchment", r"watershed", r"river", r"hydraulic", r"stormwater",
    r"\bgis\b", r"geospatial", r"geo-spatial", r"remote\s+sensing", r"earth\s+observation",
    r"satellite", r"spatial", r"mapping", r"land[\s-]+(use|cover)", r"\beia\b", r"\besia\b",
    r"environmental\s+(impact|assessment|consult|scien|engineer|planning)", r"contaminat",
    r"climate\s+(risk|change|adaptation|resilience|data)", r"drought", r"geoscien", r"geolog",
]
TOOL_TERMS = [     # your CV's tools and methods
    r"python", r"arcgis", r"\bqgis\b", r"google\s+earth\s+engine|\bgee\b", r"postgis|postgresql",
    r"\bgdal\b", r"rasterio|xarray|geopandas", r"\bswat\b", r"hec[\s-]?(hms|ras)", r"modflow",
    r"\bmike\s?(she|11|21|flood|urban)?\b", r"\bsar\b|sentinel[\s-]?1", r"sentinel|landsat",
    r"hyperspectral", r"lidar", r"machine\s+learning|random\s+forest", r"statistic",
    r"cmip|climate\s+model", r"water\s+balance|recharge", r"multi[\s-]?criteria|\bahp\b",
    r"\bphd\b|doctorate", r"field\s*work|monitoring",
]

# --- North Star (career-ops archetypes) --------------------------------------
# Matched against the job title. Tier: primary 5 / secondary 4 / adjacent 3.
# Names mirror config/profile.yml target_roles.archetypes; the tiers there are
# used when the profile is found.
ARCHETYPES = [
    ("GIS / Remote Sensing Consultant", "primary",
     r"\bgis\b|geospatial|geo-spatial|remote\s+sensing|earth\s+observation|geomatic|"
     r"geoinformati|cartograph|spatial\s+(analyst|data|scien)"),
    ("Hydrologist / Hydrogeologist / Water Resources Specialist", "primary",
     r"hydrolog|hydrogeolog|groundwater|water\s+resource|flood|hydraulic|catchment|"
     r"watershed|drainage|stormwater|water\s+(scien|specialist|engineer|consult|modell)"),
    ("Environmental Consultant (water, EIA, environmental planning)", "secondary",
     r"environmental|\beia\b|\besia\b|contaminat|geo-?environmental|ecolog|sustainab"),
    ("Research Scientist / Postdoc (hydrology, geospatial, climate)", "secondary",
     r"research\s+(scien|associate|fellow)|scientist|postdoc"),
    ("Climate Risk / Geospatial Data Scientist", "adjacent",
     r"climate|data\s+scien|resilience|risk\s+(analyst|model)|catastrophe"),
]
TIER_SCORE = {"primary": 5, "secondary": 4, "adjacent": 3}

# --- Red flags (career-ops dimension) ----------------------------------------
HARD_STOP_RE = re.compile(
    r"security\s+clearance|\bsc\s+clear|\bdv\s+clear|\bnv1\b|\bnv2\b|baseline\s+clearance|"
    r"must\s+be\s+an?\s+(us|u\.s\.|uk|british|australian|canadian|american)\s+citizen|"
    r"(us|u\.s\.|uk|australian)\s+citizenship\s+(is\s+)?required|citizens\s+only", re.I)
NO_SPONSOR_RE = re.compile(
    r"(not|unable\s+to|cannot|can't|won't|will\s+not)\s+(provide\s+|offer\s+)?(visa\s+)?sponsor|"
    r"no\s+(visa\s+)?sponsorship|must\s+have\s+(the\s+)?(full\s+)?right\s+to\s+work|"
    r"without\s+(the\s+need\s+for\s+)?sponsorship", re.I)
LANGUAGE_RE = re.compile(
    r"(fluent|fluency|native|proficien\w*|c1|c2)\s+(in\s+)?(german|french|dutch|spanish|italian|"
    r"portuguese|polish|swedish|danish|norwegian|finnish|arabic|japanese|mandarin)|"
    r"(german|french|dutch|spanish|italian|portuguese|arabic|norwegian|swedish|danish)\s+"
    r"(language\s+)?(is\s+)?(required|mandatory|essential|fluent|native)|\(m/w/d\)|\(w/m/d\)", re.I)
SENIOR_RE = re.compile(r"\bdirector\b|\bvice\s+president\b|\bvp\b|head\s+of|\bpartner\b|\bchief\b", re.I)
JUNIOR_RE = re.compile(r"\bgraduate\b|\bjunior\b|entry[\s-]level|early\s+career|\bassistant\s+(engineer|consultant)\b", re.I)
DROP_TITLE_RE = re.compile(r"\bintern(ship)?\b|\btrainee\b|\bapprentice|\bstudent\b|\bphd\s+(student|candidate|position)", re.I)
YEARS_RE = re.compile(r"(1[0-9]|[2-9][0-9])\s*\+?\s*(years|yrs)", re.I)
LICENCE_RE = re.compile(r"chartered|chartership|\bp\.?\s?e\.?\s+licen|professional\s+engineer\s*\(pe\)|"
                        r"\bp\.?eng\b|registered\s+professional\s+(engineer|geologist)|\bpg\s+licen", re.I)
DRIVING_RE = re.compile(r"driv(ing|er'?s)\s+licen[cs]e|full\s+(clean\s+)?licen[cs]e|own\s+(transport|vehicle|car)", re.I)

# Country labels (reused from your other crawlers)
COUNTRIES = [
    "United Kingdom", "UK", "England", "Scotland", "Wales", "Ireland", "Northern Ireland",
    "United States", "USA", "Canada", "Australia", "New Zealand", "Germany", "Netherlands",
    "Belgium", "France", "Switzerland", "Austria", "Italy", "Spain", "Portugal", "Denmark",
    "Sweden", "Norway", "Finland", "Poland", "Czech Republic", "Greece", "Cyprus",
    "Singapore", "Hong Kong", "China", "Japan", "South Korea", "Taiwan", "India",
    "Saudi Arabia", "United Arab Emirates", "UAE", "Qatar", "Oman", "Kuwait", "Bahrain",
    "Israel", "Egypt", "Morocco", "South Africa", "Kenya", "Nigeria", "Ghana", "Ethiopia",
    "Brazil", "Chile", "Mexico", "Peru", "Colombia", "Malaysia", "Thailand", "Indonesia",
    "Philippines", "Vietnam", "Bangladesh", "Pakistan", "Nepal", "Sri Lanka",
]
_COUNTRY_RE = re.compile(r"\b(" + "|".join(map(re.escape, COUNTRIES)) + r")\b")
_COUNTRY_CANON = {"UK": "United Kingdom", "England": "United Kingdom", "Scotland": "United Kingdom",
                  "Wales": "United Kingdom", "Northern Ireland": "United Kingdom",
                  "USA": "United States", "UAE": "United Arab Emirates"}
_US_RE = re.compile(r",\s*(A[KLRZ]|C[AOT]|D[CE]|FL|GA|HI|I[ADLN]|K[SY]|LA|M[ADEINOST]|N[CDEHJMVY]|"
                    r"O[HKR]|PA|RI|S[CD]|T[NX]|UT|V[AT]|W[AIVY])\b|\b(Texas|California|Florida|Colorado|"
                    r"New York|Washington|Virginia|Oregon|Arizona|Georgia)\b")
_CA_RE = re.compile(r",\s*(ON|QC|BC|AB|MB|SK|NS|NB)\b|\b(Ontario|Quebec|British Columbia|Alberta)\b")

SCRIPT_DIR = os.getenv("JOBSEARCH_OUT_DIR") or os.path.dirname(os.path.abspath(__file__))
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, "results_consultancies_global.xlsx")
SEEN_URLS_PATH = os.path.join(SCRIPT_DIR, "seen_urls_consultancies.csv")
ATS_CACHE_PATH = os.path.join(SCRIPT_DIR, "ats_boards_cache.json")
HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"),
    "Accept": "application/json, text/html;q=0.9, */*;q=0.8",
    "Accept-Language": "en-GB,en;q=0.9",
}
COLS = ["title", "company", "location", "posted", "url", "source", "text", "consultancy_hint",
        "detail_api"]
MAX_JD_FETCHES = 250        # full-advert downloads per run (consultancy sites only)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
_session = None


def _sess():
    global _session
    if _session is None:
        import requests
        _session = requests.Session()
        _session.headers.update(HEADERS)
    return _session


def get_json(url, params=None, method="GET", body=None, timeout=(8, 30), tries=3):
    s = _sess()
    for attempt in range(tries):
        try:
            r = (s.post(url, json=body, params=params, timeout=timeout) if method == "POST"
                 else s.get(url, params=params, timeout=timeout))
        except Exception as e:
            if attempt == tries - 1:
                raise RuntimeError(str(e)[:100])
            time.sleep(2)
            continue
        if r.status_code == 429:
            time.sleep(min(int(r.headers.get("Retry-After", "20") or 20), 90))
            continue
        if r.status_code != 200:
            raise RuntimeError(f"HTTP {r.status_code}")
        return r.json()
    raise RuntimeError("rate limited")


def _strip_html(s):
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", str(s or ""))).strip()


def _row(**kw):
    r = {c: kw.get(c, "") for c in COLS}
    r["text"] = _strip_html(r["text"])[:8000]
    return r


def _to_date(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()
    m = re.search(r"posted\s+(today|yesterday|(\d+)\+?\s+days?\s+ago)", s, re.I)   # Workday
    if m:
        days = 0 if m.group(1).lower() == "today" else 1 if m.group(1).lower() == "yesterday" \
            else int(m.group(2)) + (1 if "+" in s else 0)
        return dt.date.today() - dt.timedelta(days=days)
    try:
        if re.fullmatch(r"\d{10,13}", s):
            x = float(s)
            return dt.datetime.fromtimestamp(x / 1000 if x > 1e11 else x, tz=dt.timezone.utc).date()
    except Exception:
        pass
    try:
        return dt.datetime.fromisoformat(s.replace("Z", "+00:00")[:25]).date()
    except Exception:
        return None


def _kw_hit(text):
    t = text or ""
    return any(re.search(re.escape(k) if not k.isupper() else r"\b" + re.escape(k) + r"\b", t, re.I)
               for k in SEARCH_KEYWORDS)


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


# ---------------------------------------------------------------------------
# career-ops files (profile archetypes + score bands)
# ---------------------------------------------------------------------------
SCORE_BANDS = [("Strong apply", 4.5, "Apply"), ("Apply", 4.0, "Apply"),
               ("Maybe", 3.0, "Consider"), ("Skip", 0.0, "Skip")]


def load_career_ops():
    notes = []
    # score bands from lib/score-action.mjs (keeps this script in sync)
    p = os.path.join(CAREER_OPS_DIR, "lib", "score-action.mjs")
    if os.path.exists(p):
        txt = open(p, encoding="utf-8").read()
        found = re.findall(r"label:\s*'([^']+)',\s*min:\s*([\d.]+|SCORE_MIN),\s*decision:\s*'([^']+)'", txt)
        if found:
            SCORE_BANDS[:] = [(lab, 0.0 if mn == "SCORE_MIN" else float(mn), dec) for lab, mn, dec in found]
            notes.append("score bands read from career-ops lib/score-action.mjs")
    else:
        notes.append("career-ops not found - using built-in career-ops score bands")
    # archetype tiers from config/profile.yml
    p = os.path.join(CAREER_OPS_DIR, "config", "profile.yml")
    if os.path.exists(p):
        txt = open(p, encoding="utf-8").read()
        tiers = dict(re.findall(r'name:\s*"([^"]+)".*?fit:\s*(primary|secondary|adjacent)', txt))
        updated = 0
        for i, (name, tier, pat) in enumerate(ARCHETYPES):
            for pname, ptier in tiers.items():
                if pname.split("(")[0].strip().lower()[:12] == name.split("(")[0].strip().lower()[:12]:
                    ARCHETYPES[i] = (pname, ptier, pat)
                    updated += 1
        notes.append(f"North Star archetypes: {updated}/{len(ARCHETYPES)} matched to your career-ops profile.yml")
    return notes


def band_for(score):
    for label, mn, decision in SCORE_BANDS:
        if score >= mn:
            return label, decision
    return "Skip", "Skip"


# ---------------------------------------------------------------------------
# Source 1: consultancies' own careers systems
# ---------------------------------------------------------------------------
_WD_RE = re.compile(r"https?://([^./]+)\.(wd\d+)\.myworkdayjobs\.com/(?:[a-z]{2}(?:-[A-Z]{2})?/)?([^/?#]+)")


def fetch_workday(firm, board_url):
    m = _WD_RE.match(board_url)
    if not m:
        raise RuntimeError("not a myworkdayjobs.com address")
    tenant, inst, site = m.groups()
    base = f"https://{tenant}.{inst}.myworkdayjobs.com"
    api = f"{base}/wday/cxs/{tenant}/{site}/jobs"
    rows, seen = [], set()
    for kw in SEARCH_KEYWORDS:
        for offset in (0, 20, 40):
            data = get_json(api, method="POST",
                            body={"appliedFacets": {}, "limit": 20, "offset": offset, "searchText": kw})
            posts = data.get("jobPostings") or []
            for p in posts:
                path = p.get("externalPath", "")
                if not path or path in seen:
                    continue
                seen.add(path)
                rows.append(_row(title=p.get("title"), company=firm, location=p.get("locationsText"),
                                 posted=_to_date(p.get("postedOn")), url=f"{base}/en-US/{site}{path}",
                                 source=f"{firm} careers (Workday)",
                                 text=" ".join(p.get("bulletFields") or []), consultancy_hint="firm",
                                 detail_api=f"{base}/wday/cxs/{tenant}/{site}{path}"))
            if len(posts) < 20:
                break
            time.sleep(0.8)
        time.sleep(0.6)
    return rows


def fetch_smartrecruiters(firm, slug):
    rows, seen = [], set()
    for kw in SEARCH_KEYWORDS:
        data = get_json(f"https://api.smartrecruiters.com/v1/companies/{slug}/postings",
                        {"q": kw, "limit": 100, "offset": 0, "status": "PUBLIC"})
        for p in data.get("content") or []:
            pid = p.get("id")
            if not pid or pid in seen:
                continue
            seen.add(pid)
            loc = p.get("location") or {}
            rows.append(_row(title=p.get("name"), company=(p.get("company") or {}).get("name") or firm,
                             location=", ".join(x for x in [loc.get("city"), loc.get("region"), loc.get("country")] if x),
                             posted=_to_date(p.get("releasedDate")),
                             url=f"https://jobs.smartrecruiters.com/{slug}/{pid}",
                             source=f"{firm} careers (SmartRecruiters)",
                             detail_api=f"https://api.smartrecruiters.com/v1/companies/{slug}/postings/{pid}",
                             text=f"{(p.get('function') or {}).get('label', '')} {(p.get('industry') or {}).get('label', '')}",
                             consultancy_hint="firm"))
        time.sleep(0.5)
    return rows


def fetch_greenhouse(firm, slug):
    data = get_json(f"https://boards-api.greenhouse.io/v1/boards/{slug}/jobs", {"content": "true"})
    return [_row(title=j.get("title"), company=firm, location=(j.get("location") or {}).get("name"),
                 posted=_to_date(j.get("updated_at") or j.get("first_published")),
                 url=j.get("absolute_url"), source=f"{firm} careers (Greenhouse)",
                 text=html.unescape(j.get("content") or ""), consultancy_hint="firm")
            for j in data.get("jobs") or []]


def fetch_lever(firm, slug):
    data = get_json(f"https://api.lever.co/v0/postings/{slug}", {"mode": "json"})
    return [_row(title=j.get("text"), company=firm,
                 location=(j.get("categories") or {}).get("location"),
                 posted=_to_date(j.get("createdAt")), url=j.get("hostedUrl"),
                 source=f"{firm} careers (Lever)",
                 text=f"{j.get('descriptionPlain') or ''} {j.get('additionalPlain') or ''}",
                 consultancy_hint="firm")
            for j in (data if isinstance(data, list) else [])]


def fetch_ashby(firm, slug):
    data = get_json(f"https://api.ashbyhq.com/posting-api/job-board/{slug}", {"includeCompensation": "true"})
    return [_row(title=j.get("title"), company=firm, location=j.get("location"),
                 posted=_to_date(j.get("publishedAt")), url=j.get("jobUrl"),
                 source=f"{firm} careers (Ashby)", text=j.get("descriptionPlain") or "",
                 consultancy_hint="firm")
            for j in data.get("jobs") or []]


def fetch_workable(firm, slug):
    data = get_json(f"https://apply.workable.com/api/v1/widget/accounts/{slug}", {"details": "true"})
    return [_row(title=j.get("title"), company=data.get("name") or firm,
                 location=", ".join(x for x in [j.get("city"), j.get("country")] if x),
                 posted=_to_date(j.get("published_on") or j.get("created_at")),
                 url=j.get("url") or j.get("application_url"), source=f"{firm} careers (Workable)",
                 text=j.get("description") or "", consultancy_hint="firm")
            for j in data.get("jobs") or []]


def fetch_recruitee(firm, slug):
    data = get_json(f"https://{slug}.recruitee.com/api/offers/")
    return [_row(title=j.get("title"), company=j.get("company_name") or firm,
                 location=j.get("location"), posted=_to_date(j.get("published_at") or j.get("created_at")),
                 url=j.get("careers_url"), source=f"{firm} careers (Recruitee)",
                 text=j.get("description") or "", consultancy_hint="firm")
            for j in data.get("offers") or []]


FETCHERS = {"greenhouse": fetch_greenhouse, "lever": fetch_lever, "ashby": fetch_ashby,
            "smartrecruiters": fetch_smartrecruiters, "workable": fetch_workable,
            "recruitee": fetch_recruitee}


def _slug_variants(name):
    base = re.sub(r"[^a-z0-9 ]", "", name.lower().replace("&", "and"))
    words = [w for w in base.split() if w not in ("group", "ltd", "limited", "inc", "plc", "the")]
    out = list(DISCOVER_SLUG_HINTS.get(name, [])) + ["".join(words), "-".join(words)]
    return list(dict.fromkeys(o for o in out if o))


# One cheap request per vendor; a board "resolves" when it exists AND lists
# at least one job (the same rule as career-ops' discover mode).
PROBES = {
    "greenhouse": (lambda s: f"https://boards-api.greenhouse.io/v1/boards/{s}/jobs", None, lambda d: d.get("jobs")),
    "lever": (lambda s: f"https://api.lever.co/v0/postings/{s}", {"mode": "json", "limit": 1},
              lambda d: d if isinstance(d, list) else None),
    "ashby": (lambda s: f"https://api.ashbyhq.com/posting-api/job-board/{s}", None, lambda d: d.get("jobs")),
    "smartrecruiters": (lambda s: f"https://api.smartrecruiters.com/v1/companies/{s}/postings",
                        {"limit": 1}, lambda d: d.get("content")),
    "workable": (lambda s: f"https://apply.workable.com/api/v1/widget/accounts/{s}", None, lambda d: d.get("jobs")),
    "recruitee": (lambda s: f"https://{s}.recruitee.com/api/offers/", None, lambda d: d.get("offers")),
}


def _probe(name):
    """career-ops `discover`-style. Returns (vendor, slug) or None."""
    for slug in _slug_variants(name):
        for vendor, (mk_url, params, pick) in PROBES.items():
            try:
                if pick(get_json(mk_url(slug), params, timeout=(5, 15), tries=1)):
                    return vendor, slug
            except Exception:
                continue
    return None


def discover_boards():
    cache = {}
    if os.path.exists(ATS_CACHE_PATH):
        try:
            cache = json.load(open(ATS_CACHE_PATH, encoding="utf-8"))
        except Exception:
            cache = {}
    today = dt.date.today()
    todo = [n for n in DISCOVER_FIRMS
            if n not in cache or (today - dt.date.fromisoformat(cache[n]["checked"])).days > ATS_CACHE_DAYS]
    if todo:
        print(f"  discovering careers systems for {len(todo)} firms (cached for {ATS_CACHE_DAYS} days)...",
              flush=True)
        with ThreadPoolExecutor(max_workers=6) as ex:
            for name, res in zip(todo, ex.map(_probe, todo)):
                cache[name] = {"vendor": res[0] if res else None, "slug": res[1] if res else None,
                               "checked": today.isoformat()}
        tmp = ATS_CACHE_PATH + ".tmp"
        json.dump(cache, open(tmp, "w", encoding="utf-8"), indent=1)
        os.replace(tmp, ATS_CACHE_PATH)
    return cache


def run_firm_sites():
    print("\n=== [1/3] Consultancies' own careers sites (career-ops zero-token method) ===", flush=True)
    rows, status = [], []
    jobs = [(f, "workday", u) for f, urls in WORKDAY_BOARDS.items() for u in urls]
    jobs += [(f, "smartrecruiters", s) for f, s in SMARTRECRUITERS_BOARDS.items()]
    jobs += [(f, "greenhouse", s) for f, s in GREENHOUSE_BOARDS.items()]
    jobs += [(f, "lever", s) for f, s in LEVER_BOARDS.items()]
    cache = discover_boards()
    for name in DISCOVER_FIRMS:
        c = cache.get(name, {})
        if c.get("vendor"):
            jobs.append((name, c["vendor"], c["slug"]))
        else:
            status.append({"source": name, "type": "auto-discovery", "rows": 0,
                           "problem": "careers system not found on Greenhouse/Lever/Ashby/"
                                      "SmartRecruiters/Workable/Recruitee - add its URL by hand if you like"})

    def one(job):
        firm, vendor, ref = job
        try:
            got = fetch_workday(firm, ref) if vendor == "workday" else FETCHERS[vendor](firm, ref)
            return job, got, ""
        except Exception as e:
            return job, [], str(e)[:120]

    with ThreadPoolExecutor(max_workers=6) as ex:
        for (firm, vendor, ref), got, err in ex.map(one, jobs):
            rel = [r for r in got if _kw_hit(f"{r['title']} {r['text'][:1500]}")]
            print(f"  {firm[:30]:30s} {vendor:15s} {len(got):4d} jobs, {len(rel):3d} in your field"
                  + (f"  ({err})" if err else ""), flush=True)
            status.append({"source": firm, "type": vendor, "rows": len(rel), "problem": err})
            rows += rel
    return rows, status


# ---------------------------------------------------------------------------
# Source 2: LinkedIn + Indeed (+ Naukri) via JobSpy
# ---------------------------------------------------------------------------
class _JobSpyErrorCatcher(logging.Handler):
    def __init__(self):
        super().__init__(level=logging.ERROR)
        self.messages = []

    def emit(self, record):
        self.messages.append(record.getMessage())


def run_jobspy():
    print("\n=== [2/3] LinkedIn + Indeed (JobSpy) ===", flush=True)
    try:
        from jobspy import scrape_jobs
    except ImportError:
        print("  jobspy not installed - skipped (pip install -U python-jobspy)")
        return [], [{"source": "LinkedIn/Indeed", "type": "job board", "rows": 0,
                     "problem": "python-jobspy not installed"}]
    if not logging.root.handlers:
        logging.root.addHandler(logging.NullHandler())
    catcher = _JobSpyErrorCatcher()
    logging.getLogger("jobspy").addHandler(catcher)

    li = [("linkedin", LINKEDIN_QUERY, loc) for loc in LINKEDIN_LOCATIONS]
    ind = [("indeed", t, c) for c in INDEED_COUNTRIES for t in INDEED_TERMS]
    calls = []
    while li or ind:              # interleave: Indeed calls space out the LinkedIn calls
        if li:
            calls.append(li.pop(0))
        for _ in range(4):
            if ind:
                calls.append(ind.pop(0))

    rows, last, disabled, totals = [], {}, set(), {"linkedin": 0, "indeed": 0}
    for site, term, loc in calls:
        if site in disabled or not _site_ok(site):
            continue
        got, attempt = 0, 0
        while True:
            gap = LINKEDIN_MIN_GAP if site == "linkedin" else 5
            if site in last:
                time.sleep(max(0, gap - (time.time() - last[site])) + random.uniform(1, 5))
            catcher.messages.clear()
            try:
                jobs = scrape_jobs(site_name=[site], search_term=term,
                                   location=loc if site == "linkedin" else None,
                                   country_indeed=loc if site == "indeed" else "Ireland",
                                   results_wanted=JOBSPY_RESULTS - got, offset=got,
                                   hours_old=JOBSPY_HOURS_OLD, proxies=PROXIES or None, verbose=0)
                err = ""
            except Exception as e:
                jobs, err = None, str(e)
            last[site] = time.time()
            n = 0 if jobs is None else len(jobs)
            for _, j in (jobs if n else pd.DataFrame()).iterrows():
                rows.append(_row(title=j.get("title"), company=j.get("company"),
                                 location=f"{j.get('location') or ''}" or loc,
                                 posted=_to_date(j.get("date_posted")),
                                 url=j.get("job_url") or j.get("job_url_direct"),
                                 source=site.capitalize(),
                                 text=f"{j.get('description') or ''} {j.get('company_industry') or ''}",
                                 consultancy_hint=str(j.get("company_industry") or "")))
            got += n
            totals[site] += n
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
                print(f"    {site:8s} | {loc:22s} | {term[:40]}: {got}", flush=True)
            break
    logging.getLogger("jobspy").removeHandler(catcher)
    status = [{"source": "LinkedIn", "type": "job board", "rows": totals["linkedin"],
               "problem": "blocked part-way" if "linkedin" in disabled else ""},
              {"source": "Indeed", "type": "job board", "rows": totals["indeed"],
               "problem": "blocked part-way" if "indeed" in disabled else ""}]
    return rows, status


# ---------------------------------------------------------------------------
# Source 3: ReliefWeb (UN / NGO / development consultancies) - optional
# ---------------------------------------------------------------------------
def run_reliefweb():
    print("\n=== [3/3] ReliefWeb (UN / NGO / development consultancies) ===", flush=True)
    if not RELIEFWEB_APPNAME:
        print("  skipped - set RELIEFWEB_APPNAME (free, see the note at the top of the settings)")
        return [], [{"source": "ReliefWeb", "type": "job board", "rows": 0,
                     "problem": "off - needs a free approved appname (RELIEFWEB_APPNAME)"}]
    rows = []
    url = f"https://api.reliefweb.int/v2/jobs?appname={urllib.parse.quote(RELIEFWEB_APPNAME)}"
    since = (dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=MAX_AGE_DAYS)).strftime("%Y-%m-%dT00:00:00+00:00")
    try:
        for q in RELIEFWEB_QUERIES:
            body = {"preset": "latest", "limit": 100, "query": {"value": q},
                    "filter": {"field": "date.created", "value": {"from": since}},
                    "fields": {"include": ["title", "url", "date.created", "date.closing",
                                           "country.name", "city.name", "source.name",
                                           "type.name", "career_categories.name", "body"]}}
            data = get_json(url, method="POST", body=body)
            for it in data.get("data") or []:
                f = it.get("fields") or {}
                types = " ".join(t.get("name", "") for t in f.get("type") or [])
                closing = _to_date((f.get("date") or {}).get("closing"))
                if closing and closing < dt.date.today():
                    continue
                rows.append(_row(
                    title=f.get("title"),
                    company=", ".join(s.get("name", "") for s in f.get("source") or []),
                    location=", ".join(c.get("name", "") for c in (f.get("city") or []) + (f.get("country") or [])),
                    posted=_to_date((f.get("date") or {}).get("created")), url=f.get("url"),
                    source="ReliefWeb", text=f"{types} {f.get('body') or ''}",
                    consultancy_hint="consultancy" if "consult" in types.lower() else types))
            time.sleep(1)
        print(f"  ReliefWeb: {len(rows)} listings")
        return rows, [{"source": "ReliefWeb", "type": "job board", "rows": len(rows), "problem": ""}]
    except Exception as e:
        print(f"  ReliefWeb failed: {e}")
        return rows, [{"source": "ReliefWeb", "type": "job board", "rows": len(rows), "problem": str(e)[:150]}]


# ---------------------------------------------------------------------------
# Filters + career-ops style scoring
# ---------------------------------------------------------------------------
def _hits(patterns, text):
    return [p for p in patterns if re.search(p, text or "", re.I)]


def _pretty(p):
    p = p.split("|")[0]
    p = re.sub(r"\[\\s-\]\??\+?|\\s\+|\\s\?|\\s\*", " ", p)          # whitespace classes -> space
    p = re.sub(r"\\b|\\|\(\?.*?\)|[\[\]?+*^$()]", "", p)
    return re.sub(r"\s+", " ", p).strip()


def is_consultancy(r):
    comp = " " + str(r["company"]).lower() + " "
    if r["consultancy_hint"] in ("firm", "consultancy"):
        return True
    if any(f in comp for f in CONSULTANCY_FIRMS):
        return True
    return bool(CONSULT_WORDS_RE.search(f"{r['company']} {r['title']} {r['consultancy_hint']}"))


def score_job(r):
    """career-ops five dimensions, rule-based. Returns dict of score parts."""
    title, text = str(r["title"]), str(r["text"])
    has_jd = len(text) >= 200
    # --- CV match
    t_dom, d_dom, tools = _hits(DOMAIN_TERMS, title), _hits(DOMAIN_TERMS, text), _hits(TOOL_TERMS, text)
    raw = 3 * len(t_dom) + min(len(d_dom), 6) + min(len(tools), 5)
    if not has_jd:
        concepts = {p for p in t_dom if not (p == r"geolog" and r"hydrogeolog" in t_dom)
                    and not (p == r"spatial" and r"geospatial" in t_dom)
                    and not (p == r"\bwater\b" and r"water\s+resource" in t_dom)}
        cv = 4 if len(concepts) >= 2 else 3 if concepts else 1
    else:
        cv = 5 if raw >= 13 else 4 if raw >= 9 else 3 if raw >= 5 else 2 if raw >= 2 else 1
    # --- North Star
    ns, arche = 1, "none of your target roles"
    for name, tier, pat in ARCHETYPES:
        if re.search(pat, title, re.I):
            if TIER_SCORE[tier] > ns:
                ns, arche = TIER_SCORE[tier], name
    # --- Red flags
    flags, penalty, hard = [], 0.0, False
    blob = f"{title} {text}"
    if HARD_STOP_RE.search(blob):
        flags.append("security clearance / citizenship required (hard stop)")
        hard = True
    country = r.get("country", "")
    if NO_SPONSOR_RE.search(text) and country not in AUTHORIZED_COUNTRIES:
        flags.append("no visa sponsorship (-1.0)")
        penalty += 1.0
    m = LANGUAGE_RE.search(blob)
    if m:
        flags.append(f"language: {m.group(0)[:30]} (-0.7)")
        penalty += 0.7
    if SENIOR_RE.search(title):
        flags.append("Director/VP/Head level (-1.0)")
        penalty += 1.0
    elif JUNIOR_RE.search(title):
        flags.append("junior/graduate level (-0.5)")
        penalty += 0.5
    y = YEARS_RE.search(text)
    if y:
        flags.append(f"{y.group(0)} experience asked (-0.5)")
        penalty += 0.5
    if DRIVING_RE.search(text):
        flags.append("driving licence / own car (-0.5)")
        penalty += 0.5
    if LICENCE_RE.search(text):
        flags.append("chartership / PE licence mentioned (-0.3)")
        penalty += 0.3
    # --- Global (comp & culture unknown -> don't move the score, per career-ops)
    g = 0.55 * cv + 0.45 * ns - penalty
    if ns == 1:
        g = min(g, 2.9)                     # career-ops: unmatched North Star is not a fit
    g = round(max(0.0, min(5.0, g)), 1)
    band, decision = band_for(g)
    if hard:
        band, decision = "Skip", "Skip (hard stop)"
    confidence = "High" if len(text) >= 800 and country else "Medium" if has_jd else "Low (title only)"
    why = (f"CV match {cv}/5 ({', '.join(_pretty(p) for p in (t_dom + tools)[:5]) or 'title only'}) · "
           f"North Star {ns}/5 ({arche}) · comp & culture unknown"
           + (f" · red flags: {'; '.join(flags)}" if flags else ""))
    return {"career_ops_score": g, "band": band, "decision": decision, "cv_match": cv,
            "north_star": ns, "archetype": arche, "red_flags": "; ".join(flags),
            "confidence": confidence, "why": why}


def _fetch_jd(api):
    """Full advert text from the consultancy's own careers API (zero-token,
    like career-ops' JD extraction)."""
    try:
        d = get_json(api, timeout=(6, 20), tries=1)
    except Exception:
        return ""
    if "jobPostingInfo" in d:                                   # Workday
        return _strip_html(d["jobPostingInfo"].get("jobDescription", ""))
    sec = (d.get("jobAd") or {}).get("sections") or {}           # SmartRecruiters
    return _strip_html(" ".join((v or {}).get("text", "") for v in sec.values() if isinstance(v, dict)))


def enrich_descriptions(df):
    need = df[(df["text"].str.len() < 200) & (df["detail_api"] != "")].index[:MAX_JD_FETCHES]
    if len(need) == 0:
        return df
    print(f"  downloading {len(need)} full adverts from consultancies' careers sites...", flush=True)
    with ThreadPoolExecutor(max_workers=6) as ex:
        texts = list(ex.map(_fetch_jd, df.loc[need, "detail_api"]))
    for i, t in zip(need, texts):
        if t:
            df.at[i, "text"] = t[:8000]
    print(f"  got {sum(1 for t in texts if t)} of them")
    return df


def process(rows):
    today = dt.date.today()
    df = pd.DataFrame(rows, columns=COLS).fillna("")
    df["title"] = df["title"].astype(str).str.replace(r"\s+", " ", regex=True).str.strip()
    df = df[(df["title"] != "") & (df["url"].astype(str).str.startswith("http"))].copy()
    df = df.drop_duplicates("url")
    n_raw = len(df)
    df["country"] = (df["location"].astype(str) + " " + df["text"].str[:300]).map(find_country)
    df["posted"] = df["posted"].map(_to_date).astype(object)
    df.loc[df["posted"].isna(), "posted"] = ""

    reasons = []
    for _, r in df.iterrows():
        blob = f"{r['title']} {r['text'][:2000]}"
        if INTERMEDIARY_RE.search(str(r["company"])) or INTERMEDIARY_TEXT_RE.search(r["text"][:2500]):
            reasons.append("Recruitment agency / job reseller")
        elif DROP_TITLE_RE.search(r["title"]):
            reasons.append("Internship / trainee / student post")
        elif not (_hits(DOMAIN_TERMS, r["title"]) or len(_hits(DOMAIN_TERMS, blob)) >= 2):
            reasons.append("")                         # not your field - silently ignored
        elif not is_consultancy(r):
            reasons.append("Not a consultancy employer")
        elif isinstance(r["posted"], dt.date) and r["posted"] < today - dt.timedelta(days=MAX_AGE_DAYS):
            reasons.append(f"Older than {MAX_AGE_DAYS} days")
        else:
            reasons.append("ok")
    df["reason"] = reasons
    filtered = df[~df["reason"].isin(["ok", ""])].copy()
    df = df[df["reason"] == "ok"].copy()
    df = enrich_descriptions(df)

    scores = pd.DataFrame([score_job(r) for _, r in df.iterrows()], index=df.index)
    df = pd.concat([df, scores], axis=1)

    # same job on several sources -> keep the best copy, list all sources
    df["_k"] = (df["title"].str.lower().str.replace(r"\W+", " ", regex=True).str.strip() + "|"
                + df["company"].astype(str).str.lower().str.replace(
                    r"\b(in|india|uk|ltd|limited|inc|group|plc)\b|\W+", " ", regex=True).str.split().str[:2].str.join(" "))
    df["_firm"] = df["source"].str.contains("careers").astype(int)
    df["_len"] = df["text"].str.len()
    seen_on = df.groupby("_k")["source"].agg(lambda s: ", ".join(dict.fromkeys(s)))
    df = df.sort_values(["_firm", "_len"], ascending=False).drop_duplicates("_k")
    df["source"] = df["_k"].map(seen_on)
    df = df.drop(columns=["_k", "_firm", "_len"])
    print(f"\n{n_raw} unique listings -> {len(df)} consultancy jobs in your field "
          f"({len(filtered)} filtered out)")
    for reason, n in filtered["reason"].value_counts().items():
        print(f"    {n:4d}  {reason}")
    return df, filtered


# ---------------------------------------------------------------------------
# Export (Excel-open safe; history only after a successful write)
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


def export(df, filtered, status, notes, output_path=OUTPUT_XLSX):
    if _locked(output_path):
        root, ext = os.path.splitext(output_path)
        output_path = f"{root} ({dt.datetime.now():%Y-%m-%d %H%M}){ext}"
        print(f"Results file is open in Excel - writing to '{os.path.basename(output_path)}' instead")
    print(f"\n=== Writing {output_path} ===")
    seen = load_seen()
    df = df.copy()
    df["is_new"] = ~df["url"].isin(seen)
    df["_d"] = pd.to_datetime(df["posted"], errors="coerce")
    df = df.sort_values(["is_new", "career_ops_score", "_d"], ascending=[False, False, False]).drop(columns="_d")
    cols = ["title", "company", "country", "location", "career_ops_score", "band", "decision",
            "cv_match", "north_star", "archetype", "red_flags", "confidence", "why",
            "posted", "is_new", "url", "source"]
    apply_ = df[df["career_ops_score"] >= 4.0][cols]
    maybe = df[(df["career_ops_score"] >= 3.0) & (df["career_ops_score"] < 4.0)][cols]
    inbox = df[df["career_ops_score"] >= 3.5].copy()
    inbox_lines = pd.DataFrame({"pipeline line (paste under ## Pending in career-ops/data/pipeline.md)": [
        f"- [ ] {r.url} | {r.company} | {r.title} | {r.location} | "
        f"posted: {r.posted if isinstance(r.posted, dt.date) else 'n/a'} | note: consultancy crawler score {r.career_ops_score} ({r.band})"
        for r in inbox.itertuples()]})
    src = pd.DataFrame(status + [{"source": "(info)", "type": "", "rows": "", "problem": n} for n in notes])
    filt = filtered[["reason", "title", "company", "location", "posted", "url", "source"]].sort_values("reason")
    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as w:
            apply_.to_excel(w, sheet_name="Apply (4.0+)", index=False)
            maybe.to_excel(w, sheet_name="Maybe (3.0-3.9)", index=False)
            df[cols].to_excel(w, sheet_name="All scored", index=False)
            inbox_lines.to_excel(w, sheet_name="career-ops inbox", index=False)
            src.to_excel(w, sheet_name="Firms & sources", index=False)
            filt.to_excel(w, sheet_name="Filtered out", index=False)
    except PermissionError:
        print(f"!! Could not write {output_path}. History not updated.")
        return -1, None
    _format(output_path)
    save_seen(seen | set(df["url"]))
    new_apply = int(apply_["is_new"].sum())
    print(f"Saved: {len(apply_)} Apply (4.0+) [{new_apply} new] | {len(maybe)} Maybe | "
          f"{len(df)} scored | {len(filt)} filtered out")
    print("Top countries:", ", ".join(f"{k} {v}" for k, v in
                                      df["country"].replace("", "unknown").value_counts().head(8).items()))
    return new_apply, output_path


def _format(path):
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = load_workbook(path)
    hf, hfill = Font(name="Arial", bold=True, color="FFFFFF", size=11), PatternFill("solid", fgColor="305496")
    bf = Font(name="Arial", size=10)
    lf = Font(name="Arial", size=10, color="0563C1", underline="single")
    newf = PatternFill("solid", fgColor="C6EFCE")
    bandf = {"Strong apply": "63BE7B", "Apply": "A9D08E", "Maybe": "FFEB84", "Skip": "F8CBAD"}
    widths = {"title": 55, "company": 26, "country": 16, "location": 24, "career_ops_score": 10,
              "band": 12, "decision": 14, "cv_match": 9, "north_star": 9, "archetype": 30,
              "red_flags": 36, "confidence": 14, "why": 80, "posted": 12, "is_new": 8, "url": 40,
              "source": 28, "reason": 34, "type": 16, "rows": 8, "problem": 80}
    for ws in wb.worksheets:
        idx = {}
        for c in ws[1]:
            c.font, c.fill = hf, hfill
            ws.column_dimensions[get_column_letter(c.column)].width = widths.get(c.value, 120 if ws.title == "career-ops inbox" else 18)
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
            if "band" in idx and row[idx["band"]].value in bandf:
                row[idx["band"]].fill = PatternFill("solid", fgColor=bandf[row[idx["band"]].value])
            if "url" in idx and str(row[idx["url"]].value or "").startswith("http"):
                row[idx["url"]].hyperlink, row[idx["url"]].font = row[idx["url"]].value, lf
    wb.save(path)


def notify_and_open(new_apply, path):
    if CLOUD:
        return
    try:
        from plyer import notification
        notification.notify(title="Consultancy job search updated",
                            message=f"{new_apply} new consultancy jobs scoring 4.0+ (career-ops Apply).",
                            timeout=10)
    except Exception:
        pass
    try:
        os.startfile(path)
    except Exception:
        print(f"Open manually: {path}")


def main():
    t0 = time.time()
    notes = load_career_ops()
    for n in notes:
        print(f"[career-ops] {n}")
    rows, status = [], []
    for fn in (run_firm_sites, run_jobspy, run_reliefweb):
        try:
            got, st = fn()
        except Exception as e:
            print(f"  {fn.__name__} FAILED ({str(e)[:120]}) - continuing")
            got, st = [], [{"source": fn.__name__, "type": "", "rows": 0, "problem": str(e)[:150]}]
        rows += got
        status += st
    print(f"\n=== SCRAPE DONE in {int((time.time() - t0) / 60)} min: {len(rows)} raw listings ===")
    if not rows:
        print("Nothing found - check your internet connection / the messages above.")
        return
    df, filtered = process(rows)
    new_apply, path = export(df, filtered, status, notes)
    if path:
        notify_and_open(new_apply, path)


if __name__ == "__main__":
    main()

# Weekly is plenty:
#   schtasks /create /tn "Consultancy Job Search" /tr "D:\Python_automates\Consultancies\run_consultancies.bat" /sc weekly /d TUE /st 08:40
