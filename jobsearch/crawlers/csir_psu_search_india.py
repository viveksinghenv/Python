"""
csir_psu_search_india.py
-------------------------
Companion to faculty_search_india.py. Crawls CSIR labs, ISRO/DOS bodies,
and water-sector + broader mini-ratna PSUs for SCIENTIST / ENGINEER
(regular, permanent, direct-recruitment) postings in:
    Civil Engineering, Environmental Engineering/Science,
    Climate Change & Adaptation, Water/Hydrology, Geoinformatics/RS.

Differences from faculty_search_india.py:
  - Looks for "Scientist", "Engineer", "Direct Recruitment" ads instead of
    faculty ads, and explicitly EXCLUDES project/contract/JRF/SRF/trainee
    postings (you said: regular Scientist/Engineer posts only).
  - Tries to extract the ad's stated upper age limit (the GENERAL/UR
    figure, ignoring category relaxations like "+5 yrs for SC/ST") and
    tags each ad "Eligible (age)" = Yes / No / Unclear, based on your
    age (CURRENT_AGE below -- edit this number yourself; it is never sent
    anywhere and this script does not store it outside this file).
  - This is TAG-ONLY, as you asked: nothing is dropped from the sheet
    even if it looks like you don't qualify -- the Eligible columns are
    there for you to sanity-check, not to trust blindly. Anything the
    regexes can't parse is marked "Unclear - check manually".

Output: ONE file, results_csir_psu_india.xlsx
  - "Relevant"     : Scientist/Engineer ads matching your disciplines,
                     sorted with new + age-eligible ones first.
  - "All Ads"       : every Scientist/Engineer ad found (any discipline).
  - "Organisations" : every org checked, pages found, ad counts, errors.

Install (same as faculty_search_india.py):
    pip install -U python-jobspy pandas openpyxl plyer requests beautifulsoup4 playwright
    playwright install chromium
"""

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
# YOUR ELIGIBILITY SETTINGS -- edit these, nothing here is uploaded/stored.
# ---------------------------------------------------------------------------
# Read from the MY_AGE environment variable / GitHub secret so it never
# sits in the (public) repository. Unset -> every ad is "Unclear".
CURRENT_AGE = int(os.getenv("MY_AGE", "0") or 0) or None
MIN_ACCEPTABLE_AGE_LIMIT = CURRENT_AGE   # ad's stated UR/general age limit must be >= this to tag "Yes"

# ---------------------------------------------------------------------------
# ORGANISATIONS - (name, group, homepage). Add/remove freely, same pattern
# as INSTITUTES in faculty_search_india.py. "group" is just a tag used in
# the output so you can filter the sheet by CSIR / ISRO-DOS / Water-PSU / PSU.
# ---------------------------------------------------------------------------
ORGANISATIONS = [
    # --- CSIR central recruitment portal (most Scientist ads route through
    # this even when they also appear on the lab's own site - check first).
    # NOTE: this is the "Recruitment and Assessment Board (RAB)", not "RAC"
    # -- the earlier RAC url (rac.csir.res.in) does not resolve at all. ---
    ("CSIR - Recruitment & Assessment Board (RAB)", "CSIR-Central", "https://rab.csir.res.in"),
    ("CSIR HQ", "CSIR-Central", "https://www.csir.res.in"),

    # --- CSIR labs most relevant to your disciplines ---
    ("CSIR-NGRI (Geophysical Research)", "CSIR", "https://www.ngri.res.in"),
    ("CSIR-NEERI (Environmental Engg)", "CSIR", "https://www.neeri.res.in"),
    ("CSIR-CRRI (Road Research)", "CSIR", "https://www.crridom.gov.in"),
    ("CSIR-CBRI (Building Research)", "CSIR", "https://www.cbri.res.in"),
    ("CSIR-SERC (Structural Engg)", "CSIR", "https://www.serc.res.in"),
    ("CSIR-CIMFR (Mining & Fuel Research)", "CSIR", "https://www.cimfr.res.in"),
    ("CSIR-NIO (Oceanography)", "CSIR", "https://www.nio.org"),
    ("CSIR-4PI (Climate/Earth System Modelling)", "CSIR", "https://www.csir4pi.in"),
    ("CSIR-CSMCRI (Salt & Marine Chemicals)", "CSIR", "https://www.csmcri.res.in"),
    ("CSIR-IMMT (Minerals & Materials Tech)", "CSIR", "https://www.immt.res.in"),
    ("CSIR-NML (Metallurgical Laboratory)", "CSIR", "https://www.nmlindia.org"),
    ("CSIR-NBRI (Botanical Research)", "CSIR", "https://www.nbri.res.in"),
    ("CSIR-NISCPR (Science Communication & Policy)", "CSIR", "https://www.niscpr.res.in"),
    ("CSIR-CMERI (Mechanical Engg Research)", "CSIR", "https://www.cmeri.res.in"),
    ("CSIR-IICT (Chemical Technology)", "CSIR", "https://www.iict.res.in"),
    ("CSIR-IITR (Toxicology Research)", "CSIR", "https://www.iitr.res.in"),
    ("CSIR-IHBT (Himalayan Bioresource Tech)", "CSIR", "https://www.ihbt.res.in"),
    ("CSIR-CGCRI (Glass & Ceramic Research)", "CSIR", "https://www.cgcri.res.in"),
    ("CSIR-CECRI (Electrochemical Research)", "CSIR", "https://www.cecri.res.in"),
    ("CSIR-CFTRI (Food Technological Research)", "CSIR", "https://www.cftri.res.in"),
    ("CSIR-CLRI (Leather Research)", "CSIR", "https://www.clri.org"),
    ("CSIR-NPL (Physical Laboratory)", "CSIR", "https://www.nplindia.org"),
    ("CSIR-NCL (Chemical Laboratory)", "CSIR", "https://www.ncl-india.org"),
    ("CSIR-CDRI (Drug Research)", "CSIR", "https://www.cdri.res.in"),
    ("CSIR-IGIB (Genomics & Integrative Biology)", "CSIR", "https://www.igib.res.in"),
    ("CSIR-IMTECH (Microbial Technology)", "CSIR", "https://www.imtech.res.in"),
    ("CSIR-CSIO (Scientific Instruments)", "CSIR", "https://www.csio.res.in"),
    ("CSIR-IIP (Petroleum)", "CSIR", "https://www.iip.res.in"),
    ("CSIR-CEERI (Electronics Engg Research)", "CSIR", "https://www.ceeri.res.in"),
    ("CSIR-NIIST (Interdisciplinary Sci & Tech)", "CSIR", "https://www.niist.res.in"),
    ("CSIR-CIMAP (Medicinal & Aromatic Plants)", "CSIR", "https://www.cimap.res.in"),
    ("CSIR-IIIM (Integrative Medicine)", "CSIR", "https://www.iiim.res.in"),

    # --- ISRO / Dept. of Space bodies -- strong fit for your remote sensing/
    # geospatial background ---
    ("ISRO (centralised careers)", "ISRO-DOS", "https://www.isro.gov.in/Careers.html"),
    ("NRSC - National Remote Sensing Centre", "ISRO-DOS", "https://www.nrsc.gov.in"),
    ("SAC - Space Applications Centre", "ISRO-DOS", "https://www.sac.gov.in"),
    ("IIRS - Indian Institute of Remote Sensing", "ISRO-DOS", "https://www.iirs.gov.in"),
    # needs "www." -- the bare domain doesn't route at all (confirmed by a
    # connection timeout once www was dropped). The real problem is that
    # this server only speaks an old TLS/cipher combo modern clients
    # reject by default; requests_fetch() now retries those with a
    # relaxed legacy-TLS adapter before giving up.
    ("NESAC - North Eastern Space Applications Centre", "ISRO-DOS", "https://www.nesac.gov.in"),
    ("PRL - Physical Research Laboratory", "ISRO-DOS", "https://www.prl.res.in"),

    # --- Water-sector PSUs / central bodies ---
    # .gov.in doesn't resolve -- confirmed working domain is .co.in
    ("WAPCOS Limited", "Water-PSU", "https://www.wapcos.co.in"),
    ("NHPC Limited", "Water-PSU", "https://www.nhpcindia.com"),
    ("SJVN Limited", "Water-PSU", "https://www.sjvn.nic.in"),
    ("THDC India Limited", "Water-PSU", "https://www.thdc.co.in"),
    ("National Mission for Clean Ganga (NMCG)", "Water-PSU", "https://nmcg.nic.in"),
    ("Central Water Commission (CWC)", "Water-PSU", "https://cwc.gov.in"),
    ("National Institute of Hydrology (NIH Roorkee)", "Water-PSU", "https://www.nihroorkee.gov.in"),
    ("Central Ground Water Board (CGWB)", "Water-PSU", "https://cgwb.gov.in"),
    ("Geological Survey of India (GSI)", "Water-PSU", "https://www.gsi.gov.in"),

    # --- Broader mini-ratna / other PSUs (civil/infra-adjacent; many ads
    # will be "Other dept" for your disciplines but included per your
    # request - the discipline tagging will sort the signal from noise) ---
    ("Engineers India Limited (EIL)", "PSU", "https://www.engineersindia.com"),
    ("RITES Limited", "PSU", "https://www.rites.com"),
    ("IRCON International Limited", "PSU", "https://www.ircon.org"),
    ("NBCC (India) Limited", "PSU", "https://www.nbccindia.in"),
    ("HSCC (India) Limited", "PSU", "https://www.hsccltd.co.in"),
    ("National Projects Construction Corp (NPCC)", "PSU", "https://npcc.gov.in"),
    ("MECON Limited", "PSU", "https://www.meconlimited.co.in"),
    ("CMPDI Limited (Coal India subsidiary)", "PSU", "https://www.cmpdi.co.in"),
    ("NMDC Limited", "PSU", "https://www.nmdc.co.in"),
]

# Optional: exact recruitment/advertisement pages, used INSTEAD of
# auto-discovery for that organisation -- fill in once the Organisations
# tab says "no recruitment page found". These six were confirmed directly
# (2026-09 run) after the homepage auto-discovery failed or missed them.
RECRUITMENT_PAGES = {
    "WAPCOS Limited": ["https://www.wapcos.co.in/english/career/"],
    "National Projects Construction Corp (NPCC)": ["http://npcc.gov.in/CurrentOpening.aspx"],
    "MECON Limited": ["https://careers.meconlimited.co.in/"],
    "NMDC Limited": ["https://www.nmdc.co.in/careers"],
    "HSCC (India) Limited": ["http://www.hsccltd.co.in/career.html"],
    "IIRS - Indian Institute of Remote Sensing": ["https://www.iirs.gov.in/Vacancies"],
}

JOBSPY_TERMS = [
    "Scientist Civil Engineering",
    "Scientist Environmental",
    "Scientist Hydrology",
    "Scientist Geoinformatics",
    "Scientist Remote Sensing",
    "Engineer Civil CSIR",
]
JOBSPY_SITES = ["naukri", "linkedin", "indeed"]
RESULTS_PER_TERM = 25
HOURS_OLD = 24 * 45

# ---------------------------------------------------------------------------
# Matching rules
# ---------------------------------------------------------------------------
CAREERS_LINK_RE = re.compile(
    r"recruit|career|\bjobs?\b|vacanc|employment|opportunit|join\s+us|"
    r"work\s+with\s+us|advertisement|notification|openings",
    re.I,
)
SCIENTIST_RE = re.compile(
    r"\bscientist\b|\bengineer\b|\bgrade\s*[a-z]?\s*(i|ii|iii|1|2|3)?\b|"
    r"direct\s+recruitment|scientific\s+officer",
    re.I,
)
RECRUIT_RE = re.compile(
    r"recruit|advertisement|\badvt\b|vacanc|position|opening|appl(y|ication)|"
    r"notification|post\s+of|walk[\s-]*in|invit|hiring|career",
    re.I,
)
EXCLUDE_RE = re.compile(
    r"junior\s+research\s+fellow|\bjrf\b|\bsrf\b|project\s+(assistant|associate|"
    r"staff|engineer|scientist|fellow)|research\s+associate|\bra\b|trainee|"
    r"apprentice|tender|admission|contractual|consolidated\s+pay|contract\s+basis|"
    r"temporary|purely\s+temporary|outsourc|\bphd\s+(admission|programme|program)|"
    r"guest\s+house|staff\s+(directory|profile|list)|our\s+scientists?|"
    r"scientist\s+(directory|profile|list)",
    re.I,
)
DISCIPLINES = {
    "Civil": r"civil",
    "Environmental": r"environment",
    "Climate": r"climate|adaptation",
    "Water/Hydrology": r"water\s+resource|hydrolog|hydraulic|hydro|groundwater",
    "Geo/RS": r"geoinformatic|geo-informatic|remote\s+sensing|geospatial|\bgis\b|"
              r"earth\s+science|geophysic|geolog",
    "Mining/Geotech": r"mining|geotechnic|geotech",
    "Sustainability": r"sustainab|disaster",
}
AGE_RANGE_RE = re.compile(r"(\d{2})\s*(?:-|to)\s*(\d{2})\s*years", re.I)
AGE_LIMIT_RE = re.compile(
    r"(?:upper\s+age\s+limit|maximum\s+age|age\s+limit|not\s+exceed(?:ing)?|"
    r"should\s+not\s+exceed)\D{0,20}?(\d{2})\s*(?:years|yrs)?",
    re.I,
)

MAX_CAREERS_PAGES = 5
MAX_SUBPAGES = 4
REQUEST_TIMEOUT = 25
WORKERS = 8
USE_PLAYWRIGHT_FALLBACK = True

SCRIPT_DIR = os.getenv("JOBSEARCH_OUT_DIR") or os.path.dirname(os.path.abspath(__file__))
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, "results_csir_psu_india.xlsx")
SEEN_URLS_PATH = os.path.join(SCRIPT_DIR, "seen_urls_csir_psu.csv")

HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"),
    "Accept-Language": "en-US,en;q=0.9",
}


# ---------------------------------------------------------------------------
# Fetching (identical approach to faculty_search_india.py)
# ---------------------------------------------------------------------------
def _legacy_tls_session():
    """A handful of older .gov.in servers (e.g. NESAC) only support
    outdated TLS versions/ciphers that OpenSSL rejects by default at its
    normal security level. This session relaxes that (SECLEVEL=0, no
    hostname/cert checking) ONLY as a last-resort fallback for read-only
    fetches of public pages -- never used unless the normal request
    already failed on an SSL error."""
    import requests
    import ssl
    from requests.adapters import HTTPAdapter

    class _LegacyTLSAdapter(HTTPAdapter):
        def init_poolmanager(self, *args, **kwargs):
            ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE
            try:
                ctx.set_ciphers("DEFAULT:@SECLEVEL=0")
            except ssl.SSLError:
                pass
            ctx.minimum_version = ssl.TLSVersion.TLSv1
            kwargs["ssl_context"] = ctx
            return super().init_poolmanager(*args, **kwargs)

    s = requests.Session()
    s.mount("https://", _LegacyTLSAdapter())
    return s


def requests_fetch(url, _retries=1):
    """Many .gov.in / .res.in sites are flaky (slow DNS, brief outages) --
    retry once after a short pause before giving up, since a lot of the
    'homepage failed' results on a single run are transient, not dead
    domains. If the failure is SSL-shaped, also try a legacy-TLS session
    before giving up (see _legacy_tls_session)."""
    import requests
    import urllib3
    last_exc = None
    for attempt in range(_retries + 1):
        try:
            try:
                r = requests.get(url, headers=HEADERS, timeout=REQUEST_TIMEOUT)
            except requests.exceptions.SSLError:
                urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
                try:
                    r = requests.get(url, headers=HEADERS, timeout=REQUEST_TIMEOUT, verify=False)
                except requests.exceptions.SSLError:
                    r = _legacy_tls_session().get(url, headers=HEADERS, timeout=REQUEST_TIMEOUT, verify=False)
            r.raise_for_status()
            ctype = r.headers.get("Content-Type", "")
            if "html" not in ctype and "text" not in ctype:
                return r.url, ""
            r.encoding = r.apparent_encoding or r.encoding
            return r.url, r.text
        except Exception as e:
            last_exc = e
            if attempt < _retries:
                time.sleep(2)
    raise last_exc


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
    if len(parts) >= 3 and parts[-2] in ("ac", "edu", "gov", "res", "co", "nic"):
        return ".".join(parts[-3:])
    return ".".join(parts[-2:])


def disciplines_in(text):
    hits = [name for name, pat in DISCIPLINES.items() if re.search(pat, text or "", re.I)]
    return ", ".join(hits)


def extract_age_limit(text):
    """Best-effort extraction of the GENERAL/UR upper age limit mentioned in
    an ad. Returns an int, or None if nothing matched. Relaxation clauses
    ('+5 years for SC/ST') are intentionally ignored - we want the base
    figure, per your request to check general-category eligibility only."""
    if not text:
        return None
    m = AGE_RANGE_RE.search(text)
    if m:
        return int(m.group(2))
    m = AGE_LIMIT_RE.search(text)
    if m:
        return int(m.group(1))
    return None


def eligibility_tag(age_limit):
    if age_limit is None or MIN_ACCEPTABLE_AGE_LIMIT is None:
        return "Unclear - check manually"
    return "Yes" if age_limit >= MIN_ACCEPTABLE_AGE_LIMIT else f"No (limit {age_limit})"


def _is_scientist_ad(text, href):
    blob = f"{text} {urllib.parse.unquote(href)}"
    if EXCLUDE_RE.search(blob):
        return False
    return bool(SCIENTIST_RE.search(blob) and RECRUIT_RE.search(blob))


# ---------------------------------------------------------------------------
# Per-organisation crawl
# ---------------------------------------------------------------------------
def crawl_org(name, group, home, fetch):
    status = {"organisation": name, "group": group, "homepage": home,
              "pages_checked": "", "ads_found": 0, "matching_ads": 0, "status": ""}
    items = []
    site = _site_key(home)

    if name in RECRUITMENT_PAGES:
        start_pages = list(RECRUITMENT_PAGES[name])
        final_home = home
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
            if _site_key(u) != site and not re.search(r"recruit|career|vacanc", text, re.I):
                continue
            seen_c.add(u)
            score = 2 * bool(re.search(r"recruit", blob, re.I)) + bool(re.search(r"career|vacanc", blob, re.I))
            cands.append((score, u))
        cands.sort(key=lambda x: -x[0])
        start_pages = [u for _, u in cands[:MAX_CAREERS_PAGES]]
        items += _harvest(name, group, final_home, links)
        if not start_pages:
            status["status"] = status["status"] or "no recruitment page found on homepage"

    checked, queue, visited = [], list(start_pages), set()
    sub_budget = MAX_SUBPAGES
    while queue:
        u = queue.pop(0)
        if u in visited:
            continue
        visited.add(u)
        if re.search(r"\.(jpg|png|zip)$", u, re.I):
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
        items += _harvest(name, group, final_u, links)

        page_title = (soup.title.get_text(" ", strip=True) if soup.title else "") or final_u
        h = soup.find(["h1", "h2"])
        heading = h.get_text(" ", strip=True) if h else ""
        body = soup.get_text(" ", strip=True)
        if re.search(r"scientist|engineer|recruit", f"{page_title} {heading}", re.I) and RECRUIT_RE.search(body):
            if not EXCLUDE_RE.search(body[:3000]):
                items.append(_row(name, group, f"[Recruitment page] {heading or page_title}",
                                  final_u, final_u, body[:20000]))

        if sub_budget > 0:
            for lu, text, _ in links:
                if lu in visited or (_site_key(lu) != site and not re.search(r"recruit|career|vacanc", text, re.I)):
                    continue
                if re.search(r"recruit|career|vacanc|notification|advertisement", f"{text} {lu}", re.I) \
                        and not EXCLUDE_RE.search(text) and not re.search(r"\.(pdf|jpg|png)$", lu, re.I):
                    queue.append(lu)
                    sub_budget -= 1
                    if sub_budget == 0:
                        break

    status["pages_checked"] = "\n".join(checked)
    uniq = {it["url"]: it for it in items}
    items = list(uniq.values())
    status["ads_found"] = len(items)
    status["matching_ads"] = sum(1 for it in items if it["disciplines"])
    if items:
        status["status"] = "ok"
    elif not status["status"]:
        status["status"] = "recruitment pages found, but no current Scientist/Engineer ads detected"
    return items, status


def _row(name, group, title, url, found_on, text_for_tags):
    disc = disciplines_in(text_for_tags)
    age_limit = extract_age_limit(text_for_tags)
    return {
        "organisation": name, "group": group, "title": (title or "")[:300],
        "disciplines": disc,
        "scope": "Discipline match" if disc else "Other dept",
        "age_limit_found": age_limit if age_limit is not None else "",
        "eligible_age": eligibility_tag(age_limit),
        "url": url, "found_on": found_on, "source": "org site",
    }


def _harvest(name, group, page_url, links):
    out = []
    for u, text, ctx in links:
        if not _is_scientist_ad(ctx, u):
            continue
        title = text if len(text) >= 10 else ctx
        out.append(_row(name, group, title, u, page_url, f"{ctx} {urllib.parse.unquote(u)}"))
    return out


def run_orgs():
    print(f"\n=== [1/2] Crawling {len(ORGANISATIONS)} organisations ===")
    try:
        import requests  # noqa: F401
        from bs4 import BeautifulSoup  # noqa: F401
    except ImportError:
        print("Run: pip install requests beautifulsoup4")
        return [], []

    all_items, statuses = [], {}
    with ThreadPoolExecutor(max_workers=WORKERS) as ex:
        futs = {ex.submit(crawl_org, n, g, h, requests_fetch): n for n, g, h in ORGANISATIONS}
        for f in as_completed(futs):
            n = futs[f]
            try:
                items, st = f.result()
            except Exception as e:
                items, st = [], {"organisation": n, "status": f"crashed: {e}"}
            all_items += items
            statuses[n] = st
            print(f"  {n:45s} {st.get('ads_found', 0):3d} ads  | {st.get('status', '')}")

    retry = [(n, g, h) for n, g, h in ORGANISATIONS
             if statuses[n].get("ads_found", 0) == 0
             and (statuses[n].get("_needs_browser") or "failed" in statuses[n].get("status", "")
                  or "no recruitment page" in statuses[n].get("status", ""))]
    if retry and USE_PLAYWRIGHT_FALLBACK:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            print("(Playwright not installed - skipping browser retry)")
            retry = []
        if retry:
            print(f"\n  Retrying {len(retry)} organisations with a headless browser...")
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                for n, g, h in retry:
                    # A fresh context+page per org avoids a failed goto's
                    # error-page load racing with the next org's goto on a
                    # shared page ("interrupted by another navigation").
                    ctx = browser.new_context(user_agent=HEADERS["User-Agent"], ignore_https_errors=True)
                    page = ctx.new_page()
                    pw_fetch = make_playwright_fetch(page)
                    try:
                        items, st = crawl_org(n, g, h, pw_fetch)
                        st["status"] = f"(browser) {st['status']}"
                    except Exception as e:
                        items, st = [], {**statuses[n], "status": f"browser retry failed: {str(e)[:80]}"}
                    finally:
                        ctx.close()
                    all_items += items
                    statuses[n] = st
                    print(f"  {n:45s} {st.get('ads_found', 0):3d} ads  | {st.get('status', '')}")
                browser.close()

    status_rows = []
    for n, g, h in ORGANISATIONS:
        st = statuses.get(n, {})
        st.pop("_needs_browser", None)
        status_rows.append({"organisation": n, "group": g, "homepage": h, **st})
    print(f"Organisation crawl: {len(all_items)} Scientist/Engineer ads")
    return all_items, status_rows


# ---------------------------------------------------------------------------
# Job boards via JobSpy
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
                if not SCIENTIST_RE.search(title) or EXCLUDE_RE.search(title):
                    continue
                desc = str(j.get("description") or "")
                text = f"{title} {j.get('company') or ''} {desc[:2000]}"
                disc = disciplines_in(title) or disciplines_in(term)
                age_limit = extract_age_limit(desc)
                rows.append({
                    "organisation": j.get("company"), "group": "job board",
                    "title": title, "disciplines": disc,
                    "scope": "Discipline match" if disciplines_in(text) else "From search term",
                    "age_limit_found": age_limit if age_limit is not None else "",
                    "eligible_age": eligibility_tag(age_limit),
                    "url": j.get("job_url") or j.get("job_url_direct"),
                    "found_on": j.get("location"), "source": site,
                })
                n_site += 1
            time.sleep(3)
        print(f"  {site:8s}: {n_site} Scientist/Engineer postings")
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
    cols = ["organisation", "group", "title", "disciplines", "scope",
            "age_limit_found", "eligible_age", "url", "found_on", "source"]
    df = pd.DataFrame(items, columns=cols)
    df = df.dropna(subset=["url"]).drop_duplicates(subset="url")
    df["title"] = df["title"].fillna("").str.replace(r"\s+", " ", regex=True).str.strip()
    df = df.drop_duplicates(subset=["organisation", "title"])

    seen = load_seen()
    df["is_new"] = ~df["url"].isin(seen)
    scope_rank = {"Discipline match": 0, "From search term": 1, "Other dept": 2}
    elig_rank = {"Yes": 0, "Unclear - check manually": 1}
    df["_r"] = df["scope"].map(scope_rank).fillna(3)
    df["_e"] = df["eligible_age"].map(elig_rank).fillna(2)
    df = df.sort_values(["is_new", "_e", "_r", "group", "organisation"],
                        ascending=[False, True, True, True, True]).drop(columns=["_r", "_e"])
    out_cols = ["organisation", "group", "title", "disciplines", "scope",
                "age_limit_found", "eligible_age", "is_new", "url", "found_on", "source"]
    relevant = df[df["scope"] != "Other dept"][out_cols]
    all_df = df[out_cols]

    orgs = pd.DataFrame(status_rows)
    for c in ["organisation", "group", "homepage", "ads_found", "matching_ads", "status", "pages_checked"]:
        if c not in orgs.columns:
            orgs[c] = None
    orgs = orgs[["organisation", "group", "homepage", "ads_found", "matching_ads", "status", "pages_checked"]]
    orgs = orgs.sort_values(["matching_ads", "ads_found"], ascending=False, na_position="last")

    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as w:
            relevant.to_excel(w, sheet_name="Relevant", index=False)
            all_df.to_excel(w, sheet_name="All Ads", index=False)
            orgs.to_excel(w, sheet_name="Organisations", index=False)
    except PermissionError:
        print(f"!! {output_path} is open in Excel - close it and run again (history not updated).")
        return -1

    _format(output_path)
    pd.DataFrame({"url": sorted(seen | set(df["url"]))}).to_csv(SEEN_URLS_PATH, index=False)
    new_rel = int((relevant["is_new"]).sum())
    print(f"Saved: {len(relevant)} relevant ({new_rel} new), {len(all_df)} total ads, "
          f"{len(orgs)} organisations listed")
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
    eligf = PatternFill("solid", fgColor="FFEB9C")
    widths = {"organisation": 38, "group": 14, "title": 65, "disciplines": 24, "scope": 18,
              "age_limit_found": 14, "eligible_age": 22, "is_new": 8, "url": 45, "found_on": 30,
              "source": 12, "homepage": 30, "ads_found": 10, "matching_ads": 12, "status": 45,
              "pages_checked": 60}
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
            unclear = "eligible_age" in idx and str(row[idx["eligible_age"]].value).startswith("Unclear")
            for c in row:
                c.font = bf
                c.alignment = Alignment(vertical="top", wrap_text=(ws.title == "Organisations"))
                if new:
                    c.fill = newf
                elif unclear:
                    c.fill = eligf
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
        notification.notify(title="CSIR/PSU search (India) updated",
                            message=f"{new_rel} new relevant Scientist/Engineer advert(s).", timeout=10)
    except Exception:
        pass
    try:
        os.startfile(OUTPUT_XLSX)
    except Exception:
        print(f"Open manually: {OUTPUT_XLSX}")


def main():
    org_items, status_rows = run_orgs()
    board_items = run_jobspy()
    res = export(org_items + board_items, status_rows)
    if res >= 0:
        notify_and_open(res)


if __name__ == "__main__":
    main()

# Schedule alongside your other crawlers, e.g.:
#   schtasks /create /tn "India CSIR PSU Search" /tr "D:\Python_automates\run_csir_psu_search.bat" /sc weekly /d MON /st 09:45
