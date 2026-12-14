"""
email_alerts.py - reads job-ALERT emails from your Gmail (read-only) and turns
them into job rows, so LinkedIn / Naukri / Indeed - which block cloud
scrapers - still reach your daily digest.

How it works
  1. On each site you create saved-search job alerts (daily) that email your
     Gmail address. That is within the sites' own rules.
  2. This script logs in to Gmail over IMAP with an APP PASSWORD (not your
     normal password), opens the mailbox READ-ONLY, and reads alert emails
     from the last EMAIL_LOOKBACK_DAYS days.
  3. Job links + titles are pulled out of each email, de-duplicated, marked
     new / seen, and written to results_email_alerts.xlsx.

Needs the environment variables / GitHub secrets
  GMAIL_ADDRESS        e.g. yourname@gmail.com
  GMAIL_APP_PASSWORD   16-character app password (Google Account -> Security
                       -> 2-Step Verification -> App passwords)
Without them the script just says "skipped" and exits normally.

NOTE: alert-email layouts were taken from real alert formats but could not be
tested against your inbox from Claude's side - check the "email" counts in
the Telegram digest after the first run.
"""

import datetime as dt
import email
import imaplib
import os
import re
import urllib.parse
from email.header import decode_header

import pandas as pd

LOOKBACK_DAYS = int(os.getenv("EMAIL_LOOKBACK_DAYS", "3"))
MAILBOX = '"[Gmail]/All Mail"'      # includes mails your Gmail filters archive

# sender (substring of the From address) -> provider label
PROVIDERS = {
    "linkedin.com": "LinkedIn alert",
    "indeed.com": "Indeed alert",
    "naukri.com": "Naukri alert",
    "jobs.ac.uk": "jobs.ac.uk alert",
    "nature.com": "Nature Careers alert",
    "euraxess": "EURAXESS alert",
    "RTD-ERA-TALENT-PLATFORM@ec.europa.eu": "EURAXESS alert",   # EURAXESS's real sender
    "eurojobs": "Eurojobs alert",
    "researchgatemail.net": "ResearchGate alert",
    "timeshighereducation.com": "THE alert",
    "devnetjobsindia": "DevNet alert",
    "glassdoor": "Glassdoor alert",
    "researchgate": "ResearchGate alert",
    "eurosciencejobs.com": "EuroScienceJobs alert",
    "academicpositions.com": "AcademicPositions alert",
    "jobs2web.com": "Employer alert (SuccessFactors)",   # AIB, University of Helsinki, ...
    "devex.com": "Devex alert",
    "wsp.com": "WSP alert",
    "irishjobs.ie": "IrishJobs alert",
    "gis-jobs-round-up": "GIS Jobs newsletter",   # karomapper+gis-jobs-round-up@substack.com
}

# Links that ARE a job advert, per provider (others are ignored)
JOB_LINK = {
    "LinkedIn alert": re.compile(r"linkedin\.com/(comm/)?jobs/view/(\d+)", re.I),
    "Indeed alert": re.compile(r"indeed\.[a-z.]+/(rc/clk|viewjob|pagead/clk|m/viewjob)|jk=[0-9a-f]{8,}|"
                               r"cts\.indeed\.com", re.I),
    "Naukri alert": re.compile(r"naukri\.com/(job-listings|.*jobid=|mnjuser/.*job)|click\.naukri", re.I),
    "jobs.ac.uk alert": re.compile(r"jobs\.ac\.uk/job/", re.I),
    "Nature Careers alert": re.compile(r"naturecareers/job/|nature\.com/.*job", re.I),
    "EURAXESS alert": re.compile(r"euraxess\.ec\.europa\.eu/jobs/\d+", re.I),
    "THE alert": re.compile(r"unijobs/listing/\d+", re.I),
    "DevNet alert": re.compile(r"JobDescription", re.I),
    "Glassdoor alert": re.compile(r"glassdoor\.[a-z.]+/(job-listing|partner/jobListing)", re.I),
    "ResearchGate alert": re.compile(r"researchgate\.net/job/", re.I),
    "Eurojobs alert": re.compile(r"eurojobs\.com/.*(job|vacanc)", re.I),
    "EuroScienceJobs alert": re.compile(r"eurosciencejobs\.com/job", re.I),
    "AcademicPositions alert": re.compile(r"academicpositions\.[a-z.]+/ad/", re.I),
    "Devex alert": re.compile(r"devex\.com/(jobs|funding|projects)", re.I),
    "IrishJobs alert": re.compile(r"irishjobs\.ie/.*job", re.I),
}
# Senders without a specific pattern, or whose links are all tracking
# redirects: accept links that look like a job advert.
GENERIC_JOB_LINK = re.compile(r"job|vacanc|position|career|opportunit|/ad/|listing|requisition|apply", re.I)
NOT_A_TITLE = re.compile(
    r"unsubscribe|view all|see all|see more|manage|settings|preferences|privacy|help|"
    r"terms|download|app store|google play|sign in|log ?in|apply now|^apply$|view job|"
    r"search jobs|jobs? alert|update your|upload|profile|recommended|feedback|"
    r"\bfollow\b|edit alert|create alert|why am i|learn more|^\s*$", re.I)

SCRIPT_DIR = os.getenv("JOBSEARCH_OUT_DIR") or os.path.dirname(os.path.abspath(__file__))
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, "results_email_alerts.xlsx")
SEEN_PATH = os.path.join(SCRIPT_DIR, "seen_urls_email.csv")


def _dec(s):
    out = ""
    for part, enc in decode_header(s or ""):
        out += part.decode(enc or "utf-8", errors="replace") if isinstance(part, bytes) else part
    return out


def _html_of(msg):
    html, text = "", ""
    for part in msg.walk():
        ctype = part.get_content_type()
        if part.get_content_maintype() == "multipart":
            continue
        try:
            payload = part.get_payload(decode=True)
            if payload is None:
                continue
            s = payload.decode(part.get_content_charset() or "utf-8", errors="replace")
        except Exception:
            continue
        if ctype == "text/html":
            html += s
        elif ctype == "text/plain":
            text += s
    return html, text


def canonical(url, provider):
    """Strip tracking so the same job from two emails dedups to one link."""
    m = re.search(r"linkedin\.com/(?:comm/)?jobs/view/(\d+)", url, re.I)
    if m:
        return f"https://www.linkedin.com/jobs/view/{m.group(1)}/"
    q = urllib.parse.parse_qs(urllib.parse.urlparse(url).query)
    if "indeed" in url and q.get("jk"):
        return f"https://www.indeed.com/viewjob?jk={q['jk'][0]}"
    if provider in ("jobs.ac.uk alert", "EURAXESS alert", "THE alert", "Nature Careers alert"):
        return url.split("?")[0]
    return url


def _parse_html(html, rx, provider):
    from bs4 import BeautifulSoup
    rows = []
    soup = BeautifulSoup(html, "html.parser")
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if not rx.search(href):
            continue
        title = a.get_text(" ", strip=True)
        card = a.find_parent(["td", "tr", "table", "div"])
        ctx = card.get_text(" ", strip=True) if card else title
        if len(title) < 6 or NOT_A_TITLE.search(title):
            # logo / "View job" links: borrow the card's first strong/heading text
            h = card.find(["strong", "b", "h2", "h3", "h4"]) if card else None
            title = h.get_text(" ", strip=True) if h else ""
        if len(title) < 6 or len(title) > 160 or NOT_A_TITLE.search(title):
            continue
        rows.append({"title": title, "url": canonical(href, provider),
                     "snippet": ctx[:400], "source": provider})
    return rows


def parse_email(html, text, provider):
    rx = JOB_LINK.get(provider)
    if html:
        rows = _parse_html(html, rx or GENERIC_JOB_LINK, provider)
        if not rows and rx is not None:
            rows = _parse_html(html, GENERIC_JOB_LINK, provider)
        return rows
    rows = []
    rx = rx or GENERIC_JOB_LINK
    if text:
        # plain-text alerts: "Job title\nhttps://...."
        lines = [l.strip() for l in text.splitlines()]
        for i, l in enumerate(lines):
            for u in re.findall(r"https?://\S+", l):
                if rx.search(u):
                    title = next((x for x in reversed(lines[max(0, i - 3):i]) if x and not x.startswith("http")), "")
                    if 6 <= len(title) <= 160 and not NOT_A_TITLE.search(title):
                        rows.append({"title": title, "url": canonical(u, provider),
                                     "snippet": " ".join(lines[i - 3:i + 3])[:400], "source": provider})
    return rows


def company_location(snippet, title):
    """Alert cards usually read 'Title Company · Location' - best effort."""
    rest = snippet.replace(title, " ", 1).strip()
    parts = [p.strip() for p in re.split(r"\s+[·•|]\s+|\s{2,}", rest) if p.strip()]
    company = parts[0][:80] if parts else ""
    location = parts[1][:80] if len(parts) > 1 else ""
    return company, location


def main():
    user = re.sub(r"^.*?:\s*", "", (os.getenv("GMAIL_ADDRESS") or "").strip()).strip("`'\" ")
    pw = re.sub(r"^GMAIL_APP_PASSWORD\s*:\s*", "", (os.getenv("GMAIL_APP_PASSWORD") or "").strip()).strip("`'\"")
    if not user or not pw:
        print("Email alerts: skipped (GMAIL_ADDRESS / GMAIL_APP_PASSWORD not set)")
        return
    os.makedirs(SCRIPT_DIR, exist_ok=True)
    since = (dt.date.today() - dt.timedelta(days=LOOKBACK_DAYS)).strftime("%d-%b-%Y")
    imap = imaplib.IMAP4_SSL("imap.gmail.com")
    imap.login(user, pw.replace(" ", ""))
    typ, _ = imap.select(MAILBOX, readonly=True)
    if typ != "OK":
        imap.select("INBOX", readonly=True)

    rows, counts = [], {}
    for sender, provider in PROVIDERS.items():
        typ, data = imap.search(None, f'(SINCE {since} FROM "{sender}")')
        ids = data[0].split() if typ == "OK" and data and data[0] else []
        got = 0
        for mid in ids[-60:]:                       # newest 60 per provider is plenty
            typ, msg_data = imap.fetch(mid, "(RFC822)")
            if typ != "OK" or not msg_data or not msg_data[0]:
                continue
            msg = email.message_from_bytes(msg_data[0][1])
            subj = _dec(msg.get("Subject"))
            html, text = _html_of(msg)
            found = parse_email(html, text, provider)
            for r in found:
                r["email_subject"] = subj[:120]
            rows += found
            got += len(found)
        counts[provider] = (len(ids), got)
        if ids:
            print(f"  {provider:22s} {len(ids):3d} emails -> {got} job links")
    imap.logout()

    df = pd.DataFrame(rows, columns=["title", "url", "snippet", "source", "email_subject"])
    if df.empty:
        print("Email alerts: no job links found in the last "
              f"{LOOKBACK_DAYS} days (have you created the alerts yet?)")
    df = df.drop_duplicates("url")
    cl = df.apply(lambda r: company_location(r["snippet"], r["title"]), axis=1)
    df["company"] = [c for c, _ in cl] if len(df) else []
    df["location"] = [l for _, l in cl] if len(df) else []
    df = df.drop_duplicates(subset=["title", "company"])

    try:
        seen = set(pd.read_csv(SEEN_PATH)["url"].dropna())
    except Exception:
        seen = set()
    df["is_new"] = ~df["url"].isin(seen)
    df = df[["title", "company", "location", "is_new", "url", "source", "email_subject", "snippet"]]
    df.sort_values(["is_new", "source"], ascending=[False, True]).to_excel(
        OUTPUT_XLSX, sheet_name="Alert jobs", index=False)
    tmp = SEEN_PATH + ".tmp"
    pd.DataFrame({"url": sorted(seen | set(df["url"]))}).to_csv(tmp, index=False)
    os.replace(tmp, SEEN_PATH)
    print(f"Email alerts: {len(df)} jobs ({int(df['is_new'].sum())} new) -> {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()
