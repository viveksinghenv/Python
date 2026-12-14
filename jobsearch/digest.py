"""
digest.py - merges the NEW jobs from every crawler (+ email alerts), scores
them all on the career-ops rubric (rule-based, no AI, same scoring as
consultancy_search_global.py), and sends the morning digest to Telegram:

  message 1  top matches with score, band, employer, country + "Open" buttons
  message 2  daily_digest_<date>.xlsx  (every new job, scored, with links)
  message 3  only if something broke: which crawler and why

It also writes, in <STATE_DIR>/latest/:
  digest.json            read by the daily Claude career-ops review task
  careerops_pipeline.md  lines to paste under "## Pending" in career-ops/data/pipeline.md
  daily_digest.xlsx

Environment / GitHub secrets
  TELEGRAM_BOT_TOKEN   from @BotFather
  TELEGRAM_CHAT_ID     optional - if missing, the chat you last messaged the
                       bot from is used (and printed in the log)
  DIGEST_TOP_N         how many jobs in the Telegram message (default 15)
"""

import datetime as dt
import html
import json
import os
import re
import sys
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE / "crawlers"))
import consultancy_search_global as co  # noqa: E402  (career-ops scoring rules)

STATE = Path(os.getenv("STATE_DIR") or HERE / "state").resolve()
LATEST = STATE / "latest"
TOP_N = int(os.getenv("DIGEST_TOP_N", "15"))
IST = dt.timezone(dt.timedelta(hours=5, minutes=30))
TODAY = dt.datetime.now(IST).date()

# Faculty archetype from config/profile.yml (not in the consultancy list)
co.ARCHETYPES.append(("Assistant Professor (environmental / civil engineering, climate)", "secondary",
                      r"assistant\s+professor|associate\s+professor|lecturer|faculty|tenure"))

# crawler -> (folder, file, sheet, column mapping)
SOURCES = [
    ("consultancy", "results_consultancies_global.xlsx", "All scored",
     dict(company="company", location="location", country="country", url="url", source="source")),
    ("eu", "results_cleaned.xlsx", "Relevant",
     dict(company="company", location="location", url="url", source="source")),
    ("india", "results_india.xlsx", "Relevant",
     dict(company="company", location="location", url="url", source="source", extra="experience")),
    ("remote", "results_remote_jobs.xlsx", "All matches",
     dict(company="company", location="open_to", url="listing", url2="apply_link", source="source",
          extra="role_type")),
    ("academic", "results_academic_global.xlsx", "All",
     dict(company="employer", location="location", country="country", url="url", source="source",
          text="snippet", extra="deadline")),
    ("faculty", "results_faculty_india.xlsx", "Relevant",
     dict(company="institute", location="found_on", url="url", source="source", text="disciplines",
          extra="date_basis")),
    ("csir_psu", "results_csir_psu_india.xlsx", "Relevant",
     dict(company="organisation", location="found_on", url="url", source="source", text="disciplines",
          extra="eligible_age")),
    ("email", "results_email_alerts.xlsx", "Alert jobs",
     dict(company="company", location="location", url="url", source="source", text="snippet")),
]
LABEL = {"consultancy": "Consultancy", "eu": "Ireland/EU", "india": "India", "remote": "Remote",
         "academic": "Academic", "faculty": "Faculty (India)", "csir_psu": "CSIR/ISRO/PSU",
         "email": "Email alert"}


def _s(v):
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip()


def load_new():
    rows = []
    for name, fname, sheet, m in SOURCES:
        path = STATE / name / fname
        if not path.exists():
            continue
        try:
            df = pd.read_excel(path, sheet_name=sheet)
        except Exception as e:
            print(f"  {name}: could not read {fname} ({e})")
            continue
        if "is_new" in df.columns:
            df = df[df["is_new"].astype(str).str.lower().isin(["true", "1"])]
        for _, r in df.iterrows():
            url = _s(r.get(m["url"])) or _s(r.get(m.get("url2", "")))
            title = _s(r.get("title"))
            if not url.startswith("http") or not title:
                continue
            category = LABEL[name]
            if name == "email":                       # show which site the alert came from
                category = _s(r.get("source")) or category   # e.g. "LinkedIn alert"
            rec = {"crawler": name, "category": category, "title": title,
                   "company": _s(r.get(m.get("company", ""))),
                   "location": _s(r.get(m.get("location", ""))),
                   "country": _s(r.get(m.get("country", ""))),
                   "url": url, "source": _s(r.get(m.get("source", ""))),
                   "text": _s(r.get(m.get("text", ""))),
                   "detail": _s(r.get(m.get("extra", ""))) if m.get("extra") else ""}
            if name == "consultancy":
                for k in ("career_ops_score", "band", "decision", "red_flags", "why", "archetype"):
                    rec[k] = r.get(k)
            rows.append(rec)
        print(f"  {name:12s} {len(df):4d} new rows")
    return pd.DataFrame(rows)


def score(df):
    out = []
    for _, r in df.iterrows():
        if r["crawler"] == "consultancy" and pd.notna(r.get("career_ops_score")):
            s = {k: r[k] for k in ("career_ops_score", "band", "decision", "red_flags", "why", "archetype")}
        else:
            title = r["title"]
            if r["crawler"] in ("faculty", "csir_psu") and r["text"]:
                title = f"{title} ({r['text']})"          # disciplines help the title-only match
            country = r["country"] or co.find_country(f"{r['location']} {r['text'][:300]}")
            if r["crawler"] in ("faculty", "csir_psu", "india") and not country:
                country = "India"
            sj = co.score_job({"title": title, "text": r["text"], "country": country})
            s = {k: sj[k] for k in ("career_ops_score", "band", "decision", "red_flags", "why", "archetype")}
            if r["crawler"] == "csir_psu" and r["detail"].startswith("No"):
                s["career_ops_score"] = round(max(0.0, s["career_ops_score"] - 1.0), 1)
                s["band"], s["decision"] = co.band_for(s["career_ops_score"])
                s["red_flags"] = "; ".join(x for x in [s["red_flags"], f"age limit: {r['detail']}"] if x)
            r = r.copy()
            r["country"] = country
        out.append({**r.to_dict(), **s})
    d = pd.DataFrame(out)
    if d.empty:
        return d
    d["career_ops_score"] = pd.to_numeric(d["career_ops_score"], errors="coerce").fillna(0)
    # same job found twice (e.g. crawler + LinkedIn alert) -> keep the best copy
    d["_k"] = (d["title"].str.lower().str.replace(r"\W+", " ", regex=True).str.strip() + "|"
               + d["company"].str.lower().str.replace(r"\W+", " ", regex=True).str.split().str[:2].str.join(" "))
    seen_in = d.groupby("_k")["category"].agg(lambda s: ", ".join(dict.fromkeys(s)))
    d = d.sort_values("career_ops_score", ascending=False).drop_duplicates("_k")
    d["found_by"] = d["_k"].map(seen_in)
    return d.drop(columns=["_k"]).reset_index(drop=True)


# ---------------------------------------------------------------------------
def write_outputs(d, status):
    LATEST.mkdir(parents=True, exist_ok=True)
    cols = ["career_ops_score", "band", "title", "company", "country", "location", "category",
            "found_by", "archetype", "red_flags", "detail", "why", "url"]
    d = d.reindex(columns=cols + [c for c in d.columns if c not in cols])
    xlsx = LATEST / "daily_digest.xlsx"
    with pd.ExcelWriter(xlsx, engine="openpyxl") as w:
        d[d["career_ops_score"] >= 4.0][cols].to_excel(w, sheet_name="Apply (4.0+)", index=False)
        d[(d["career_ops_score"] >= 3.0) & (d["career_ops_score"] < 4.0)][cols].to_excel(
            w, sheet_name="Maybe (3.0-3.9)", index=False)
        d[cols].to_excel(w, sheet_name="All new today", index=False)
        pd.DataFrame(status).to_excel(w, sheet_name="Run status", index=False)
    _format(xlsx)

    top = d[d["career_ops_score"] >= 3.0].head(60)
    payload = {"date": TODAY.isoformat(), "generated_ist": dt.datetime.now(IST).strftime("%Y-%m-%d %H:%M"),
               "counts": {"new_total": int(len(d)),
                          "apply_4plus": int((d["career_ops_score"] >= 4.0).sum()),
                          "maybe_3to4": int(((d["career_ops_score"] >= 3.0) & (d["career_ops_score"] < 4.0)).sum()),
                          "by_category": d["category"].value_counts().to_dict() if len(d) else {}},
               "run_status": status,
               "jobs": [{k: (None if pd.isna(v) else v) if not isinstance(v, (list, dict)) else v
                         for k, v in rec.items()}
                        for rec in top[["career_ops_score", "band", "title", "company", "country",
                                        "location", "category", "archetype", "red_flags", "detail",
                                        "url"]].to_dict("records")]}
    (LATEST / "digest.json").write_text(json.dumps(payload, indent=1, default=str), encoding="utf-8")
    arch = STATE / "archive"
    arch.mkdir(exist_ok=True)
    (arch / f"digest-{TODAY.isoformat()}.json").write_text(json.dumps(payload, indent=1, default=str),
                                                           encoding="utf-8")
    lines = [f"- [ ] {r.url} | {r.company or 'n/a'} | {r.title} | {r.location or r.country or 'n/a'} | "
             f"note: cloud digest {TODAY} score {r.career_ops_score} ({r.band})"
             for r in d[d["career_ops_score"] >= 3.5].itertuples()]
    (LATEST / "careerops_pipeline.md").write_text(
        "# Paste these under '## Pending' in career-ops/data/pipeline.md\n\n" + "\n".join(lines) + "\n",
        encoding="utf-8")
    return xlsx


def _format(path):
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = load_workbook(path)
    widths = {"title": 55, "company": 28, "why": 70, "url": 40, "red_flags": 34, "archetype": 28,
              "location": 22, "found_by": 18, "detail": 18, "note": 60}
    bandf = {"Strong apply": "63BE7B", "Apply": "A9D08E", "Maybe": "FFEB84", "Skip": "F8CBAD"}
    for ws in wb.worksheets:
        idx = {}
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="305496")
            ws.column_dimensions[get_column_letter(c.column)].width = widths.get(c.value, 14)
            idx[c.value] = c.column - 1
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = ws.dimensions
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(vertical="top")
            if "band" in idx and row[idx["band"]].value in bandf:
                row[idx["band"]].fill = PatternFill("solid", fgColor=bandf[row[idx["band"]].value])
            if "url" in idx and str(row[idx["url"]].value or "").startswith("http"):
                row[idx["url"]].hyperlink = row[idx["url"]].value
                row[idx["url"]].font = Font(color="0563C1", underline="single")
    wb.save(path)


# ---------------------------------------------------------------------------
# Telegram
# ---------------------------------------------------------------------------
def tg(method, token, **kw):
    import requests
    r = requests.post(f"https://api.telegram.org/bot{token}/{method}", timeout=60, **kw)
    if not r.ok:
        print(f"  Telegram {method} failed: HTTP {r.status_code} {r.text[:200]}")
    return r.json() if r.headers.get("content-type", "").startswith("application/json") else {}


def chat_id(token):
    cid = os.getenv("TELEGRAM_CHAT_ID")
    if cid:
        return cid
    res = tg("getUpdates", token).get("result") or []
    for u in reversed(res):
        msg = u.get("message") or u.get("channel_post") or {}
        if msg.get("chat", {}).get("id"):
            cid = str(msg["chat"]["id"])
            print(f"  TELEGRAM_CHAT_ID not set - using chat {cid} (add it as a secret to make it permanent)")
            return cid
    print("  No Telegram chat found: open your bot in Telegram and send it any message, then re-run.")
    return None


def _e(s):
    return html.escape(str(s or ""), quote=False)


def build_messages(d, status):
    n4 = int((d["career_ops_score"] >= 4.0).sum()) if len(d) else 0
    n3 = int(((d["career_ops_score"] >= 3.0) & (d["career_ops_score"] < 4.0)).sum()) if len(d) else 0
    head = (f"<b>☀️ Job digest · {TODAY:%a %d %b}</b>\n"
            f"{len(d)} new jobs · <b>{n4} Apply (4.0+)</b> · {n3} Maybe\n")
    if len(d):
        head += "<i>" + _e(" · ".join(f"{k} {v}" for k, v in d["category"].value_counts().items())) + "</i>\n"
    body, buttons = [], []
    top = d[d["career_ops_score"] >= 3.0].head(TOP_N) if len(d) else d
    for i, r in enumerate(top.itertuples(), 1):
        star = "🟢" if r.career_ops_score >= 4.0 else "🟡"
        where = ", ".join(x for x in [r.country or "", r.category] if x)
        line = (f"\n{star} <b>{i}. {r.career_ops_score}</b> <a href=\"{_e(r.url)}\">{_e(r.title[:110])}</a>\n"
                f"    {_e((r.company or '—')[:50])} · {_e(where)}")
        if isinstance(r.red_flags, str) and r.red_flags:
            line += f"\n    ⚠️ {_e(r.red_flags[:90])}"
        body.append(line)
        if i <= 10:
            buttons.append({"text": f"Open {i} · {(r.company or r.title)[:18]}", "url": r.url})
    if not len(top):
        body.append("\nNo new matches scoring 3.0+ today.")
    bad = [s for s in status if not s.get("ok")]
    foot = ""
    if bad:
        foot = "\n\n⚠️ Problems: " + _e("; ".join(f"{s['crawler']} ({s.get('note') or s.get('exit_code')})"[:80]
                                                 for s in bad))
    # split to Telegram's 4096-char limit
    msgs, cur = [], head
    for b in body:
        if len(cur) + len(b) > 3800:
            msgs.append(cur)
            cur = ""
        cur += b
    msgs.append(cur + foot)
    kb = [buttons[i:i + 2] for i in range(0, len(buttons), 2)]
    return msgs, kb


def clean_token(raw):
    """Accept the token even if the secret was pasted with a label, quotes,
    backticks or spaces around it (e.g. 'TELEGRAM_BOT_TOKEN: `123:ABC`')."""
    m = re.search(r"(\d{6,}:[A-Za-z0-9_-]{30,})", raw or "")
    return m.group(1) if m else (raw or "").strip()


def summary(line):
    """Also show key results on the run's Summary page in GitHub."""
    print(line)
    path = os.getenv("GITHUB_STEP_SUMMARY")
    if path:
        with open(path, "a", encoding="utf-8") as f:
            f.write(line + "\n\n")


def send_telegram(d, status, xlsx):
    token = clean_token(os.getenv("TELEGRAM_BOT_TOKEN"))
    msgs, kb = build_messages(d, status)
    if not token:
        print("TELEGRAM_BOT_TOKEN not set - message preview:\n")
        print("\n".join(msgs))
        return
    me = tg("getMe", token)
    if not me.get("ok"):
        summary("❌ Telegram: the TELEGRAM_BOT_TOKEN secret is not a valid bot token. "
                "Edit the secret so it contains only the token from BotFather (digits, a colon, then letters), "
                "with no label, quotes or spaces.")
        return
    cid = chat_id(token)
    if not cid:
        summary(f"❌ Telegram: bot @{me['result'].get('username')} is fine, but no chat found. "
                "Open the bot in Telegram, press Start, send it a message, then run the workflow again.")
        return
    for i, m in enumerate(msgs):
        extra = {"reply_markup": json.dumps({"inline_keyboard": kb})} if i == len(msgs) - 1 and kb else {}
        tg("sendMessage", token, data={"chat_id": cid, "text": m, "parse_mode": "HTML",
                                       "disable_web_page_preview": "true", **extra})
    with open(xlsx, "rb") as f:
        tg("sendDocument", token, data={"chat_id": cid, "caption": "All new jobs, scored (career-ops rubric)"},
           files={"document": (f"daily_digest_{TODAY}.xlsx", f)})
    summary(f"✅ Telegram: digest sent to chat {cid} ({len(d)} new jobs).")


def main():
    print(f"Digest for {TODAY} from {STATE}")
    try:
        status = json.loads((STATE / "run_status.json").read_text(encoding="utf-8"))
    except Exception:
        status = []
    d = load_new()
    d = score(d) if len(d) else pd.DataFrame(columns=["career_ops_score", "band", "title", "company",
                                                       "country", "location", "category", "found_by",
                                                       "archetype", "red_flags", "detail", "why", "url"])
    xlsx = write_outputs(d, status)
    print(f"  {len(d)} new jobs, {int((d['career_ops_score'] >= 4.0).sum()) if len(d) else 0} scoring 4.0+")
    send_telegram(d, status, xlsx)


if __name__ == "__main__":
    main()
