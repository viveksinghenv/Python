"""
run_all.py - runs every crawler one after another (cloud or PC), then the
email-alert reader, then builds the daily digest and sends it to Telegram.

Each crawler runs as its own process with a time limit, so one crawler
crashing or hanging never stops the others. Results and history for each
crawler live in  <STATE_DIR>/<crawler name>/ .

    python jobsearch/run_all.py                    # everything due today
    python jobsearch/run_all.py --only remote,eu   # just these
    python jobsearch/run_all.py --skip-digest      # crawl only

Environment (set by the GitHub workflow; all optional on a PC):
    STATE_DIR        folder for results + history   (default: jobsearch/state)
    CRAWLERS         comma list, same as --only
"""

import argparse
import datetime as dt
import json
import os
import subprocess
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent

# name -> (script, time limit in minutes, days it runs: 0=Mon ... 6=Sun)
EVERY_DAY = range(7)
CRAWLERS = {
    "consultancy": ("consultancy_search_global.py", 70, EVERY_DAY),
    "eu":          ("job_search_eu.py",             40, EVERY_DAY),
    "india":       ("job_search_india.py",          40, EVERY_DAY),
    "remote":      ("remote_search.py",             40, EVERY_DAY),
    "academic":    ("academic_search_global.py",    60, EVERY_DAY),
    "faculty":     ("faculty_search_india.py",      45, EVERY_DAY),
    "csir_psu":    ("csir_psu_search_india.py",     45, EVERY_DAY),
}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--only", default=os.getenv("CRAWLERS", ""))
    ap.add_argument("--skip-digest", action="store_true")
    args = ap.parse_args()

    state = Path(os.getenv("STATE_DIR") or HERE / "state").resolve()
    state.mkdir(parents=True, exist_ok=True)
    only = [x.strip() for x in args.only.split(",") if x.strip()]
    today = dt.datetime.now(dt.timezone(dt.timedelta(hours=5, minutes=30))).weekday()

    status = []
    for name, (script, limit, days) in CRAWLERS.items():
        if only and name not in only:
            continue
        if not only and today not in days:
            continue
        out = state / name
        out.mkdir(exist_ok=True)
        env = {**os.environ, "JOBSEARCH_OUT_DIR": str(out), "PYTHONUNBUFFERED": "1",
               "PYTHONIOENCODING": "utf-8"}
        log_path = state / "logs" / f"{name}.log"
        log_path.parent.mkdir(exist_ok=True)
        print(f"\n######## {name} ({script}, limit {limit} min) ########", flush=True)
        t0 = time.time()
        rc, note = None, ""
        with open(log_path, "w", encoding="utf-8") as log:
            try:
                p = subprocess.run([sys.executable, str(HERE / "crawlers" / script)], env=env,
                                   stdout=log, stderr=subprocess.STDOUT, timeout=limit * 60)
                rc = p.returncode
            except subprocess.TimeoutExpired:
                rc, note = -1, f"stopped after {limit} min time limit"
        mins = round((time.time() - t0) / 60, 1)
        tail = log_path.read_text(encoding="utf-8", errors="replace").strip().splitlines()[-25:]
        print("\n".join(tail), flush=True)
        status.append({"crawler": name, "ok": rc == 0, "exit_code": rc, "minutes": mins,
                       "note": note or ("" if rc == 0 else (tail[-1][:200] if tail else "no output"))})
        print(f"-> {name}: {'OK' if rc == 0 else 'PROBLEM'} in {mins} min {note}", flush=True)

    # email alerts (LinkedIn / Naukri / Indeed / jobs.ac.uk ... alert emails)
    if not only or "email" in only:
        print("\n######## email alerts ########", flush=True)
        t0 = time.time()
        p = subprocess.run([sys.executable, str(HERE / "email_alerts.py")],
                           env={**os.environ, "JOBSEARCH_OUT_DIR": str(state / "email")})
        status.append({"crawler": "email", "ok": p.returncode == 0, "exit_code": p.returncode,
                       "minutes": round((time.time() - t0) / 60, 1),
                       "note": "" if p.returncode == 0 else "see log"})

    (state / "run_status.json").write_text(json.dumps(status, indent=1), encoding="utf-8")

    if not args.skip_digest:
        print("\n######## digest + Telegram ########", flush=True)
        subprocess.run([sys.executable, str(HERE / "digest.py")], env=os.environ, check=False)


if __name__ == "__main__":
    main()
