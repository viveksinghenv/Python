# Daily job search in the cloud → Telegram

Every morning at about **05:00 IST**, GitHub runs all seven crawlers, plus a reader for your job-alert emails. It then scores every **new** job on the career-ops rubric and sends you a Telegram message:

- the top matches, each with its score and an **Open** button
- an Excel file with every new job, scored
- a warning line if a crawler broke

You need about 15 minutes, once, to set it up. Your PC does not need to be on after that.

---

## 1. Create your Telegram bot (3 min)

1. In Telegram, open **@BotFather** and send `/newbot`.
2. Give it a name (e.g. *Vivek Job Digest*) and a username ending in `bot`.
3. BotFather replies with a **token** like `123456789:AA...`. Copy it.
4. Open your new bot and send it any message (e.g. `hi`). This lets it message you back.

## 2. Add the secrets to GitHub (5 min)

Secrets are encrypted. Nobody, including visitors to this public repo, can read them.

On the repo page, go to **Settings → Secrets and variables → Actions → New repository secret** and add:

| Name | Value | Needed? |
|---|---|---|
| `TELEGRAM_BOT_TOKEN` | the token from BotFather | **yes** |
| `GMAIL_ADDRESS` | the Gmail address your job alerts go to | for LinkedIn/Naukri/Indeed |
| `GMAIL_APP_PASSWORD` | a Gmail **app password** (see 3) | for LinkedIn/Naukri/Indeed |
| `MY_AGE` | your age in years, e.g. `35` | for the CSIR/PSU age check |
| `TELEGRAM_CHAT_ID` | optional; it's found automatically and printed in the run log | no |
| `RELIEFWEB_APPNAME` | optional; your approved ReliefWeb app name | no |

## 3. Gmail app password (3 min)

1. Turn on 2-Step Verification for your Google account if it's off.
2. Open <https://myaccount.google.com/apppasswords> and create one called "job digest".
3. Paste the 16 characters into the `GMAIL_APP_PASSWORD` secret.

The script opens your mailbox **read-only** and only looks at emails from job sites. To stop it, delete the app password.

## 4. Turn on job alerts (5 min, once)

LinkedIn, Naukri and most of Indeed block cloud servers. Their own email alerts bring those jobs in instead. Set the alerts to **daily** and send them to the Gmail above:

- **LinkedIn**: search, set the location, then turn on *Set alert*. Suggested searches:
  - `hydrologist OR hydrogeologist OR groundwater` (India; Ireland; European Union)
  - `GIS OR "remote sensing" OR geospatial` (India; European Union)
  - `postdoc hydrology OR "remote sensing"` (Worldwide)
- **Naukri**: *Create job alert* with keywords such as GIS, remote sensing, hydrologist, environmental consultant.
- **Indeed** (ie / in / uk): search, then *Get new jobs for this search by email*.
- Optional: **jobs.ac.uk**, **Nature Careers**, **EURAXESS** and **THE Unijobs** alerts work too.

## 5. Test it now

On GitHub, go to **Actions → Daily job search → Run workflow**. This also works from the GitHub mobile app. The first run takes 1–2 hours. On the first run every job counts as "new"; from the second run on, you only get new ones.

---

### Run it from your phone

- **GitHub app**: repo → Actions → *Daily job search* → **Run workflow**. To run only some crawlers, type their names, e.g. `remote,email`.
- Results also stay downloadable for 14 days under each run's **Artifacts** (all the Excel files).

### Where things live

- `jobsearch/crawlers/`: your seven scripts. They still run on your PC exactly as before.
- `data` branch: history files, so "new since last run" works, plus `latest/digest.json`, which the daily Claude career-ops review reads. It also has `latest/careerops_pipeline.md`, with lines to paste into career-ops `data/pipeline.md`.
- To change the schedule, edit the `cron` line in `.github/workflows/daily-job-search.yml`. Times are UTC: `30 23` = 05:00 IST.
- To run some crawlers only on certain days, edit `CRAWLERS` in `jobsearch/run_all.py`.

### Known limits

- LinkedIn and Naukri are not scraped in the cloud; they come in through alert emails. Indeed is tried directly and may be blocked on some days.
- ResearchGate blocks scripts, so expect 0 rows there.
- Some Indian government and institute sites refuse servers outside India. Their status shows in the *Run status* tab of the Excel.
- GitHub pauses scheduled runs in a repo with no activity for 60 days. The daily history commit normally counts as activity. If runs stop, press *Enable workflow* in Actions.
