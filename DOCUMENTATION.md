# Job Scraping Agent — Full Documentation

A two-layer system: a Python scraper that collects IT job postings from 8 platforms, and an n8n automation layer that runs it on demand, dedupes results across runs, and delivers them straight to Telegram.

```
┌─────────────────┐      ┌──────────────────────┐      ┌──────────────┐
│   n8n (Form)     │ ──▶  │  job_agent.py         │ ──▶  │  Telegram     │
│  pick titles/    │      │  scrapes 8 sources,   │      │  text summary │
│  cities/days      │      │  extracts emails,     │      │  + Excel file │
│                  │      │  saves CSV + Excel    │      │               │
└─────────────────┘      └──────────────────────┘      └──────────────┘
```

---

## 1. Core scraper — `job_agent.py`

### What it does
Searches IT job titles across multiple cities on 8 job platforms, deduplicates by URL, visits each job page to extract a contact email, and saves everything to CSV + formatted Excel.

### Sources

| Source | Method | Notes |
|---|---|---|
| LinkedIn | `requests` | Public search pages, no login |
| Indeed | Playwright (real Chromium) | Bypasses Cloudflare 403 |
| ma.indeed.com | Playwright (same browser session as Indeed) | Morocco domain |
| Glassdoor | Playwright | Bypasses Cloudflare 403 |
| Rekrute.com | `requests` | Morocco's largest job board |
| Emploi.ma | `requests` | May return 0 if page is JS-rendered |
| Anapec.org | `requests` | Moroccan government employment agency |
| Maroc Annonces | `requests` | Classifieds — offres emploi section |

Playwright sources mask `navigator.webdriver` and use randomized delays to avoid bot detection. `requests`-based sources fall back gracefully (empty list + warning) if blocked.

### CLI usage

```bash
python job_agent.py --cities Casablanca Rabat --country Morocco --titles "Full Stack Developer" "Backend Developer" --days 14 --pages 2
```

| Argument | Default | Description |
|---|---|---|
| `--titles` | 62 built-in IT titles | One or more job titles (quote multi-word titles) |
| `--cities` | *(none)* | One or more cities, e.g. `--cities Casablanca Rabat` |
| `--country` | *(none)* | Appended to every city, e.g. `Morocco` |
| `--city` | *(none)* | Single-city shorthand |
| `--location` | `Remote` | Fallback if no `--city`/`--cities` given |
| `--days` | `14` | Max posting age in days |
| `--pages` | `2` | Max pages per source per city/title |

### Output files

| File | Description |
|---|---|
| `job_results.csv` | Raw data, all columns |
| `job_results.xlsx` | Formatted: dark-blue header, alternating row colors, clickable URLs, frozen header row, auto-sized columns, plus a **Summary** sheet (counts by source/city/title) |

If Excel is open when the script tries to save, it auto-retries as `job_results_<timestamp>.xlsx`.

### Deduplication (within one run)
Every job URL is tracked in a `seen_urls` set during the run — the same job appearing on 2 platforms is only saved once.

---

## 2. Automation layer — n8n

n8n runs natively on Windows (no Docker) at **http://localhost:5678**, so it can call the Python script directly.

### Workflow A — `n8n_dynamic_workflow.json` (primary, form-based)

```
Job Search Form → Build Command → Run Scraper
                                        ↓
                                 Exit Code OK?
                          ┌─────YES──────┴──────NO─────┐
              Read CSV → Extract CSV         Build Failure Message
                          ↓
                Build Summary & Dedup
                          ↓
                  Send Telegram Text  ←─────────────────┘
                          ↓
                 Should Send File? (status == ok)
                       ┌────YES────┐
              Read xlsx → Send Telegram Document
```

**You fill in a form before every run:**

| Field | Example |
|---|---|
| Job Titles | `Full Stack Developer, Backend Developer` |
| Cities | `Casablanca, Rabat` |
| Country | `Morocco` |
| Days | `14` |
| Pages | `2` |
| Include Internships | ☑ (adds "Internship", "Stage PFE", "Stagiaire", "Graduate Program" to the search) |

**What happens after submit:**
1. The form values are turned into a real `python job_agent.py ...` command
2. The command runs (can take 5–60 min depending on title/city count)
3. **If it fails** (non-zero exit code) → Telegram gets `❌ Scrape FAILED!` with the error
4. **If it returns 0 jobs** → Telegram gets `⚠️ 0 jobs found`
5. **If all results were already seen in a previous run** → Telegram gets `✅ no NEW jobs since last run`
6. **Otherwise** → Telegram gets a summary (new job count, by-source breakdown, top 10 new jobs with links) **followed by the full `job_results.xlsx` file as an attachment**

### Workflow B — `n8n_workflow.json` (scheduled, fixed parameters)

Same pipeline, but triggered by a **Schedule Trigger** (weekdays 8 AM) instead of a form, running `run_agent.bat` with fixed Casablanca + Rabat parameters. Useful for a no-touch daily run once you're happy with a fixed search profile.

### Dedup across runs — `seen_urls.json`

A persisted JSON array of every job URL ever notified about. Each run:
1. Reads the file
2. Filters out jobs already in it → only genuinely new postings get reported
3. Adds all of this run's URLs (new + old) back into the file

This means a daily scheduled run won't re-spam you with the same 100 postings — only fresh ones trigger a notification.

> Requires n8n to be started with `NODE_FUNCTION_ALLOW_BUILTIN=fs` (already set as a persistent user environment variable) so the Code node can read/write this file directly.

### Execution timeout

Both workflows set `"executionTimeout": 5400` (90 minutes) at the workflow-settings level, so a long scrape (many titles × many cities) won't get killed mid-run by n8n's default timeout.

---

## 3. Telegram integration

| Item | Value |
|---|---|
| Bot username | `@myjobagent2026_bot` |
| Bot token | stored in n8n credential **"Telegram Bot"** (Settings → Credentials) |
| Your Chat ID | `8661730837` |

Two message types are sent:
1. **Text** — summary + top 10 new jobs with clickable links
2. **Document** — the full `job_results.xlsx`, only sent when the run produced new results (`status == ok`)

To get your own Chat ID on a new account: message `@userinfobot` on Telegram, it replies instantly with your numeric ID.

---

## 4. Project files

| File | Purpose |
|---|---|
| `job_agent.py` | Core scraper — all 8 sources, email extraction, CSV/Excel export |
| `requirements.txt` | Python dependencies (`requests`, `beautifulsoup4`, `openpyxl`, `lxml`, `playwright`) |
| `run_agent.bat` | Windows batch wrapper used by the scheduled workflow; writes `run_status.json` after each run |
| `n8n_dynamic_workflow.json` | Primary n8n workflow — form-driven, dedup, failure/empty alerts, Excel delivery |
| `n8n_workflow.json` | Secondary n8n workflow — fixed schedule, same delivery pipeline |
| `seen_urls.json` | Persisted state — every job URL ever notified about (grows over time, don't delete unless you want a "reset" and to be re-notified about everything) |
| `job_results.csv` / `job_results.xlsx` | Latest scrape output (overwritten every run) |
| `README.md` | Quick-start: install + run the Python script standalone |
| `DOCUMENTATION.md` | This file — full feature reference |

---

## 5. Setup on a fresh machine

```bash
# Python side
pip install -r requirements.txt
playwright install chromium

# n8n side
npm install -g n8n
setx NODE_FUNCTION_ALLOW_BUILTIN fs      # enables fs access in Code nodes for dedup
n8n start                                 # http://localhost:5678
```

Then in the n8n UI:
1. Settings → Credentials → add a **Telegram API** credential with your bot token
2. Import `n8n_dynamic_workflow.json`
3. Open the **Telegram** nodes (both: text + document) and select your credential
4. Click **Execute workflow** → fill the form → submit

---

## 6. Running n8n locally (day-to-day)

n8n is **not** a background service that auto-starts with Windows — you start it manually each time you want to use it, and it stops when the terminal/process running it is closed or the PC restarts.

### Start it

```powershell
n8n start
```

Or, to run it detached (so it keeps running even if you close that terminal window):

```powershell
Start-Process -FilePath "C:\Program Files\nodejs\n8n.cmd" -ArgumentList "start" -NoNewWindow -PassThru
```

Wait ~15–20 seconds on first start (it initializes its local database) before it's reachable.

### Check if it's already running

```powershell
Invoke-WebRequest -Uri "http://localhost:5678/healthz" -UseBasicParsing
```
A `{"status":"ok"}` response means it's up. If you get a connection error, it's not running — start it again.

### Access it

Open **http://localhost:5678** in your browser. Your account, credentials, and imported workflows all persist between restarts (stored in `C:\Users\pc\.n8n\`), so you never need to re-import workflows or re-enter the Telegram bot token after a restart — only re-link credentials if you re-import a workflow JSON file from scratch.

### Stop it

Close the terminal window it's running in, or:
```powershell
Get-Process | Where-Object { $_.ProcessName -eq "node" } | Stop-Process -Force
```

### Important: the `fs` environment variable

The dedup feature (`seen_urls.json`) requires Code nodes to have filesystem access. This is enabled via:
```powershell
setx NODE_FUNCTION_ALLOW_BUILTIN fs
```
This was already set as a **persistent user environment variable**, so it applies automatically every time you start n8n from a new terminal — no need to set it again. It only needs to be re-applied if you reinstall n8n on a different machine/account.

---

## 7. Known limitations

- **Emploi.ma** often returns 0 results — its listings appear to be JS-rendered; would need a Playwright-based rewrite to fix.
- **indeed.com** (the global domain) sometimes returns 0 for Morocco-specific city searches even though `ma.indeed.com` succeeds — Indeed may be redirecting/filtering at the domain level.
- **Anapec.org** has previously failed with an SSL certificate verification error from `requests` — may need `verify=False` or a certificate bundle update if this persists.
- A long run (60+ titles × multiple cities) can take **30–90 minutes**; the form-based workflow blocks on the `Execute Command` node for that whole duration before you get any Telegram message.
