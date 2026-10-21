# Job Scraping Agent

Scrapes IT job postings across **8 sources** (LinkedIn, Indeed, ma.indeed, Glassdoor, Rekrute, Emploi.ma, Anapec, Maroc Annonces), extracts contact emails from job detail pages, and saves results to both CSV and Excel.

## Requirements

- Python 3.10+
- Internet connection

## Setup

```bash
pip install -r requirements.txt

# Install Playwright's Chromium browser (needed for Indeed + Glassdoor)
playwright install chromium
```

## Usage

```bash
# Morocco cities (recommended)
python job_agent.py --cities Casablanca Rabat --country Morocco

# Add more cities
python job_agent.py --cities Casablanca Rabat Marrakech --country Morocco

# Specific titles only
python job_agent.py --cities Casablanca --country Morocco --titles "Full Stack Developer" "Frontend Developer"

# Remote jobs, all 62 titles
python job_agent.py --location Remote
```

### CLI Arguments

| Argument      | Default              | Description                                         |
|---------------|----------------------|-----------------------------------------------------|
| `--titles`    | 62 IT titles         | One or more job titles (quote multi-word titles)    |
| `--cities`    | *(none)*             | One or more cities (e.g. `--cities Casablanca Rabat`) |
| `--country`   | *(none)*             | Country appended to every city (e.g. `Morocco`)     |
| `--city`      | *(none)*             | Single city shorthand                               |
| `--location`  | `Remote`             | Fallback when no `--city`/`--cities` given          |
| `--days`      | `14`                 | Max age of postings in days                         |
| `--pages`     | `2`                  | Max pages per source per city/title                 |

## Sources

| Source          | Method    | Notes                                              |
|-----------------|-----------|----------------------------------------------------|
| LinkedIn        | requests  | Public search, no login                            |
| Indeed          | Playwright| Chromium browser bypasses Cloudflare               |
| ma.indeed.com   | Playwright| Morocco domain, same browser session as Indeed     |
| Glassdoor       | Playwright| Chromium browser bypasses Cloudflare               |
| Rekrute.com     | requests  | Morocco's largest job board                        |
| Emploi.ma       | requests  | Moroccan job board (may return 0 if JS-rendered)   |
| Anapec.org      | requests  | Moroccan government employment agency              |
| Maroc Annonces  | requests  | Moroccan classifieds — offres emploi section       |

## Output Files

| File               | Description                                      |
|--------------------|--------------------------------------------------|
| `job_results.csv`  | Plain CSV with all scraped jobs                  |
| `job_results.xlsx` | Formatted Excel with Jobs sheet + Summary sheet  |

### Excel features
- Bold dark-blue header row with white text
- Alternating white / light-blue row colors
- Clickable hyperlinks in the URL column
- Frozen top row
- Auto-sized columns
- Sheet 2 "Summary" with counts by source, city, and job title

## Notes

- **Indeed / ma.indeed / Glassdoor** are scraped via a real Chromium browser (Playwright) to bypass Cloudflare 403 blocks. If Playwright is not installed the script falls back to plain-requests scrapers with a warning.
- Indeed limits date filtering to the last 14 days (`fromage` parameter).
- LinkedIn public job search pages may rate-limit after several pages. When blocked, a fallback row is written with the search URL.
- Emails are extracted with a regex from each job's detail page. Many postings do not include public contact emails; "Not found" is written in those cases.
- Random delays (1.5–4 s between pages, 0.5–1.5 s between email fetches) are used to be polite to servers.
- If the Excel file is open when the script finishes, it auto-saves as `job_results_YYYYMMDD_HHMMSS.xlsx`.
