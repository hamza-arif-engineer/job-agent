#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Job Scraping Agent - scrapes Full Stack Developer jobs from Indeed and LinkedIn,
extracts contact emails, and saves results to CSV and Excel.
"""

import argparse
import csv
import random
import re
import sys
import time
from datetime import datetime
from urllib.parse import quote_plus

# Force UTF-8 output on Windows consoles so non-ASCII job titles don't crash
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

try:
    from playwright.sync_api import sync_playwright, TimeoutError as _PWTimeout
    _PLAYWRIGHT_OK = True
except ImportError:
    _PLAYWRIGHT_OK = False

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

USER_AGENTS = [
    (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/123.0.0.0 Safari/537.36"
    ),
    (
        "Mozilla/5.0 (X11; Linux x86_64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:124.0) "
        "Gecko/20100101 Firefox/124.0"
    ),
]

EMAIL_RE = re.compile(
    r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}"
)
FAKE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".css", ".js", ".svg",
             ".ico", ".woff", ".woff2", ".ttf", ".eot", ".webp"}

CSV_COLUMNS = [
    "source", "search_city", "query", "title", "company", "location",
    "salary", "posted", "url", "emails", "scraped_at",
]

DARK_BLUE = "1F3864"
LIGHT_BLUE = "DCE6F1"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def make_headers() -> dict:
    return {
        "User-Agent": random.choice(USER_AGENTS),
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.5",
        "Accept-Encoding": "gzip, deflate, br",
        "Connection": "keep-alive",
        "Upgrade-Insecure-Requests": "1",
        "DNT": "1",
    }


def random_delay(lo: float = 1.5, hi: float = 4.0) -> None:
    time.sleep(random.uniform(lo, hi))


def fetch(url: str, session: requests.Session) -> requests.Response | None:
    try:
        resp = session.get(url, headers=make_headers(), timeout=20)
        resp.raise_for_status()
        return resp
    except Exception as exc:
        print(f"    [WARN] Could not fetch {url[:80]}... -> {exc}")
        return None


def clean(text: str | None) -> str:
    if not text:
        return "N/A"
    return " ".join(text.split())


# ---------------------------------------------------------------------------
# Email extraction
# ---------------------------------------------------------------------------

def extract_emails_from_html(html: str) -> list[str]:
    raw = EMAIL_RE.findall(html)
    seen: set[str] = set()
    out: list[str] = []
    for email in raw:
        suffix = "." + email.rsplit(".", 1)[-1].lower()
        if suffix in FAKE_EXTS:
            continue
        low = email.lower()
        if low not in seen:
            seen.add(low)
            out.append(email)
    return out


def get_emails_for_job(url: str, session: requests.Session) -> str:
    if not url or url == "N/A":
        return "Not found"
    resp = fetch(url, session)
    if resp is None:
        return "Not found"
    emails = extract_emails_from_html(resp.text)
    return "; ".join(emails) if emails else "Not found"


# ---------------------------------------------------------------------------
# Indeed scraper
# ---------------------------------------------------------------------------

def scrape_indeed(
    query: str, location: str, days: int, max_pages: int,
    session: requests.Session,
) -> list[dict]:
    print(f"\n{'='*60}")
    print(f"[Indeed] query='{query}'  location='{location}'  "
          f"fromage={min(days, 14)}  pages={max_pages}")
    print(f"{'='*60}")

    jobs: list[dict] = []
    fromage = min(days, 14)

    for page in range(max_pages):
        start = page * 10
        url = (
            f"https://www.indeed.com/jobs"
            f"?q={quote_plus(query)}"
            f"&l={quote_plus(location)}"
            f"&fromage={fromage}"
            f"&start={start}"
        )
        print(f"  -> Page {page + 1}/{max_pages}  {url}")

        resp = fetch(url, session)
        if resp is None:
            random_delay()
            continue

        soup = BeautifulSoup(resp.text, "lxml")
        cards = _indeed_find_cards(soup)

        if not cards:
            print(f"  [Indeed] No cards on page {page + 1} - stopping.")
            break

        print(f"  [Indeed] {len(cards)} cards found.")
        for card in cards:
            try:
                job = _parse_indeed_card(card)
                if job:
                    jobs.append(job)
            except Exception as exc:
                print(f"    [WARN] Card parse error: {exc}")

        random_delay()

    print(f"[Indeed] Total collected: {len(jobs)}")
    return jobs


def _indeed_find_cards(soup: BeautifulSoup) -> list:
    for selector in [
        lambda s: s.find_all("div", class_="job_seen_beacon"),
        lambda s: s.find_all("div", attrs={"data-jk": True}),
        lambda s: s.find_all("li", class_=re.compile(r"css-")),
        lambda s: s.find_all("div", class_=re.compile(r"jobsearch-SerpJobCard")),
    ]:
        cards = selector(soup)
        if cards:
            return cards
    return []


def _parse_indeed_card(card: BeautifulSoup) -> dict | None:
    # Title
    title_el = (
        card.find("h2", class_=re.compile(r"jobTitle"))
        or card.find("a", attrs={"data-jk": True})
        or card.find("h2")
    )
    title = clean(title_el.get_text()) if title_el else "N/A"

    # Company
    company_el = (
        card.find("span", attrs={"data-testid": "company-name"})
        or card.find("span", class_=re.compile(r"companyName", re.I))
        or card.find("a", attrs={"data-tn-element": "companyName"})
    )
    company = clean(company_el.get_text()) if company_el else "N/A"

    # Location
    loc_el = (
        card.find("div", attrs={"data-testid": "text-location"})
        or card.find("div", class_=re.compile(r"companyLocation", re.I))
        or card.find("span", class_=re.compile(r"location", re.I))
    )
    location = clean(loc_el.get_text()) if loc_el else "N/A"

    # Salary
    salary_el = (
        card.find("div", class_=re.compile(r"salary|compensation", re.I))
        or card.find("span", class_=re.compile(r"salary", re.I))
    )
    salary = clean(salary_el.get_text()) if salary_el else "N/A"

    # Posted date
    date_el = (
        card.find("span", class_=re.compile(r"^date$|date\b", re.I))
        or card.find("span", attrs={"data-testid": re.compile(r"date", re.I)})
    )
    posted = clean(date_el.get_text()) if date_el else "N/A"

    # URL
    link_el = (
        card.find("a", attrs={"data-jk": True})
        or card.find("a", href=re.compile(r"/rc/clk|/viewjob", re.I))
    )
    job_url = "N/A"
    if link_el:
        href = link_el.get("href", "")
        job_url = href if href.startswith("http") else "https://www.indeed.com" + href

    if title == "N/A" and company == "N/A":
        return None

    return {
        "source": "Indeed",
        "title": title,
        "company": company,
        "location": location,
        "salary": salary,
        "posted": posted,
        "url": job_url,
    }


# ---------------------------------------------------------------------------
# LinkedIn scraper
# ---------------------------------------------------------------------------

def scrape_linkedin(
    query: str, location: str, days: int, max_pages: int,
    session: requests.Session,
) -> list[dict]:
    print(f"\n{'='*60}")
    print(f"[LinkedIn] query='{query}'  location='{location}'  "
          f"days={days}  pages={max_pages}")
    print(f"{'='*60}")

    tpr = "r86400" if days <= 1 else ("r604800" if days <= 7 else "r2592000")
    jobs: list[dict] = []

    for page in range(max_pages):
        start = page * 25
        url = (
            "https://www.linkedin.com/jobs/search/"
            f"?keywords={quote_plus(query)}"
            f"&location={quote_plus(location)}"
            f"&f_TPR={tpr}"
            f"&start={start}"
        )
        print(f"  -> Page {page + 1}/{max_pages}  {url}")

        resp = fetch(url, session)
        if resp is None:
            jobs.append(_li_fallback(location, url, "blocked/timeout"))
            random_delay()
            continue

        soup = BeautifulSoup(resp.text, "lxml")
        cards = _linkedin_find_cards(soup)

        if not cards:
            print("  [LinkedIn] No cards - site may be rate-limiting; saving fallback row.")
            jobs.append(_li_fallback(location, url, "no cards parsed"))
            break

        print(f"  [LinkedIn] {len(cards)} cards found.")
        for card in cards:
            try:
                job = _parse_linkedin_card(card)
                if job:
                    jobs.append(job)
            except Exception as exc:
                print(f"    [WARN] Card parse error: {exc}")

        random_delay()

    print(f"[LinkedIn] Total collected: {len(jobs)}")
    return jobs


def _li_fallback(location: str, url: str, reason: str) -> dict:
    return {
        "source": "LinkedIn",
        "title": f"Search page ({reason})",
        "company": "N/A",
        "location": location,
        "salary": "N/A",
        "posted": "N/A",
        "url": url,
    }


def _linkedin_find_cards(soup: BeautifulSoup) -> list:
    for selector in [
        lambda s: s.find_all("div", class_=re.compile(r"base-card")),
        lambda s: s.find_all("div", class_="job-search-card"),
        lambda s: s.find_all("li", class_=re.compile(r"result-card")),
        lambda s: s.find_all("div", class_=re.compile(r"jobs-search__results")),
    ]:
        cards = selector(soup)
        if cards:
            return cards
    return []


def _parse_linkedin_card(card: BeautifulSoup) -> dict | None:
    # Title
    title_el = (
        card.find("h3", class_=re.compile(r"base-search-card__title"))
        or card.find("h3", class_=re.compile(r"result-card__title"))
        or card.find("a", class_=re.compile(r"result-card__full-card-link"))
    )
    title = clean(title_el.get_text()) if title_el else "N/A"

    # Company
    company_el = (
        card.find("h4", class_=re.compile(r"base-search-card__subtitle"))
        or card.find("a", class_=re.compile(r"hidden-nested-link"))
        or card.find("span", class_=re.compile(r"result-card__subtitle"))
    )
    company = clean(company_el.get_text()) if company_el else "N/A"

    # Location
    loc_el = (
        card.find("span", class_=re.compile(r"job-search-card__location"))
        or card.find("span", class_=re.compile(r"result-card__location"))
    )
    location = clean(loc_el.get_text()) if loc_el else "N/A"

    # Posted (prefer <time datetime="...">)
    time_el = card.find("time")
    if time_el:
        posted = time_el.get("datetime") or clean(time_el.get_text())
    else:
        date_el = card.find("span", class_=re.compile(r"listdate|posted-date", re.I))
        posted = clean(date_el.get_text()) if date_el else "N/A"

    # URL
    link_el = (
        card.find("a", class_=re.compile(r"base-card__full-link"))
        or card.find("a", class_=re.compile(r"result-card__full-card-link"))
        or card.find("a", href=re.compile(r"/jobs/view/"))
    )
    job_url = "N/A"
    if link_el:
        href = link_el.get("href", "")
        job_url = href if href.startswith("http") else "https://www.linkedin.com" + href

    if title == "N/A" and company == "N/A":
        return None

    return {
        "source": "LinkedIn",
        "title": title,
        "company": company,
        "location": location,
        "salary": "N/A",
        "posted": posted,
        "url": job_url,
    }


# ---------------------------------------------------------------------------
# ma.indeed.com scraper  (Morocco-specific domain)
# ---------------------------------------------------------------------------

def scrape_ma_indeed(
    query: str, location: str, days: int, max_pages: int,
    session: requests.Session,
) -> list[dict]:
    print(f"\n{'='*60}")
    print(f"[ma.indeed] query='{query}'  location='{location}'  "
          f"fromage={min(days,14)}  pages={max_pages}")
    print(f"{'='*60}")

    jobs: list[dict] = []
    fromage = min(days, 14)

    for page in range(max_pages):
        start = page * 10
        url = (
            f"https://ma.indeed.com/jobs"
            f"?q={quote_plus(query)}"
            f"&l={quote_plus(location)}"
            f"&fromage={fromage}"
            f"&start={start}"
        )
        print(f"  -> Page {page + 1}/{max_pages}  {url}")

        resp = fetch(url, session)
        if resp is None:
            random_delay()
            continue

        soup = BeautifulSoup(resp.text, "lxml")
        cards = _indeed_find_cards(soup)

        if not cards:
            print(f"  [ma.indeed] No cards on page {page + 1} - stopping.")
            break

        print(f"  [ma.indeed] {len(cards)} cards found.")
        for card in cards:
            try:
                job = _parse_indeed_card(card)
                if job:
                    job["source"] = "ma.indeed"
                    jobs.append(job)
            except Exception as exc:
                print(f"    [WARN] Card parse error: {exc}")

        random_delay()

    print(f"[ma.indeed] Total collected: {len(jobs)}")
    return jobs


# ---------------------------------------------------------------------------
# Indeed + ma.indeed scraper  (Playwright / real Chromium browser)
# Bypasses Cloudflare 403 that blocks plain requests.
# ---------------------------------------------------------------------------

def scrape_indeed_playwright(
    query: str, location: str, days: int, max_pages: int,
    session: requests.Session,  # kept for API compatibility; not used
) -> list[dict]:
    if not _PLAYWRIGHT_OK:
        print("[Indeed/PW] playwright not installed - skipping.")
        return []

    print(f"\n{'='*60}")
    print(f"[Indeed/PW] query='{query}'  location='{location}'  "
          f"fromage={min(days, 14)}  pages={max_pages}")
    print(f"{'='*60}")

    jobs: list[dict] = []
    fromage = min(days, 14)
    domains = [
        ("ma.indeed", "ma.indeed.com"),
        ("Indeed",    "www.indeed.com"),
    ]

    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            headless=True,
            args=[
                "--no-sandbox",
                "--disable-blink-features=AutomationControlled",
                "--disable-dev-shm-usage",
                "--disable-infobars",
                "--window-size=1366,768",
            ],
        )
        ctx = browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1366, "height": 768},
            locale="en-US",
            timezone_id="America/New_York",
        )
        # Mask the navigator.webdriver flag that Cloudflare checks
        ctx.add_init_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined});"
        )

        for source_name, domain in domains:
            page = ctx.new_page()
            try:
                for pg in range(max_pages):
                    start = pg * 10
                    url = (
                        f"https://{domain}/jobs"
                        f"?q={quote_plus(query)}"
                        f"&l={quote_plus(location)}"
                        f"&fromage={fromage}"
                        f"&start={start}"
                    )
                    print(f"  -> [{source_name}] Page {pg+1}/{max_pages}  {url}")

                    try:
                        page.goto(url, wait_until="domcontentloaded", timeout=30000)
                        page.wait_for_timeout(random.randint(2000, 3500))
                        try:
                            page.wait_for_selector(
                                "[data-jk], .job_seen_beacon, [class*='jobsearch-SerpJobCard']",
                                timeout=8000,
                            )
                        except Exception:
                            pass
                        html = page.content()
                    except Exception as exc:
                        print(f"    [WARN] [{source_name}] navigation error: {exc}")
                        break

                    soup = BeautifulSoup(html, "lxml")
                    cards = _indeed_find_cards(soup)

                    if not cards:
                        print(f"  [{source_name}/PW] No cards on page {pg+1} - stopping.")
                        break

                    print(f"  [{source_name}/PW] {len(cards)} cards found.")
                    for card in cards:
                        try:
                            job = _parse_indeed_card(card)
                            if job:
                                job["source"] = source_name
                                url_val = job.get("url", "N/A")
                                if url_val != "N/A" and not url_val.startswith("http"):
                                    job["url"] = f"https://{domain}{url_val}"
                                jobs.append(job)
                        except Exception as exc:
                            print(f"    [WARN] Card parse error: {exc}")

                    time.sleep(random.uniform(1.5, 3.5))

            finally:
                page.close()

        ctx.close()
        browser.close()

    print(f"[Indeed/PW] Total collected: {len(jobs)}")
    return jobs


# ---------------------------------------------------------------------------
# Rekrute.com scraper
# ---------------------------------------------------------------------------

def scrape_rekrute(
    query: str, location: str, days: int, max_pages: int,
    session: requests.Session,
) -> list[dict]:
    print(f"\n{'='*60}")
    print(f"[Rekrute] query='{query}'  location='{location}'  pages={max_pages}")
    print(f"{'='*60}")

    jobs: list[dict] = []
    city = location.split(",")[0].strip()

    for page in range(1, max_pages + 1):
        url = (
            f"https://www.rekrute.com/offres.html"
            f"?s=3&p={page}&lang=1"
            f"&query={quote_plus(query)}"
            f"&location={quote_plus(city)}"
        )
        print(f"  -> Page {page}/{max_pages}  {url}")

        resp = fetch(url, session)
        if resp is None:
            random_delay()
            continue

        soup = BeautifulSoup(resp.text, "lxml")
        cards = _rekrute_find_cards(soup)

        if not cards:
            print(f"  [Rekrute] No cards on page {page} - stopping.")
            break

        print(f"  [Rekrute] {len(cards)} cards found.")
        for card in cards:
            try:
                job = _parse_rekrute_card(card)
                if job:
                    jobs.append(job)
            except Exception as exc:
                print(f"    [WARN] Card parse error: {exc}")

        random_delay()

    print(f"[Rekrute] Total collected: {len(jobs)}")
    return jobs


def _rekrute_find_cards(soup: BeautifulSoup) -> list:
    for selector in [
        lambda s: s.find_all("li", class_=re.compile(r"post-id")),
        lambda s: s.find_all("div", class_=re.compile(r"post-id")),
        lambda s: s.select("ul.list-offres li"),
        lambda s: s.find_all("div", class_=re.compile(r"job-item|offre")),
        lambda s: s.find_all("article"),
    ]:
        cards = selector(soup)
        if cards:
            return cards
    return []


def _parse_rekrute_card(card: BeautifulSoup) -> dict | None:
    # Title
    title_el = (
        card.find("a", class_=re.compile(r"titreJob|job-title|title", re.I))
        or card.find("h2")
        or card.find("h3")
    )
    title = clean(title_el.get_text()) if title_el else "N/A"

    # Company
    company_el = (
        card.find("span", class_=re.compile(r"company|entreprise", re.I))
        or card.find("a", class_=re.compile(r"company|entreprise", re.I))
        or card.find("div", class_=re.compile(r"company", re.I))
    )
    company = clean(company_el.get_text()) if company_el else "N/A"

    # Location
    loc_el = (
        card.find("span", class_=re.compile(r"location|ville|lieu", re.I))
        or card.find("div", class_=re.compile(r"location|ville", re.I))
    )
    location = clean(loc_el.get_text()) if loc_el else "N/A"

    # Salary
    sal_el = card.find("span", class_=re.compile(r"salary|salaire", re.I))
    salary = clean(sal_el.get_text()) if sal_el else "N/A"

    # Posted date
    date_el = (
        card.find("em", class_=re.compile(r"date", re.I))
        or card.find("span", class_=re.compile(r"date", re.I))
        or card.find("time")
    )
    posted = clean(date_el.get_text()) if date_el else "N/A"

    # URL
    link_el = title_el if (title_el and title_el.name == "a") else card.find("a")
    job_url = "N/A"
    if link_el:
        href = link_el.get("href", "")
        job_url = href if href.startswith("http") else "https://www.rekrute.com" + href

    if title == "N/A" and company == "N/A":
        return None

    return {
        "source": "Rekrute",
        "title": title,
        "company": company,
        "location": location,
        "salary": salary,
        "posted": posted,
        "url": job_url,
    }


# ---------------------------------------------------------------------------
# Emploi.ma scraper
# ---------------------------------------------------------------------------

def scrape_emploima(
    query: str, location: str, days: int, max_pages: int,
    session: requests.Session,
) -> list[dict]:
    print(f"\n{'='*60}")
    print(f"[Emploi.ma] query='{query}'  location='{location}'  pages={max_pages}")
    print(f"{'='*60}")

    jobs: list[dict] = []
    city = location.split(",")[0].strip()
    # Emploi.ma uses hyphenated lowercase slugs in the URL path
    slug = re.sub(r"\s+", "-", query.strip().lower())
    slug = re.sub(r"[^a-z0-9\-]", "", slug)

    for page in range(1, max_pages + 1):
        url = (
            f"https://www.emploi.ma/recherche-jobs-maroc/{slug}.html"
            f"?page={page}&location={quote_plus(city)}"
        )
        print(f"  -> Page {page}/{max_pages}  {url}")

        resp = fetch(url, session)
        if resp is None:
            random_delay()
            continue

        soup = BeautifulSoup(resp.text, "lxml")
        cards = _emploima_find_cards(soup)

        if not cards:
            # Fallback: general search endpoint
            url2 = (
                f"https://www.emploi.ma/recherche-jobs-maroc/{slug}.html"
                f"?page={page}"
            )
            print(f"  [Emploi.ma] No cards with city filter, trying: {url2}")
            resp2 = fetch(url2, session)
            if resp2:
                soup = BeautifulSoup(resp2.text, "lxml")
                cards = _emploima_find_cards(soup)

        if not cards:
            print(f"  [Emploi.ma] No cards on page {page} - stopping.")
            break

        print(f"  [Emploi.ma] {len(cards)} cards found.")
        for card in cards:
            try:
                job = _parse_emploima_card(card)
                if job:
                    jobs.append(job)
            except Exception as exc:
                print(f"    [WARN] Card parse error: {exc}")

        random_delay()

    print(f"[Emploi.ma] Total collected: {len(jobs)}")
    return jobs


def _emploima_find_cards(soup: BeautifulSoup) -> list:
    for selector in [
        lambda s: s.find_all("div", class_=re.compile(r"job-item|jobitem|offre-item", re.I)),
        lambda s: s.find_all("li",  class_=re.compile(r"job-item|offre", re.I)),
        lambda s: s.select(".jobs-list .job"),
        lambda s: s.select(".list-offres li"),
        lambda s: s.find_all("article", class_=re.compile(r"job|offre", re.I)),
        lambda s: s.find_all("div", attrs={"data-id": True}),
        lambda s: s.find_all("div", class_=re.compile(r"card.*job|job.*card", re.I)),
    ]:
        cards = selector(soup)
        if cards:
            return cards
    return []


def _parse_emploima_card(card: BeautifulSoup) -> dict | None:
    # Title
    title_el = (
        card.find("h2", class_=re.compile(r"title|titre|job", re.I))
        or card.find("h3", class_=re.compile(r"title|titre|job", re.I))
        or card.find("a",  class_=re.compile(r"title|titre|job", re.I))
        or card.find("h2")
        or card.find("h3")
    )
    title = clean(title_el.get_text()) if title_el else "N/A"

    # Company
    company_el = (
        card.find("span", class_=re.compile(r"company|entreprise|recruteur", re.I))
        or card.find("div", class_=re.compile(r"company|entreprise", re.I))
        or card.find("a",   class_=re.compile(r"company|entreprise", re.I))
    )
    company = clean(company_el.get_text()) if company_el else "N/A"

    # Location
    loc_el = (
        card.find("span", class_=re.compile(r"location|ville|lieu|region", re.I))
        or card.find("div", class_=re.compile(r"location|ville", re.I))
    )
    location = clean(loc_el.get_text()) if loc_el else "N/A"

    # Salary
    sal_el = card.find(class_=re.compile(r"salary|salaire|remuneration", re.I))
    salary = clean(sal_el.get_text()) if sal_el else "N/A"

    # Posted date
    date_el = (
        card.find("time")
        or card.find(class_=re.compile(r"date|publi|posted", re.I))
    )
    posted = "N/A"
    if date_el:
        posted = date_el.get("datetime") or clean(date_el.get_text())

    # URL
    link_el = card.find("a", href=re.compile(r"/offre|/job|/emploi", re.I))
    if not link_el:
        link_el = card.find("a")
    job_url = "N/A"
    if link_el:
        href = link_el.get("href", "")
        job_url = href if href.startswith("http") else "https://www.emploi.ma" + href

    if title == "N/A" and company == "N/A":
        return None

    return {
        "source": "Emploi.ma",
        "title": title,
        "company": company,
        "location": location,
        "salary": salary,
        "posted": posted,
        "url": job_url,
    }


# ---------------------------------------------------------------------------
# Glassdoor scraper  (Playwright -- Cloudflare + JS-rendered)
# ---------------------------------------------------------------------------

def scrape_glassdoor(
    query: str, location: str, days: int, max_pages: int,
    session: requests.Session,
) -> list[dict]:
    if not _PLAYWRIGHT_OK:
        print("[Glassdoor] playwright not installed - skipping.")
        return []

    print(f"\n{'='*60}")
    print(f"[Glassdoor] query='{query}'  location='{location}'  "
          f"fromAge={min(days, 14)}  pages={max_pages}")
    print(f"{'='*60}")

    jobs: list[dict] = []

    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            headless=True,
            args=[
                "--no-sandbox",
                "--disable-blink-features=AutomationControlled",
                "--disable-dev-shm-usage",
                "--disable-infobars",
                "--window-size=1366,768",
            ],
        )
        ctx = browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1366, "height": 768},
            locale="en-US",
            timezone_id="America/New_York",
        )
        ctx.add_init_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined});"
        )
        page = ctx.new_page()

        try:
            for pg in range(max_pages):
                start = pg * 30
                url = (
                    f"https://www.glassdoor.com/Job/jobs.htm"
                    f"?sc.keyword={quote_plus(query)}"
                    f"&locKeyword={quote_plus(location)}"
                    f"&fromAge={min(days, 14)}"
                    f"&start={start}"
                )
                print(f"  -> Page {pg+1}/{max_pages}  {url}")

                try:
                    page.goto(url, wait_until="domcontentloaded", timeout=30000)
                    page.wait_for_timeout(random.randint(2500, 4000))
                    try:
                        page.wait_for_selector(
                            "li[data-test='jobListing'], [class*='JobCard'], li[class*='react-job-listing']",
                            timeout=8000,
                        )
                    except Exception:
                        pass
                    html = page.content()
                except Exception as exc:
                    print(f"    [WARN] [Glassdoor] navigation error: {exc}")
                    break

                soup = BeautifulSoup(html, "lxml")
                cards = _glassdoor_find_cards(soup)

                if not cards:
                    print(f"  [Glassdoor] No cards on page {pg+1} - stopping.")
                    break

                print(f"  [Glassdoor] {len(cards)} cards found.")
                for card in cards:
                    try:
                        job = _parse_glassdoor_card(card)
                        if job:
                            jobs.append(job)
                    except Exception as exc:
                        print(f"    [WARN] Card parse error: {exc}")

                time.sleep(random.uniform(2.0, 4.0))

        finally:
            page.close()
            ctx.close()
            browser.close()

    print(f"[Glassdoor] Total collected: {len(jobs)}")
    return jobs


def _glassdoor_find_cards(soup: BeautifulSoup) -> list:
    for selector in [
        lambda s: s.find_all("li", attrs={"data-test": "jobListing"}),
        lambda s: s.find_all("li", class_=re.compile(r"react-job-listing|JobCard", re.I)),
        lambda s: s.select("[class*='JobCard']"),
        lambda s: s.find_all("div", attrs={"data-id": True}),
        lambda s: s.find_all("article", class_=re.compile(r"job|listing", re.I)),
    ]:
        cards = selector(soup)
        if cards:
            return cards
    return []


def _parse_glassdoor_card(card: BeautifulSoup) -> dict | None:
    # Title
    title_el = (
        card.find("a", attrs={"data-test": "job-title"})
        or card.find(class_=re.compile(r"jobTitle|JobTitle", re.I))
        or card.find("a", class_=re.compile(r"jobLink|job-title", re.I))
        or card.find("h2")
        or card.find("h3")
    )
    title = clean(title_el.get_text()) if title_el else "N/A"

    # Company
    company_el = (
        card.find(attrs={"data-test": "employer-name"})
        or card.find(class_=re.compile(r"EmployerProfile|employer-name|companyName", re.I))
        or card.find("span", class_=re.compile(r"company", re.I))
    )
    company = clean(company_el.get_text()) if company_el else "N/A"

    # Location
    loc_el = (
        card.find(attrs={"data-test": "emp-location"})
        or card.find(class_=re.compile(r"location|city", re.I))
    )
    location = clean(loc_el.get_text()) if loc_el else "N/A"

    # Salary
    sal_el = (
        card.find(attrs={"data-test": "salary-estimate"})
        or card.find(class_=re.compile(r"salary|compensation", re.I))
    )
    salary = clean(sal_el.get_text()) if sal_el else "N/A"

    # Posted date
    date_el = card.find("time") or card.find(class_=re.compile(r"date|posted|age", re.I))
    posted = "N/A"
    if date_el:
        posted = date_el.get("datetime") or clean(date_el.get_text())

    # URL
    link_el = (
        card.find("a", attrs={"data-test": "job-title"})
        or card.find("a", class_=re.compile(r"jobLink|job-title|jobTitle", re.I))
        or card.find("a", href=re.compile(r"/job-listing/|/partner/|/jobs/", re.I))
        or card.find("a")
    )
    job_url = "N/A"
    if link_el:
        href = link_el.get("href", "")
        job_url = href if href.startswith("http") else "https://www.glassdoor.com" + href

    if title == "N/A" and company == "N/A":
        return None

    return {
        "source": "Glassdoor",
        "title": title,
        "company": company,
        "location": location,
        "salary": salary,
        "posted": posted,
        "url": job_url,
    }


# ---------------------------------------------------------------------------
# Anapec.org scraper  (Moroccan government employment agency)
# ---------------------------------------------------------------------------

def scrape_anapec(
    query: str, location: str, days: int, max_pages: int,
    session: requests.Session,
) -> list[dict]:
    print(f"\n{'='*60}")
    print(f"[Anapec] query='{query}'  location='{location}'  pages={max_pages}")
    print(f"{'='*60}")

    jobs: list[dict] = []
    city = location.split(",")[0].strip()

    for page in range(1, max_pages + 1):
        url = (
            f"https://www.anapec.org/sigec-app-rv/front/chercheurs/rechercheOffre"
            f"?motCle={quote_plus(query)}"
            f"&regionOffre={quote_plus(city)}"
            f"&page={page}"
        )
        print(f"  -> Page {page}/{max_pages}  {url}")

        resp = fetch(url, session)
        if resp is None:
            random_delay()
            continue

        soup = BeautifulSoup(resp.text, "lxml")
        cards = _anapec_find_cards(soup)

        if not cards:
            print(f"  [Anapec] No cards on page {page} - stopping.")
            break

        print(f"  [Anapec] {len(cards)} cards found.")
        for card in cards:
            try:
                job = _parse_anapec_card(card)
                if job:
                    jobs.append(job)
            except Exception as exc:
                print(f"    [WARN] Card parse error: {exc}")

        random_delay()

    print(f"[Anapec] Total collected: {len(jobs)}")
    return jobs


def _anapec_find_cards(soup: BeautifulSoup) -> list:
    for selector in [
        lambda s: s.find_all("div", class_=re.compile(r"box-offre|offre-item|item-offre", re.I)),
        lambda s: s.find_all("li",  class_=re.compile(r"offre|job", re.I)),
        lambda s: s.select(".list-offres .offre"),
        lambda s: s.select(".offres-list li"),
        lambda s: s.find_all("div", class_=re.compile(r"card.*offre|offre.*card", re.I)),
        lambda s: s.find_all("article"),
        lambda s: s.find_all("tr", class_=re.compile(r"offre|job|ligne", re.I)),
    ]:
        cards = selector(soup)
        if cards:
            return cards
    return []


def _parse_anapec_card(card: BeautifulSoup) -> dict | None:
    # Title
    title_el = (
        card.find("a", class_=re.compile(r"title|titre|poste|intitule", re.I))
        or card.find("h3")
        or card.find("h2")
        or card.find("td", class_=re.compile(r"intitule|title|poste", re.I))
    )
    title = clean(title_el.get_text()) if title_el else "N/A"

    # Company
    company_el = (
        card.find(class_=re.compile(r"entreprise|company|employeur", re.I))
        or card.find("td", class_=re.compile(r"entreprise|company", re.I))
    )
    company = clean(company_el.get_text()) if company_el else "N/A"

    # Location
    loc_el = (
        card.find(class_=re.compile(r"ville|region|location|lieu", re.I))
        or card.find("td", class_=re.compile(r"ville|region|location", re.I))
    )
    location = clean(loc_el.get_text()) if loc_el else "N/A"

    # Salary
    sal_el = card.find(class_=re.compile(r"salaire|salary|remuneration", re.I))
    salary = clean(sal_el.get_text()) if sal_el else "N/A"

    # Posted date
    date_el = (
        card.find("time")
        or card.find(class_=re.compile(r"date|publi|posted", re.I))
        or card.find("td", class_=re.compile(r"date", re.I))
    )
    posted = "N/A"
    if date_el:
        posted = date_el.get("datetime") or clean(date_el.get_text())

    # URL
    link_el = (
        card.find("a", href=re.compile(r"/offre|/job|detail|fiche", re.I))
        or card.find("a")
    )
    job_url = "N/A"
    if link_el:
        href = link_el.get("href", "")
        job_url = href if href.startswith("http") else "https://www.anapec.org" + href

    if title == "N/A" and company == "N/A":
        return None

    return {
        "source": "Anapec",
        "title": title,
        "company": company,
        "location": location,
        "salary": salary,
        "posted": posted,
        "url": job_url,
    }


# ---------------------------------------------------------------------------
# Maroc Annonces scraper  (classifieds -- offres-emploi section)
# ---------------------------------------------------------------------------

def scrape_marocannonces(
    query: str, location: str, days: int, max_pages: int,
    session: requests.Session,
) -> list[dict]:
    print(f"\n{'='*60}")
    print(f"[MarocAnnonces] query='{query}'  location='{location}'  pages={max_pages}")
    print(f"{'='*60}")

    jobs: list[dict] = []
    city = location.split(",")[0].strip()

    for page in range(1, max_pages + 1):
        if page == 1:
            url = (
                f"https://www.marocannonces.com/maroc/offres-emploi-b309.html"
                f"?kw={quote_plus(query)}"
                f"&prt={quote_plus(city)}"
            )
        else:
            url = (
                f"https://www.marocannonces.com/maroc/offres-emploi-b309-p{page}.html"
                f"?kw={quote_plus(query)}"
                f"&prt={quote_plus(city)}"
            )
        print(f"  -> Page {page}/{max_pages}  {url}")

        resp = fetch(url, session)
        if resp is None:
            random_delay()
            continue

        soup = BeautifulSoup(resp.text, "lxml")
        cards = _marocannonces_find_cards(soup)

        if not cards:
            print(f"  [MarocAnnonces] No cards on page {page} - stopping.")
            break

        print(f"  [MarocAnnonces] {len(cards)} cards found.")
        for card in cards:
            try:
                job = _parse_marocannonces_card(card)
                if job:
                    jobs.append(job)
            except Exception as exc:
                print(f"    [WARN] Card parse error: {exc}")

        random_delay()

    print(f"[MarocAnnonces] Total collected: {len(jobs)}")
    return jobs


def _marocannonces_find_cards(soup: BeautifulSoup) -> list:
    for selector in [
        lambda s: s.select("ul.cars-list > li"),
        lambda s: s.find_all("li", class_=re.compile(r"holder|listing|ann", re.I)),
        lambda s: s.select(".listing-list li"),
        lambda s: s.find_all("div", class_=re.compile(r"ann-item|listing-item|ad-item", re.I)),
        lambda s: s.find_all("article", class_=re.compile(r"ann|listing|ad", re.I)),
    ]:
        cards = selector(soup)
        if cards:
            return cards
    return []


def _parse_marocannonces_card(card: BeautifulSoup) -> dict | None:
    # Title
    title_el = (
        card.find("h3", class_=re.compile(r"title|titre", re.I))
        or card.find("a", class_=re.compile(r"title|titre|listing", re.I))
        or card.find("h3")
        or card.find("h2")
    )
    title = clean(title_el.get_text()) if title_el else "N/A"

    # Location
    loc_el = (
        card.find(class_=re.compile(r"city|ville|location|region|lieu", re.I))
        or card.find("span", class_=re.compile(r"place", re.I))
    )
    location = clean(loc_el.get_text()) if loc_el else "N/A"

    # Posted date
    date_el = (
        card.find("time")
        or card.find(class_=re.compile(r"date|time|publi", re.I))
    )
    posted = "N/A"
    if date_el:
        posted = date_el.get("datetime") or clean(date_el.get_text())

    # URL
    link_el = (
        card.find("a", href=re.compile(r"/annonce|/offre|/emploi", re.I))
        or card.find("a")
    )
    job_url = "N/A"
    if link_el:
        href = link_el.get("href", "")
        job_url = href if href.startswith("http") else "https://www.marocannonces.com" + href

    if title == "N/A":
        return None

    return {
        "source": "MarocAnnonces",
        "title": title,
        "company": "N/A",  # classifieds rarely show company name on card
        "location": location,
        "salary": "N/A",
        "posted": posted,
        "url": job_url,
    }


# ---------------------------------------------------------------------------
# CSV output
# ---------------------------------------------------------------------------

def save_csv(jobs: list[dict], path: str = "job_results.csv") -> None:
    print(f"\n[CSV] Writing {len(jobs)} rows -> {path}")
    with open(path, "w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=CSV_COLUMNS, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(jobs)
    print(f"[CSV] Saved: {path}")


# ---------------------------------------------------------------------------
# Excel output
# ---------------------------------------------------------------------------

def save_excel(jobs: list[dict], path: str = "job_results.xlsx") -> None:
    print(f"[Excel] Writing {len(jobs)} rows -> {path}")

    wb = openpyxl.Workbook()

    _build_jobs_sheet(wb.active, jobs)
    _build_summary_sheet(wb.create_sheet("Summary"), jobs)

    try:
        wb.save(path)
    except PermissionError:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = path.replace(".xlsx", f"_{ts}.xlsx")
        print(f"[Excel] File locked - saving as {path}")
        wb.save(path)
    print(f"[Excel] Saved: {path}")


def _header_cell(ws, row: int, col: int, value: str) -> None:
    cell = ws.cell(row=row, column=col, value=value)
    cell.fill = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
    cell.font = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
    cell.alignment = Alignment(horizontal="center", vertical="center")


def _build_jobs_sheet(ws, jobs: list[dict]) -> None:
    ws.title = "Jobs"

    # Header row
    for col, name in enumerate(CSV_COLUMNS, start=1):
        _header_cell(ws, 1, col, name.upper())
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"

    url_col = CSV_COLUMNS.index("url") + 1
    alt_fill = PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")

    # Data rows
    for r, job in enumerate(jobs, start=2):
        fill = alt_fill if r % 2 == 0 else None
        for c, col in enumerate(CSV_COLUMNS, start=1):
            val = job.get(col, "")
            cell = ws.cell(row=r, column=c, value=val)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if fill:
                cell.fill = fill
            if c == url_col and val and val != "N/A":
                cell.hyperlink = val
                cell.font = Font(color="0563C1", underline="single")

    # Auto-size columns (cap at 60)
    for c, name in enumerate(CSV_COLUMNS, start=1):
        col_letter = get_column_letter(c)
        max_len = len(name)
        for r in range(2, len(jobs) + 2):
            v = str(ws.cell(row=r, column=c).value or "")
            max_len = max(max_len, min(len(v), 60))
        ws.column_dimensions[col_letter].width = max_len + 3


def _build_summary_sheet(ws, jobs: list[dict]) -> None:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    sources = ["LinkedIn", "ma.indeed", "Rekrute", "Emploi.ma", "Indeed",
               "Glassdoor", "Anapec", "MarocAnnonces"]
    email_n = sum(1 for j in jobs if j.get("emails", "Not found") != "Not found")

    # Per-city counts
    city_counts: dict[str, int] = {}
    for j in jobs:
        c = j.get("search_city", "Unknown")
        city_counts[c] = city_counts.get(c, 0) + 1

    # Per-title counts
    title_counts: dict[str, int] = {}
    for j in jobs:
        q = j.get("query", j.get("title", "Unknown"))
        title_counts[q] = title_counts.get(q, 0) + 1

    rows: list[tuple] = [
        ("Scrape Summary", ""),
        ("Generated at", now),
        ("", ""),
        ("Metric", "Value"),
        ("Total unique jobs", len(jobs)),
    ]
    for src in sources:
        n = sum(1 for j in jobs if j.get("source") == src)
        rows.append((f"  {src}", n))
    rows += [
        ("Jobs with emails found", email_n),
        ("Jobs without emails", len(jobs) - email_n),
        ("", ""),
        ("By city", "Count"),
    ]
    for city, count in city_counts.items():
        rows.append((f"  {city}", count))
    rows.append(("", ""))
    rows.append(("By job title", "Count"))
    for title, count in title_counts.items():
        rows.append((f"  {title}", count))

    header_labels = {"Scrape Summary", "Metric", "By city", "By job title"}

    for r, (label, value) in enumerate(rows, start=1):
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=2, value=value)
        if label in header_labels:
            for c in (1, 2):
                cell = ws.cell(row=r, column=c)
                cell.fill = PatternFill(
                    start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid"
                )
                cell.font = Font(bold=True, color="FFFFFF", name="Calibri")
        elif label == "Generated at":
            ws.cell(row=r, column=1).font = Font(bold=True)

    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 22


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

DEFAULT_TITLES = [
    # ── Full Stack ──────────────────────────────────────────────
    "Full Stack Developer",
    "Full Stack Engineer",
    # ── Frontend ────────────────────────────────────────────────
    "Frontend Developer",
    # "Frontend Engineer",
    # "React Developer",
    # "Angular Developer",
    # "Vue.js Developer",
    # "UI Developer",
    # ── Backend ─────────────────────────────────────────────────
    # "Backend Developer",
    # "Backend Engineer",
    # "Node.js Developer",
    # "Python Developer",
    # "Java Developer",
    # ".NET Developer",
    # "PHP Developer",
    # "Ruby on Rails Developer",
    # ── General Software ────────────────────────────────────────
    # "Software Engineer",
    # "Software Developer",
    # "Web Developer",
    # ── Mobile ──────────────────────────────────────────────────
    # "Mobile Developer",
    # "iOS Developer",
    # "Android Developer",
    # "React Native Developer",
    # "Flutter Developer",
    # ── Data / AI / ML ──────────────────────────────────────────
    # "Data Engineer",
    # "Data Scientist",
    # "Machine Learning Engineer",
    # "AI Engineer",
    # "Data Analyst",
    # "Business Intelligence Developer",
    # "Big Data Engineer",
    # ── DevOps / Cloud / Infra ──────────────────────────────────
    # "DevOps Engineer",
    # "Cloud Engineer",
    # "Site Reliability Engineer",
    # "Systems Administrator",
    # "Network Engineer",
    # "Infrastructure Engineer",
    # ── Security ────────────────────────────────────────────────
    # "Cybersecurity Engineer",
    # "Security Engineer",
    # "Security Analyst",
    # "Penetration Tester",
    # ── QA / Testing ────────────────────────────────────────────
    # "QA Engineer",
    # "Test Automation Engineer",
    # "Software Tester",
    # ── Database ────────────────────────────────────────────────
    # "Database Administrator",
    # "Database Developer",
    # ── Architecture / Lead ─────────────────────────────────────
    # "Solution Architect",
    # "Technical Lead",
    # "Tech Lead",
    # "Enterprise Architect",
    # ── Management / Agile ──────────────────────────────────────
    # "IT Project Manager",
    # "Scrum Master",
    # "Product Owner",
    # "IT Manager",
    # ── Consulting / ERP ────────────────────────────────────────
    # "ERP Consultant",
    # "SAP Consultant",
    # "IT Consultant",
    # "CRM Developer",
    # ── Embedded / Hardware-adjacent ────────────────────────────
    # "Embedded Software Engineer",
    # "Firmware Engineer",
]


def build_locations(args) -> list[tuple[str, str]]:
    """Return list of (display_city, full_location_string) pairs."""
    country = args.country.strip()
    results = []

    raw_cities = args.cities if args.cities else ([args.city] if args.city.strip() else [])

    if raw_cities:
        for city in raw_cities:
            city = city.strip()
            if not city:
                continue
            parts = [p for p in [city, country] if p]
            results.append((city, ", ".join(parts)))
    else:
        loc = args.location.strip() or "Remote"
        results.append((loc, loc))

    return results


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Job Scraping Agent",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Examples:\n"
            "  python job_agent.py --cities Casablanca Rabat --country Morocco\n"
            "  python job_agent.py --cities Casablanca Rabat Marrakech --country Morocco\n"
            "  python job_agent.py --cities Casablanca --country Morocco "
            "--titles \"Full Stack Developer\" \"Frontend Developer\"\n"
            "  python job_agent.py --location Remote"
        ),
    )
    parser.add_argument(
        "--titles", nargs="+",
        default=DEFAULT_TITLES,
        metavar="TITLE",
        help="One or more job titles (quote multi-word titles)",
    )
    parser.add_argument(
        "--cities", nargs="+",
        default=[],
        metavar="CITY",
        help="One or more cities to search (e.g. --cities Casablanca Rabat)",
    )
    parser.add_argument("--country",  default="",       help="Country appended to every city (e.g. Morocco)")
    parser.add_argument("--city",     default="",       help="Single city (use --cities for multiple)")
    parser.add_argument("--location", default="Remote", help="Fallback when no --city/--cities given")
    parser.add_argument("--days",     type=int, default=14, help="Max age of postings in days")
    parser.add_argument("--pages",    type=int, default=2,
                        help="Max pages per source per title (keep low when using many titles)")
    args = parser.parse_args()

    locations = build_locations(args)   # list of (city_label, full_location)

    # Build scraper list once -- Playwright replaces both Indeed & ma.indeed when available
    scrapers = [
        ("LinkedIn",      scrape_linkedin),
        ("Rekrute",       scrape_rekrute),
        ("Emploi.ma",     scrape_emploima),
        ("Anapec",        scrape_anapec),
        ("MarocAnnonces", scrape_marocannonces),
    ]
    if _PLAYWRIGHT_OK:
        scrapers.append(("Indeed/PW", scrape_indeed_playwright))
        scrapers.append(("Glassdoor", scrape_glassdoor))
        sources_label = (
            "LinkedIn, Rekrute, Emploi.ma, Anapec, MarocAnnonces, "
            "Indeed+ma.indeed, Glassdoor (Playwright)"
        )
    else:
        scrapers += [
            ("ma.indeed", scrape_ma_indeed),
            ("Indeed",    scrape_indeed),
        ]
        sources_label = (
            "LinkedIn, ma.indeed, Rekrute, Emploi.ma, Anapec, MarocAnnonces, Indeed "
            "(requests -- Indeed/Glassdoor may 403)"
        )
        print("[WARN] playwright not installed; Indeed/Glassdoor scrapers will likely be blocked.")
        print("       Fix: pip install playwright && playwright install chromium")

    print("=" * 60)
    print("  JOB SCRAPING AGENT")
    print("=" * 60)
    print(f"  Sources  : {sources_label}")
    print(f"  Cities   : {', '.join(c for c, _ in locations)}")
    print(f"  Titles   : {len(args.titles)} titles")
    print(f"  Days     : {args.days}")
    print(f"  Pages    : {args.pages} per source per city/title")
    total_combos = len(locations) * len(args.titles) * len(scrapers)
    print(f"  Searches : {len(locations)} cities x {len(args.titles)} titles x {len(scrapers)} sources = {total_combos}")
    print("=" * 60)

    session = requests.Session()
    scraped_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    seen_urls: set[str] = set()
    all_jobs:  list[dict] = []
    source_totals: dict[str, int] = {}

    def _add_jobs(new_jobs: list[dict], city_label: str, title: str) -> int:
        if not new_jobs:
            return 0
        for job in new_jobs:
            src = job.get("source", "Unknown")
            source_totals[src] = source_totals.get(src, 0) + 1
        added = 0
        for job in new_jobs:
            url = job.get("url", "")
            if url and url != "N/A" and url in seen_urls:
                continue
            if url and url != "N/A":
                seen_urls.add(url)
            job["search_city"] = city_label
            job["query"] = title
            all_jobs.append(job)
            added += 1
        return added

    for city_label, full_location in locations:
        print(f"\n{'*'*60}")
        print(f"*  CITY: {city_label}  ({full_location})")
        print(f"{'*'*60}")

        for title in args.titles:
            print(f"\n{'#'*60}")
            print(f"#  [{city_label}]  Searching: {title}")
            print(f"{'#'*60}")

            total_added = 0
            for src_name, scraper_fn in scrapers:
                try:
                    jobs_found = scraper_fn(title, full_location, args.days, args.pages, session)
                    added = _add_jobs(jobs_found, city_label, title)
                    total_added += added
                except Exception as exc:
                    print(f"  [ERROR] {src_name} scraper crashed: {exc}")

            print(f"  [Dedup] {total_added} new unique jobs added for '{title}' in {city_label}")

    if not all_jobs:
        print("\n[WARN] No jobs collected. Check network or try different parameters.")
        return

    print(f"\n{'='*60}")
    print(f"[Email] Visiting {len(all_jobs)} unique job pages to find emails...")
    print(f"{'='*60}")

    for i, job in enumerate(all_jobs, start=1):
        label = f"{job.get('title','?')} @ {job.get('company','?')}"[:60]
        city_tag = job.get("search_city", "")
        print(f"  [{i:>4}/{len(all_jobs)}] [{city_tag}] {label}")
        job["emails"] = get_emails_for_job(job.get("url", "N/A"), session)
        job["scraped_at"] = scraped_at
        random_delay(0.5, 1.5)

    save_csv(all_jobs)
    save_excel(all_jobs)

    with_email = sum(1 for j in all_jobs if j["emails"] != "Not found")

    print(f"\n{'='*60}")
    print("  DONE")
    print(f"{'='*60}")
    print(f"  Cities        : {', '.join(c for c, _ in locations)}")
    print(f"  Titles        : {len(args.titles)}")
    print(f"  Total unique  : {len(all_jobs)}")
    print(f"  With emails   : {with_email}")
    print(f"  --- by source ---")
    for src, n in source_totals.items():
        print(f"    {src:<20}: {n} raw  ({sum(1 for j in all_jobs if j.get('source')==src)} unique)")
    print(f"  --- by city ---")
    for city_label, _ in locations:
        n = sum(1 for j in all_jobs if j.get("search_city") == city_label)
        print(f"    {city_label:<20}: {n} jobs")
    print(f"  Outputs       : job_results.csv  |  job_results.xlsx")
    print("=" * 60)


if __name__ == "__main__":
    main()
