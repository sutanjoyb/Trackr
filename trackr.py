import argparse
import os
import random
import re
import time
from datetime import datetime, timezone
from urllib.parse import quote_plus

import requests
from bs4 import BeautifulSoup
from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook

load_dotenv()

SEARCH_URL = "https://www.linkedin.com/jobs-guest/jobs/api/seeMoreJobPostings/search"
DETAIL_URL = "https://www.linkedin.com/jobs-guest/jobs/api/jobPosting/{job_id}"

DEFAULT_ROLES = [
    "web development",
    "frontend developer",
    "backend developer",
    "full stack developer",
    "python developer",
    "java developer",
    "javascript developer",
    "Machine Learning / Data Science",
    "AI / LLM Application Developer",
    "Data Engineering",
    "DevOps & Cloud Engineering",
    "Software Development Engineer",
    "Cybersecurity / AppSec",
]

SCAM_PATTERNS = [
    r"whatsapp\s*(us|me|only|at|number)",
    r"telegram\s*(us|me|only|channel|@)",
    r"registration\s*fee",
    r"security\s*deposit",
    r"pay\s*to\s*apply",
    r"training\s*fee",
    r"earn\s*\$?\d{3,5}\s*(per\s*day|daily)",
    r"guaranteed\s*income",
    r"no\s*experience.*work\s*1\s*hour",
    r"send\s*resume\s*to\s*[a-z0-9._%+-]+@(gmail|yahoo|hotmail|outlook)\.com",
    r"crypto\s*trading\s*assistant",
    r"wire\s*transfer",
    r"buy\s*equipment\s*yourself",
]

USER_AGENTS = [
    (
        "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    ),
    (
        "Mozilla/5.0 (X11; Fedora; Linux x86_64; rv:133.0) "
        "Gecko/20100101 Firefox/133.0"
    ),
    (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    ),
]

EXCEL_HEADERS = [
    "Role Query",
    "Title",
    "Company",
    "Location",
    "User Experience Input",
    "Applicants",
    "Status",
    "URL",
    "Posted (Hours Ago)",
    "Scraped At (UTC)",
]


def env_bool(name: str, default: bool = False) -> bool:
    val = os.getenv(name, "").strip().lower()
    if not val:
        return default
    return val in {"1", "true", "yes", "on"}


def parse_args():
    parser = argparse.ArgumentParser(
        description="Trackr: Fetch LinkedIn tech jobs and save all results to Excel."
    )
    parser.add_argument(
        "--exp",
        type=str,
        default=os.getenv("USER_EXP", "").strip(),
        help="Experience years label (e.g. '0-2', '1-3'). Prompted if omitted.",
    )
    parser.add_argument(
        "--max-applicants",
        type=int,
        default=int(os.getenv("MAX_APPLICANTS", "15")),
        help="Threshold used only to label Status (default: 15)",
    )
    parser.add_argument(
        "--location",
        type=str,
        default=os.getenv("LOCATION", "").strip(),
        help="Target job location (default: LOCATION in .env)",
    )
    parser.add_argument(
        "--output",
        type=str,
        default=os.getenv("OUTPUT_FILE", "trackr_jobs.xlsx").strip() or "trackr_jobs.xlsx",
        help="Output Excel filename (default: trackr_jobs.xlsx)",
    )
    parser.add_argument(
        "--max-pages",
        type=int,
        default=int(os.getenv("MAX_PAGES", "1")),
        help="Pages per role (10 listings per page, default: 1)",
    )
    parser.add_argument(
        "--batch-size",
        type=int,
        default=int(os.getenv("ROLE_BATCH_SIZE", "0")),
        help="Number of roles to run (0 = all roles, default: ROLE_BATCH_SIZE in .env or 0)",
    )
    parser.add_argument(
        "--detail-delay",
        type=float,
        default=float(os.getenv("DETAIL_DELAY", "0.5")),
        help="Base delay in seconds before detail requests (default: 0.5)",
    )
    parser.add_argument(
        "--role-delay",
        type=float,
        default=float(os.getenv("ROLE_DELAY", "1.5")),
        help="Base delay in seconds between role queries (default: 1.5)",
    )
    parser.add_argument(
        "--skip-details",
        action="store_true",
        default=env_bool("SKIP_DETAILS", False),
        help="Skip detail fetches for maximum speed (Applicants=N/A)",
    )
    return parser.parse_args()


def build_session(ua_index: int = 0) -> requests.Session:
    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": USER_AGENTS[ua_index % len(USER_AGENTS)],
            "Accept-Language": "en-US,en;q=0.9",
            "Referer": "https://www.linkedin.com/jobs/",
        }
    )
    li_at = os.getenv("LINKEDIN_LI_AT", "").strip()
    if li_at and li_at != "paste_your_li_at_cookie_value_here":
        session.cookies.set("li_at", li_at, domain=".linkedin.com")
    return session


def get_with_retry(session: requests.Session, url: str, max_retries: int = 1):
    resp = None
    for attempt in range(max_retries + 1):
        try:
            resp = session.get(url, timeout=15)
        except requests.RequestException:
            resp = None
            if attempt < max_retries:
                time.sleep(2.0 + random.uniform(0.5, 1.5))
                continue
            return None

        if resp.status_code != 429:
            return resp
        if attempt < max_retries:
            wait = 4.0 * (attempt + 1) + random.uniform(0.5, 1.5)
            time.sleep(wait)
    return resp


def parse_hours_ago(time_el):
    if not time_el:
        return None

    text = time_el.get_text(" ", strip=True).lower()
    rel_match = re.search(r"(\d+)\s*(minute|hour|day|week|month)", text)
    rel_hours = None
    if rel_match:
        val, unit = int(rel_match.group(1)), rel_match.group(2)
        multipliers = {
            "minute": 1 / 60,
            "hour": 1,
            "day": 24,
            "week": 24 * 7,
            "month": 24 * 30,
        }
        for key, mult in multipliers.items():
            if key in unit:
                rel_hours = val * mult
                break

    dt_str = time_el.get("datetime")
    if dt_str:
        try:
            posted_dt = datetime.strptime(dt_str.strip()[:10], "%Y-%m-%d").replace(
                tzinfo=timezone.utc
            )
            now = datetime.now(timezone.utc)
            date_hours = (now - posted_dt).total_seconds() / 3600
            if rel_hours is not None and rel_hours < 72:
                return rel_hours
            return max(0.0, date_hours)
        except ValueError:
            pass

    return rel_hours


def parse_applicants(soup: BeautifulSoup):
    el = soup.select_one(".num-applicants__caption") or soup.select_one(
        "figcaption.num-applicants__caption"
    )
    if not el:
        return None

    text = el.get_text(" ", strip=True).lower()
    if "be among the first" in text:
        return 10

    match = re.search(r"(\d+)", text)
    if not match:
        return None

    num = int(match.group(1))
    if "over" in text or "+" in text:
        return num + 1
    return num


def is_scam(title: str, company: str, description: str) -> bool:
    combined = f"{title} {company} {description}".lower()
    if not company or company.strip().lower() in {"confidential", "n/a", "unknown"}:
        return True
    return any(re.search(pattern, combined, re.IGNORECASE) for pattern in SCAM_PATTERNS)


def load_existing_urls(filepath: str) -> set:
    if not os.path.exists(filepath):
        return set()

    wb = load_workbook(filepath)
    try:
        urls = set()
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            headers = [
                str(c).strip() if c is not None else ""
                for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True), [])
            ]
            url_idx = next(
                (headers.index(c) for c in ("URL", "Url", "Link") if c in headers),
                None,
            )
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row:
                    continue
                if url_idx is not None and len(row) > url_idx and row[url_idx]:
                    urls.add(str(row[url_idx]).strip())
                else:
                    for cell in row:
                        if isinstance(cell, str) and "linkedin.com/jobs" in cell:
                            urls.add(cell.strip())
        return urls
    finally:
        wb.close()


def save_to_excel(rows: list, filepath: str):
    if not rows:
        return

    wb = load_workbook(filepath) if os.path.exists(filepath) else Workbook()
    try:
        if "Jobs" in wb.sheetnames:
            ws = wb["Jobs"]
        else:
            ws = wb.active
            ws.title = "Jobs"
            if ws.max_row == 1 and ws["A1"].value is None:
                ws.append(EXCEL_HEADERS)

        for row in rows:
            ws.append(row)

        wb.save(filepath)
    finally:
        wb.close()


def fetch_jobs(
    session: requests.Session,
    keyword: str,
    location: str,
    user_exp: str,
    min_h: float,
    max_h: float,
    max_applicants: int,
    existing_urls: set,
    max_pages: int = 1,
    detail_delay: float = 0.5,
    skip_details: bool = False,
):
    rows = []
    query_kw = keyword.replace("/", " ")

    for page in range(max_pages):
        start = page * 10
        url = (
            f"{SEARCH_URL}?keywords={quote_plus(query_kw)}"
            f"&location={quote_plus(location)}"
            f"&f_TPR=r172800&f_JT=F,I&start={start}"
        )
        resp = get_with_retry(session, url, max_retries=1)
        if resp is None or resp.status_code == 429:
            # One quick fresh-session retry using public guest headers
            fallback_session = requests.Session()
            fallback_session.headers.update(
                {
                    "User-Agent": random.choice(USER_AGENTS),
                    "Accept-Language": "en-US,en;q=0.9",
                    "Referer": "https://www.linkedin.com/jobs/",
                }
            )
            resp = get_with_retry(fallback_session, url, max_retries=0)

        if resp is None or resp.status_code != 200:
            if resp is None or resp.status_code != 429:
                code = resp.status_code if resp is not None else "no-response"
                print(f"[!] Search failed ({code}) for '{keyword}'")
            break

        soup = BeautifulSoup(resp.text, "html.parser")
        cards = soup.select("li")
        if not cards:
            break

        for card in cards:
            link_el = card.select_one("a.base-card__full-link")
            title_el = card.select_one(".base-search-card__title")
            company_el = card.select_one(".base-search-card__subtitle")
            loc_el = card.select_one(".job-search-card__location")
            time_el = card.select_one("time")

            if not link_el or not title_el or not link_el.get("href"):
                continue

            job_url = link_el["href"].split("?")[0].strip()
            if job_url in existing_urls:
                continue

            title = title_el.get_text(strip=True)
            company = company_el.get_text(strip=True) if company_el else "Unknown"
            job_loc = loc_el.get_text(strip=True) if loc_el else location
            now_utc = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M")

            hours_ago = parse_hours_ago(time_el)
            posted_val = round(hours_ago, 1) if hours_ago is not None else "N/A"

            applicants_label = "N/A"
            description = ""
            status = "OK"

            id_match = re.search(r"-(\d+)(?:/|$)", job_url) or re.search(
                r"/view/(\d+)", job_url
            )
            job_id = id_match.group(1) if id_match else None

            if not skip_details and job_id:
                time.sleep(random.uniform(detail_delay * 0.6, detail_delay * 1.4))
                detail_resp = get_with_retry(
                    session, DETAIL_URL.format(job_id=job_id), max_retries=0
                )
                if detail_resp is not None and detail_resp.status_code == 200:
                    d_soup = BeautifulSoup(detail_resp.text, "html.parser")
                    applicants = parse_applicants(d_soup)
                    if applicants is not None:
                        applicants_label = applicants
                        if applicants >= max_applicants:
                            status = f"High Applicants (>={max_applicants})"

                    desc_el = d_soup.select_one(".description__text") or d_soup.select_one(
                        ".show-more-less-html__markup"
                    )
                    description = desc_el.get_text(" ", strip=True) if desc_el else ""
                elif detail_resp is not None and detail_resp.status_code == 429:
                    status = "Detail Rate-Limited"
                else:
                    code = (
                        detail_resp.status_code
                        if detail_resp is not None
                        else "no-response"
                    )
                    status = f"Detail HTTP {code}"

            if is_scam(title, company, description):
                status = "Possible Scam"
            elif hours_ago is not None and not (min_h <= hours_ago <= max_h):
                status = f"Age {posted_val}h"

            existing_urls.add(job_url)
            rows.append(
                [
                    keyword,
                    title,
                    company,
                    job_loc,
                    user_exp,
                    applicants_label,
                    status,
                    job_url,
                    posted_val,
                    now_utc,
                ]
            )
            print(
                f"[+] Added [{keyword}]: {title} @ {company} "
                f"({applicants_label} applicants, ~{posted_val}h ago, {status})"
            )

        if page < max_pages - 1:
            time.sleep(random.uniform(1.0, 2.0))

    return rows


def main():
    args = parse_args()

    keywords_raw = os.getenv("KEYWORDS", "").strip()
    keywords = (
        [k.strip() for k in keywords_raw.split(",") if k.strip()]
        if keywords_raw
        else DEFAULT_ROLES
    )

    location = args.location or input("Enter location (e.g. India, Remote): ").strip()
    user_exp = args.exp or input("Enter experience years (e.g. 0-2, 1-3, 3-5): ").strip()
    min_h = float(os.getenv("MIN_HOURS_AGO", "0"))
    max_h = float(os.getenv("MAX_HOURS_AGO", "48"))
    batch_size = args.batch_size
    output_file = args.output

    session = build_session()
    existing_urls = load_existing_urls(output_file)
    total_added = 0

    roles_to_run = keywords[:batch_size] if batch_size > 0 else keywords
    print(
        f"Running Trackr ({len(roles_to_run)}/{len(keywords)} roles) | "
        f"Location: {location} | Exp: {user_exp} | {min_h}-{max_h}h | "
        f"Output: {output_file}"
    )

    try:
        for idx, kw in enumerate(roles_to_run):
            if idx > 0:
                session = build_session(idx)
                time.sleep(random.uniform(args.role_delay, args.role_delay * 1.5))
            print(f"\n[*] Searching: {kw}")
            new_rows = fetch_jobs(
                session,
                kw,
                location,
                user_exp,
                min_h,
                max_h,
                args.max_applicants,
                existing_urls,
                max_pages=args.max_pages,
                detail_delay=args.detail_delay,
                skip_details=args.skip_details,
            )
            if new_rows:
                save_to_excel(new_rows, output_file)
                total_added += len(new_rows)
                print(f"[✓] Saved {len(new_rows)} row(s) to {output_file}")
    except KeyboardInterrupt:
        print("\n[!] Stopped early by user. All previously saved rows are preserved.")

    print(f"\nDone! Added {total_added} job(s) to {output_file}.")


if __name__ == "__main__":
    main()