"""Main contractor scraper.

Per-TLC strategy:
- For each city x TLC, walk through every service slug under that TLC.
- For each service, search Google Maps (English forced via ?hl=en&gl=us).
- Keep every listing. Listings with no website or no scrapable email are
  still recorded with an empty `email` column so they can be sorted later.
- A live console log prints every keep so you can see progress.

Output: one CSV per city per run with all contractors mixed; the matching
XLSX is rebuilt with two sheets — `with_email` and `no_email` — split by
whether the row has an email.

Required output fields per row:
    company name, phone, full address, email, zip, website (optional)
plus tlc_slug / tlc_name / service_slug / service_name / city / maps URL.
"""
import argparse
import csv
import logging
import os
import random
import re
import sys
import time
from datetime import datetime
from typing import Dict, List, Optional, Set
from urllib.parse import quote_plus

import pandas as pd
from playwright.sync_api import (
    Page,
    Playwright,
    TimeoutError as PlaywrightTimeout,
    sync_playwright,
)

from config import (
    CITIES_FILE,
    DELAY_BETWEEN_SEARCHES,
    ERROR_LOG,
    HEADLESS,
    MAX_LISTINGS_PER_SEARCH,
    MIN_PER_TLC,
    group_by_tlc,
    load_services,
    output_csv_for,
    output_xlsx_for,
    slug_to_name,
)
from email_extractor import extract_email

# Console + file logging. The console formatter is bare so progress lines
# look like the simple status the user expects.
file_handler = logging.FileHandler(ERROR_LOG, encoding="utf-8")
file_handler.setFormatter(
    logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
)
file_handler.setLevel(logging.INFO)

console_handler = logging.StreamHandler(sys.stdout)
console_handler.setFormatter(logging.Formatter("%(message)s"))
console_handler.setLevel(logging.INFO)

root_logger = logging.getLogger()
root_logger.setLevel(logging.INFO)
root_logger.addHandler(file_handler)
root_logger.addHandler(console_handler)

log = logging.getLogger("scraper")

OUTPUT_COLUMNS = [
    "tlc_name",
    "business_name",
    "phone",
    "address",
    "zip",
    "email",
    "website",
    "google_maps_url",
]

PHONE_REGEX = re.compile(r"(\+?\d[\d\-\s().]{7,}\d)")
# Prefer "STATE 12345" (e.g. "TX 77035") then fall back to the last 5-digit
# number in the string, since US addresses end with "City, ST ZIP".
ZIP_STATE_REGEX = re.compile(
    r"\b(?:A[KLRZ]|C[AOT]|D[CE]|FL|GA|HI|I[ADLN]|K[SY]|LA|"
    r"M[ADEINOST]|N[CDEHJMVY]|O[HKR]|PA|RI|S[CD]|T[NX]|UT|"
    r"V[AT]|W[AIVY])\s+(\d{5})(?:-\d{4})?\b"
)
ZIP_TRAILING_REGEX = re.compile(r"(\d{5})(?:-\d{4})?\b")


def load_cities(path: str) -> List[str]:
    if not os.path.exists(path):
        log.error("[!] cities file not found: %s", path)
        return []
    with open(path, "r", encoding="utf-8") as fh:
        return [line.strip() for line in fh if line.strip() and not line.startswith("#")]


def sleep_between():
    lo, hi = DELAY_BETWEEN_SEARCHES
    time.sleep(random.uniform(lo, hi))


def extract_zip(address: str) -> str:
    """Pull the US ZIP code from an address.

    Tries 'STATE 12345' first (most reliable), then falls back to the LAST
    5-digit number in the string so we don't accidentally pick the street
    number (e.g. '11415 Chimney Rock Rd, Houston, TX 77035' -> '77035').
    """
    if not address:
        return ""
    m = ZIP_STATE_REGEX.search(address)
    if m:
        return m.group(1)
    matches = ZIP_TRAILING_REGEX.findall(address)
    return matches[-1] if matches else ""


def looks_like_captcha(page: Page) -> bool:
    try:
        content = page.content().lower()
    except Exception:
        return False
    markers = [
        "our systems have detected unusual traffic",
        "before you continue to google",
        "recaptcha",
        "/sorry/index",
    ]
    return any(m in content for m in markers)


def accept_consent(page: Page) -> None:
    for selector in [
        'button:has-text("Accept all")',
        'button:has-text("I agree")',
        'button[aria-label*="Accept"]',
        'form[action*="consent"] button',
    ]:
        try:
            btn = page.locator(selector).first
            if btn and btn.is_visible(timeout=1500):
                btn.click(timeout=2000)
                page.wait_for_timeout(800)
                return
        except Exception:
            continue


def scroll_results_panel(page: Page, target_count: int) -> None:
    panel = None
    for sel in ['div[role="feed"]', 'div[aria-label*="Results for"]']:
        try:
            loc = page.locator(sel).first
            if loc and loc.count() > 0:
                panel = loc
                break
        except Exception:
            continue

    last_count = 0
    stagnant = 0
    for _ in range(15):
        try:
            count = page.locator('a.hfpxzc').count()
        except Exception:
            count = 0
        if count >= target_count:
            return
        if count == last_count:
            stagnant += 1
        else:
            stagnant = 0
            last_count = count
        if stagnant >= 3:
            return

        try:
            if panel:
                panel.evaluate("(el) => { el.scrollTop = el.scrollHeight; }")
            else:
                page.mouse.wheel(0, 2000)
        except Exception:
            pass
        page.wait_for_timeout(1200)


def extract_listing(page: Page) -> Optional[Dict[str, str]]:
    record: Dict[str, str] = {
        "business_name": "",
        "phone": "",
        "address": "",
        "website": "",
        "google_maps_url": "",
    }

    for sel in ['h1.DUwDvf', 'h1[class*="DUwDvf"]', 'div[role="main"] h1']:
        try:
            loc = page.locator(sel).first
            if loc and loc.count() > 0:
                txt = loc.inner_text(timeout=2000).strip()
                if txt:
                    record["business_name"] = txt
                    break
        except Exception:
            continue
    if not record["business_name"]:
        return None

    try:
        addr = page.locator('button[data-item-id="address"]').first
        if addr and addr.count() > 0:
            record["address"] = addr.inner_text(timeout=2000).strip().replace("\n", " ")
    except Exception:
        pass

    try:
        phone_btn = page.locator('button[data-item-id^="phone:tel:"]').first
        if phone_btn and phone_btn.count() > 0:
            aria = phone_btn.get_attribute("aria-label") or ""
            txt = phone_btn.inner_text(timeout=2000).strip().replace("\n", " ")
            phone_source = aria if aria else txt
            m = PHONE_REGEX.search(phone_source)
            if m:
                record["phone"] = m.group(1).strip()
            elif txt:
                record["phone"] = txt
    except Exception:
        pass

    try:
        site = page.locator('a[data-item-id="authority"]').first
        if site and site.count() > 0:
            href = site.get_attribute("href")
            if href:
                record["website"] = href
    except Exception:
        pass

    try:
        record["google_maps_url"] = page.url
    except Exception:
        pass

    return record


def maps_url(query: str, city: str) -> str:
    # hl=en + gl=us forces English UI + US locale even when running from
    # a non-US IP (otherwise Google Maps localises to Bengali / etc).
    q = quote_plus(f"{query} {city}")
    return f"https://www.google.com/maps/search/{q}?hl=en&gl=us"


def search_one(
    page: Page,
    query: str,
    city: str,
    max_results: int,
) -> List[Dict[str, str]]:
    url = maps_url(query, city)
    try:
        page.goto(url, timeout=45000, wait_until="domcontentloaded")
    except PlaywrightTimeout:
        log.warning("    [timeout loading %s]", url)
        return []

    accept_consent(page)

    if looks_like_captcha(page):
        log.warning("    [!] Google captcha detected. Pausing 60s then retrying once.")
        time.sleep(60)
        try:
            page.goto(url, timeout=45000, wait_until="domcontentloaded")
            accept_consent(page)
        except Exception:
            return []
        if looks_like_captcha(page):
            log.error("    [!] Captcha persisted. Skipping this search.")
            return []

    try:
        page.wait_for_selector('a.hfpxzc, div[role="feed"]', timeout=15000)
    except PlaywrightTimeout:
        single = extract_listing(page)
        return [single] if single else []

    scroll_results_panel(page, max_results)

    results: List[Dict[str, str]] = []
    cards = page.locator('a.hfpxzc')
    try:
        total = cards.count()
    except Exception:
        total = 0

    seen_in_this_search: Set[str] = set()
    for i in range(min(total, max_results * 2)):
        if len(results) >= max_results:
            break
        try:
            card = cards.nth(i)
            card.scroll_into_view_if_needed(timeout=2000)
            card.click(timeout=4000)
            page.wait_for_selector('h1.DUwDvf, h1[class*="DUwDvf"]', timeout=8000)
            page.wait_for_timeout(450)
            record = extract_listing(page)
            if not record or not record["business_name"]:
                continue
            key = record["business_name"].lower()
            if key in seen_in_this_search:
                continue
            seen_in_this_search.add(key)
            results.append(record)
        except Exception as exc:
            logging.getLogger().debug("listing %s failed: %s", i, exc)
            continue

    return results


def dedup_keys(record: Dict[str, str]) -> List[str]:
    """Return one or more keys that should all flag this record as a duplicate.

    Any prior record sharing ANY of these keys is treated as the same business.
    Covers cases where Google Maps surfaces the same biz under slightly
    different names across services (phone or website still match).
    """
    keys: List[str] = []
    name = (record.get("business_name") or "").strip().lower()
    if name:
        keys.append(f"n:{name}")

    phone_digits = re.sub(r"\D", "", record.get("phone") or "")
    if len(phone_digits) >= 10:
        keys.append(f"p:{phone_digits[-10:]}")

    website = (record.get("website") or "").lower()
    if website:
        # Strip protocol + leading www. + trailing path -> bare domain
        host = re.sub(r"^https?://", "", website)
        host = re.sub(r"^www\.", "", host)
        host = host.split("/", 1)[0]
        if host:
            keys.append(f"w:{host}")

    return keys


def scrape_tlc_for_city(
    page: Page,
    tlc_slug: str,
    services: List[Dict[str, str]],
    city: str,
    csv_path: str,
) -> List[Dict[str, str]]:
    """Walk EVERY service under this TLC and keep every email-verified contractor.

    No upper cap — dedupe in-TLC so the same biz isn't kept twice across
    overlapping service searches.
    """
    tlc_name = slug_to_name(tlc_slug)
    collected: List[Dict[str, str]] = []
    seen: Set[str] = set()

    log.info("")
    log.info("==> [%s] TLC: %s  (services: %d)", city, tlc_name, len(services))

    for service in services:
        query = service["service_name"]
        log.info("  - search: %r", query)

        try:
            listings = search_one(page, query, city, MAX_LISTINGS_PER_SEARCH)
        except Exception as exc:
            log.error("    [search failed: %s]", exc)
            sleep_between()
            continue

        log.info("    found %d listings on Maps", len(listings))

        for listing in listings:
            keys = dedup_keys(listing)
            if any(k in seen for k in keys):
                continue

            name = listing.get("business_name", "")
            website = listing.get("website", "")

            email = ""
            if website:
                try:
                    email = extract_email(website)
                except Exception as exc:
                    logging.getLogger().debug("email extract failed for %s: %s", website, exc)
                    email = ""

            listing["email"] = email
            listing["zip"] = extract_zip(listing.get("address", ""))
            listing["tlc_slug"] = tlc_slug
            listing["tlc_name"] = tlc_name
            listing["service_slug"] = service["service_slug"]
            listing["service_name"] = service["service_name"]
            listing["city"] = city
            listing["scraped_at"] = datetime.now().isoformat(timespec="seconds")
            collected.append(listing)
            seen.update(keys)
            flush_row(listing, csv_path)

            if email:
                log.info(
                    "    KEEP [%d]: %s | %s | %s  -> with_email",
                    len(collected),
                    name,
                    listing.get("phone", ""),
                    email,
                )
            else:
                reason = "no website" if not website else "no email on site"
                log.info(
                    "    KEEP [%d]: %s | %s | (%s)  -> no_email",
                    len(collected),
                    name,
                    listing.get("phone", ""),
                    reason,
                )

        sleep_between()

    email_count = sum(1 for r in collected if r.get("email"))
    if email_count < MIN_PER_TLC:
        log.warning(
            "  [!] %s/%s only produced %d contractors with emails (soft floor %d).",
            city, tlc_name, email_count, MIN_PER_TLC,
        )

    return collected


def flush_row(row: Dict[str, str], csv_path: str) -> None:
    """Append a single contractor to its city CSV (live progress)."""
    write_header = not os.path.exists(csv_path)
    with open(csv_path, "a", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(
            fh, fieldnames=OUTPUT_COLUMNS, quoting=csv.QUOTE_MINIMAL
        )
        if write_header:
            writer.writeheader()
        writer.writerow({k: row.get(k, "") for k in OUTPUT_COLUMNS})


def rebuild_xlsx_from_csv(csv_path: str, xlsx_path: str) -> None:
    """Rebuild the Excel file from the live city CSV.

    Splits rows into two sheets by whether `email` is populated:
    `with_email` and `no_email`. Both sheets share the same columns so
    they can be merged back in Excel if needed.
    """
    if not os.path.exists(csv_path):
        return
    try:
        df = pd.read_csv(csv_path, dtype=str).fillna("")
        has_email = df["email"].str.strip() != "" if "email" in df.columns else False
        with_email = df[has_email]
        no_email = df[~has_email]
        with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
            with_email.to_excel(writer, sheet_name="with_email", index=False)
            no_email.to_excel(writer, sheet_name="no_email", index=False)
    except Exception as exc:
        logging.getLogger().warning("xlsx rebuild failed: %s", exc)


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Scrape Google Maps for local contractors.")
    p.add_argument(
        "--tlc",
        help="Only scrape one TLC (slug, e.g. 'roofing').",
        default=None,
    )
    p.add_argument(
        "--city",
        help="Only scrape one city (must match a line in cities.txt).",
        default=None,
    )
    p.add_argument(
        "--no-headless",
        action="store_true",
        help="Show the browser window.",
    )
    return p.parse_args()


def main() -> int:
    args = parse_args()

    cities = load_cities(CITIES_FILE)
    if not cities:
        log.error("[!] No cities found. Add one city per line to %s.", CITIES_FILE)
        return 1

    if args.city:
        if args.city not in cities:
            log.error("[!] City '%s' not in %s.", args.city, CITIES_FILE)
            return 1
        cities = [args.city]

    services = load_services()
    grouped = group_by_tlc(services)
    tlc_slugs = list(grouped.keys())

    if args.tlc:
        if args.tlc not in grouped:
            log.error("[!] Unknown TLC slug '%s'. Valid slugs:", args.tlc)
            for s in tlc_slugs:
                log.error("    %s", s)
            return 1
        tlc_slugs = [args.tlc]

    headless = HEADLESS and not args.no_headless

    log.info("Cities : %s", ", ".join(cities))
    log.info("TLCs   : %d", len(tlc_slugs))
    log.info("Mode   : walk every service per TLC, keep every email-verified contractor")
    log.info("Headless: %s", headless)

    with sync_playwright() as pw:  # type: Playwright
        browser = pw.chromium.launch(headless=headless)
        context = browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1400, "height": 900},
            locale="en-US",
            extra_http_headers={"Accept-Language": "en-US,en;q=0.9"},
        )
        page = context.new_page()

        run_ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        log.info("Run timestamp: %s (separate files per run)", run_ts)

        try:
            for city in cities:
                csv_path = output_csv_for(city, run_ts)
                xlsx_path = output_xlsx_for(city, run_ts)
                log.info("Output file for %s: %s", city, csv_path)

                for tlc_slug in tlc_slugs:
                    svcs = grouped[tlc_slug]
                    try:
                        records = scrape_tlc_for_city(
                            page, tlc_slug, svcs, city, csv_path
                        )
                    except Exception as exc:
                        log.error(
                            "[!] scrape failed city=%s tlc=%s: %s",
                            city, tlc_slug, exc,
                        )
                        continue

                    # Rows were flushed live per-contractor; just refresh xlsx.
                    rebuild_xlsx_from_csv(csv_path, xlsx_path)

                    with_email_n = sum(1 for r in records if r.get("email"))
                    no_email_n = len(records) - with_email_n
                    log.info(
                        "<== [%s] %s — saved %d contractors (%d with email, "
                        "%d without). CSV + XLSX updated -> %s",
                        city, slug_to_name(tlc_slug),
                        len(records), with_email_n, no_email_n, csv_path,
                    )
        finally:
            try:
                context.close()
            except Exception:
                pass
            try:
                browser.close()
            except Exception:
                pass

    log.info("")
    log.info("Done.")
    for city in cities:
        log.info(
            "  %s -> %s / %s",
            city, output_csv_for(city, run_ts), output_xlsx_for(city, run_ts),
        )
    log.info("  Errors logged to: %s", ERROR_LOG)
    return 0


if __name__ == "__main__":
    sys.exit(main())
