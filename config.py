"""Configuration for the contractor scraper."""
import csv
import os
from typing import Dict, List

HERE = os.path.dirname(os.path.abspath(__file__))

# ---- Target counts per TLC -----------------------------------------------
# Every contractor MUST have an email. The scraper walks EVERY service
# under each TLC and keeps every email-verified contractor it finds (with
# in-TLC dedup). MIN_PER_TLC is only a soft floor used to warn when a TLC
# ends up sparse — there is no upper cap.
MIN_PER_TLC = 8

# ---- Search behaviour ----------------------------------------------------
# How many Google Maps listings to inspect per single service search.
# Most listings won't yield an email, so keep this generous.
MAX_LISTINGS_PER_SEARCH = 35

# Random delay between Google Maps searches (seconds, min/max).
DELAY_BETWEEN_SEARCHES = (3, 6)

# Per-request timeout when scraping a contractor's website for an email.
WEBSITE_FETCH_TIMEOUT = 8

# Run Chromium headless. Set False (or pass --no-headless) to watch.
HEADLESS = True

# ---- Output --------------------------------------------------------------
# One CSV + XLSX per city per run, e.g.
# contractors_Houston_TX_20260608_124530.csv
OUTPUT_PREFIX = "contractors"
CITIES_FILE = "cities.txt"
SERVICES_FILE = "services.csv"
ERROR_LOG = "scraper_errors.log"


def city_to_filename(city: str) -> str:
    """'Houston TX' -> 'Houston_TX' (safe for filenames)."""
    safe = "".join(c if c.isalnum() or c in " _-" else "_" for c in city)
    return "_".join(safe.split())


def output_csv_for(city: str, run_ts: str) -> str:
    return f"{OUTPUT_PREFIX}_{city_to_filename(city)}_{run_ts}.csv"


def output_xlsx_for(city: str, run_ts: str) -> str:
    return f"{OUTPUT_PREFIX}_{city_to_filename(city)}_{run_ts}.xlsx"

# ---- Service list --------------------------------------------------------
def load_services(path: str = None) -> List[Dict[str, str]]:
    """Read services.csv -> list of {tlc_slug, service_slug, service_name}."""
    path = path or os.path.join(HERE, SERVICES_FILE)
    rows: List[Dict[str, str]] = []
    with open(path, "r", encoding="utf-8") as fh:
        reader = csv.DictReader(fh)
        for row in reader:
            rows.append(
                {
                    "tlc_slug": row["tlc_slug"].strip(),
                    "service_slug": row["service_slug"].strip(),
                    "service_name": row["service_name"].strip(),
                }
            )
    return rows


def group_by_tlc(services: List[Dict[str, str]]) -> Dict[str, List[Dict[str, str]]]:
    """Group services by tlc_slug, preserving the order they appear in the CSV."""
    grouped: Dict[str, List[Dict[str, str]]] = {}
    for s in services:
        grouped.setdefault(s["tlc_slug"], []).append(s)
    return grouped


def slug_to_name(slug: str) -> str:
    """Convert 'heating-cooling' -> 'Heating Cooling'."""
    return " ".join(word.capitalize() for word in slug.split("-"))
