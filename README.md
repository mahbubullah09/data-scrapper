# Contractor Scraper

Free, no-API-key scraper that pulls **email-verified** contractor leads from Google Maps for **31 TLCs** (top-level categories) across any cities you choose. Within each TLC the scraper walks through its service slugs (see `services.csv`) until it gathers 6–10 contractors who all have a working email.

Results land in `contractors_output.xlsx` (and a `.csv` backup).

## What it does

- Drives a real Chromium browser via Playwright — no Google Maps API key required.
- Forces English results (`?hl=en&gl=us`) so you don't get localized output.
- For each **city × TLC**, walks the TLC's service queries (e.g. `roofing` → `Roof Repair`, `Roof Replacement`, …).
- Visits each contractor's website + `/contact`, `/contact-us`, `/about` pages and extracts an email.
- **Skips any contractor without an email** and moves on to the next listing.
- Stops a TLC once **MAX_PER_TLC (10)** email-bearing contractors are collected; aims for **TARGET (8)**, never returns fewer than **MIN (6)** unless every service is exhausted.
- Extracts a separate **ZIP code** column from the address.
- Logs every keep/skip live to the terminal so you can see progress.
- Appends to Excel + CSV so you can resume across multiple runs.

## Output columns

| Column | Notes |
|---|---|
| `tlc_slug` / `tlc_name` | The 31-category bucket |
| `service_slug` / `service_name` | Which service query surfaced this contractor |
| `city` | From `cities.txt` |
| `business_name` | Company name |
| `phone` | Cleaned phone |
| `address` | Full address from Google Maps |
| `zip` | 5-digit ZIP, pulled from the address |
| `email` | **Mandatory** — rows without email are never written |
| `website` | Optional (will always be present since email comes from it) |
| `google_maps_url` | Direct link to the listing |
| `scraped_at` | Timestamp |

## Install

### Windows

```powershell
cd contractor_scraper
python -m pip install -r requirements.txt
python -m playwright install chromium
```

### macOS / Linux

```bash
cd contractor_scraper
python3 -m pip install -r requirements.txt
python3 -m playwright install chromium
```

## Configure cities

Edit `cities.txt`, one per line, format `City ST`:

```
Houston TX
Dallas TX
```

## Run

Every TLC in every city:

```bash
python scraper.py
```

Only one TLC (use slug from `services.csv`):

```bash
python scraper.py --tlc roofing
```

Only one city (must match `cities.txt` exactly):

```bash
python scraper.py --city "Houston TX"
```

Watch the browser run live (debugging):

```bash
python scraper.py --no-headless
```

## Tuning (config.py)

| Setting | Default | Purpose |
|---|---|---|
| `MIN_PER_TLC` | 6 | Floor — log a warning if we end up below this |
| `TARGET_PER_TLC` | 8 | Soft target — stop walking more services once reached |
| `MAX_PER_TLC` | 10 | Hard cap per TLC |
| `MAX_LISTINGS_PER_SEARCH` | 25 | How many Maps listings to inspect per service query |
| `DELAY_BETWEEN_SEARCHES` | (3, 6) | Random seconds between searches |
| `WEBSITE_FETCH_TIMEOUT` | 8 | Timeout per website page when extracting email |
| `HEADLESS` | True | Set False to watch the browser |

## Estimated time

Email extraction adds latency — figure **~3–6 minutes per TLC per city** for a clean run with email checks. Houston × 31 TLCs ≈ 1.5–3 hours. Run overnight, or with `--tlc` to do one bucket at a time.

## Troubleshooting

- **Results came back in Bengali / other language** — fixed by the `?hl=en&gl=us` URL params and `Accept-Language: en-US` header. If you still see localized results, your IP region may be very strongly localized; consider a US VPN.
- **A TLC ends with <6 contractors** — that TLC's local supply was thin. Warning is logged. Re-run with `--tlc <slug>` later, or raise `MAX_LISTINGS_PER_SEARCH`.
- **Google captcha / sorry page** — script pauses 60s, retries once, then moves on. If it happens often, raise `DELAY_BETWEEN_SEARCHES`.
- **No emails found for a website** — many small contractors only use a contact form, not a `mailto:`. The scraper skips them and tries the next listing.
