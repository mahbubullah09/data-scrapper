"""Extract emails from contractor websites.

Strategy:
1. Try homepage and several common contact-page paths.
2. Prefer mailto: links (most reliable).
3. Fall back to a regex over the raw HTML.
4. De-obfuscate the common "name [at] domain [dot] com" pattern.
5. Filter junk (image filenames, noreply@, @example.com, etc.).
"""
import logging
import re
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup

from config import WEBSITE_FETCH_TIMEOUT

EMAIL_REGEX = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")

# Match "name [at] domain [dot] com" style obfuscation
OBFUSCATED_REGEX = re.compile(
    r"([a-zA-Z0-9._%+\-]+)\s*(?:\[at\]|\(at\)|\s+at\s+)\s*"
    r"([a-zA-Z0-9.\-]+)\s*(?:\[dot\]|\(dot\)|\s+dot\s+)\s*([a-zA-Z]{2,})",
    re.IGNORECASE,
)

JUNK_SUBSTRINGS = [
    "noreply",
    "no-reply",
    "donotreply",
    "do-not-reply",
    "@example.com",
    "@example.org",
    "@example.net",
    "@w3.org",
    "@sentry.io",
    "@sentry-",
    "wixpress.com",
    "godaddy.com",
    "@domain.com",
    "@email.com",
    "@yourdomain",
    "@sample.com",
    "@test.com",
    "@yourcompany",
    "@company.com",
    "yoursite.com",
    "sentry.wixpress",
]

# Strip emails that look like an image/asset filename rather than an address
JUNK_TAIL_EXTS = (
    ".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".bmp", ".ico",
    ".css", ".js", ".woff", ".woff2", ".ttf", ".otf",
)

CONTACT_PATHS = [
    "/contact",
    "/contact-us",
    "/contactus",
    "/contact.html",
    "/contact.php",
    "/about",
    "/about-us",
    "/get-in-touch",
    "/get-a-quote",
]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}


def _is_junk(email: str) -> bool:
    e = email.lower().strip()
    if not e or "@" not in e:
        return True
    if any(j in e for j in JUNK_SUBSTRINGS):
        return True
    if e.endswith(JUNK_TAIL_EXTS):
        return True
    if len(e) > 80:
        return True
    if e.count("@") != 1:
        return True
    local, _, domain = e.partition("@")
    if not local or not domain or "." not in domain:
        return True
    # Strip emails that are clearly auto-generated tracking IDs
    if len(local) > 40:
        return True
    return False


def _fetch(url: str) -> str:
    try:
        resp = requests.get(
            url,
            timeout=WEBSITE_FETCH_TIMEOUT,
            headers=HEADERS,
            allow_redirects=True,
            verify=True,
        )
        if resp.status_code == 200 and resp.text:
            return resp.text
    except requests.exceptions.SSLError:
        # Retry once without verifying — some small contractor sites have
        # broken / self-signed certs but still serve a real contact page.
        try:
            resp = requests.get(
                url,
                timeout=WEBSITE_FETCH_TIMEOUT,
                headers=HEADERS,
                allow_redirects=True,
                verify=False,
            )
            if resp.status_code == 200 and resp.text:
                return resp.text
        except Exception as exc:
            logging.debug("fetch (no-verify) failed for %s: %s", url, exc)
    except Exception as exc:
        logging.debug("fetch failed for %s: %s", url, exc)
    return ""


def _extract_from_html(html: str) -> str:
    if not html:
        return ""

    # 1. mailto: links — most reliable
    soup = BeautifulSoup(html, "html.parser")
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if href.lower().startswith("mailto:"):
            candidate = href.split(":", 1)[1].split("?")[0].strip()
            # mailto: can be URL-encoded
            candidate = candidate.replace("%40", "@")
            if candidate and not _is_junk(candidate):
                return candidate

    # 2. Raw regex over the HTML (catches embedded text + JSON-LD blobs)
    for match in EMAIL_REGEX.findall(html):
        if not _is_junk(match):
            return match

    # 3. De-obfuscated "name [at] domain [dot] com"
    visible_text = soup.get_text(" ", strip=True)
    m = OBFUSCATED_REGEX.search(visible_text)
    if m:
        candidate = f"{m.group(1)}@{m.group(2)}.{m.group(3)}".lower()
        if not _is_junk(candidate):
            return candidate

    return ""


def extract_email(website_url: str) -> str:
    """Return the first plausible email from the homepage or contact pages."""
    if not website_url:
        return ""
    if not website_url.startswith(("http://", "https://")):
        website_url = "https://" + website_url

    parsed = urlparse(website_url)
    if not parsed.netloc:
        return ""
    base = f"{parsed.scheme}://{parsed.netloc}"

    # Try homepage first
    html = _fetch(website_url)
    email = _extract_from_html(html)
    if email:
        return email

    # Then common contact paths
    for path in CONTACT_PATHS:
        candidate_url = urljoin(base, path)
        html = _fetch(candidate_url)
        email = _extract_from_html(html)
        if email:
            return email

    return ""
