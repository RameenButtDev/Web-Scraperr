# ── UTF-8 fix for Windows console (must be first) ─────────────────────────────
import sys
import io
if sys.platform == "win32":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")
# ─────────────────────────────────────────────────────────────────────────────

"""
╔══════════════════════════════════════════════════════════════════════════════╗
║        UNIVERSAL BUSINESS CONTACT SCRAPER  v4.0  (Python 3.8+)             ║
║  Extracts : Name · Phone · Email · Address · City · ZIP · Website · Rating  ║
║  Output   : CSV  |  JSON  |  Excel (.xlsx)                                  ║
║  Engine   : requests+BS4  →  Selenium fallback (JS rendering)               ║
╚══════════════════════════════════════════════════════════════════════════════╝

SETUP
─────
    pip install -r requirements.txt

QUICK START
───────────
    # Scrape a DIRECTORY / listing page (many businesses per page)
    python business_scraper.py \\
        --url "https://www.yellowpages.com/search?search_terms=plumbers&geo_location_terms=Chicago" \\
        --pages 3 --profile yellowpages

    # Scrape a SINGLE business website (hotel, restaurant, clinic …)
    python business_scraper.py \\
        --url "https://www.twins-hotel.de" \\
        --profile single --js always

    # Generic directory, JS-heavy, visible browser, Excel only
    python business_scraper.py \\
        --url "https://example-directory.com/listings" \\
        --pages 5 --js always --no-headless --format xlsx

FLAGS
─────
    --url           Target URL (required)
    --pages N       Max pages to paginate  [default: 5]
    --profile       yellowpages | yelp | generic | single  [default: generic]
    --format        csv | json | xlsx | all  [default: all]
    --js            auto | always | never  [default: auto]
    --delay N       Seconds between pages  [default: 1.5]
    --concurrency N Parallel page workers  [default: 1]
    --no-headless   Show the browser window
    --output DIR    Output folder  [default: output]
    --loglevel      DEBUG | INFO | WARNING  [default: INFO]
"""

# ── stdlib ────────────────────────────────────────────────────────────────────
import argparse
import csv
import json
import logging
import os
import random
import re
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import asdict, dataclass, field, fields
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from urllib.parse import urljoin, urlparse

# ── third-party ───────────────────────────────────────────────────────────────
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


# ═══════════════════════════════════════════════════════════════════════════════
# LOGGING  — structured, coloured console + persistent file
# ═══════════════════════════════════════════════════════════════════════════════
class _ColourFormatter(logging.Formatter):
    """Minimal ANSI colour for console output (Windows 10+ / any *nix)."""
    _RESET  = "\x1b[0m"
    _LEVELS = {
        logging.DEBUG:    "\x1b[36m",   # cyan
        logging.INFO:     "\x1b[32m",   # green
        logging.WARNING:  "\x1b[33m",   # yellow
        logging.ERROR:    "\x1b[31m",   # red
        logging.CRITICAL: "\x1b[35m",   # magenta
    }

    def format(self, record: logging.LogRecord) -> str:
        colour = self._LEVELS.get(record.levelno, self._RESET)
        msg    = super().format(record)
        return f"{colour}{msg}{self._RESET}"


def _build_logger(level: str = "INFO") -> logging.Logger:
    numeric = getattr(logging, level.upper(), logging.INFO)
    logger  = logging.getLogger("scraper")
    logger.setLevel(numeric)

    if not logger.handlers:
        fmt = logging.Formatter(
            "%(asctime)s  %(levelname)-8s  %(message)s", datefmt="%H:%M:%S"
        )
        # Console — enable ANSI colours on Windows
        os.system("")   # activates VT100 on Windows 10+
        ch = logging.StreamHandler(sys.stdout)
        ch.setFormatter(_ColourFormatter(
            "%(asctime)s  %(levelname)-8s  %(message)s", datefmt="%H:%M:%S"
        ))
        ch.setLevel(numeric)

        # File — always at DEBUG so nothing is lost
        fh = logging.FileHandler("scraper.log", encoding="utf-8")
        fh.setFormatter(fmt)
        fh.setLevel(logging.DEBUG)

        logger.addHandler(ch)
        logger.addHandler(fh)

    return logger


log = _build_logger()


# ═══════════════════════════════════════════════════════════════════════════════
# CONSTANTS & PATTERNS
# ═══════════════════════════════════════════════════════════════════════════════

# Rotate through several realistic user-agent strings to reduce fingerprinting.
_USER_AGENTS: List[str] = [
    (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/123.0.0.0 Safari/537.36 Edg/123.0.0.0"
    ),
    (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 14_4_1) "
        "AppleWebKit/605.1.15 (KHTML, like Gecko) "
        "Version/17.4.1 Safari/605.1.15"
    ),
    (
        "Mozilla/5.0 (X11; Linux x86_64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
]

_BASE_HEADERS: Dict[str, str] = {
    "Accept":          "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9,de;q=0.7",
    # Do NOT set Accept-Encoding manually — requests handles decompression
    # automatically via urllib3. Setting it manually can cause garbled output
    # when the server returns compressed bytes that requests doesn't decompress.
    "Connection":      "keep-alive",
    "DNT":             "1",
    "Upgrade-Insecure-Requests": "1",
}

# Domains known to require JavaScript rendering
JS_DOMAINS: set = {
    "yelp.com", "google.com", "linkedin.com", "angieslist.com",
    "houzz.com", "thumbtack.com", "homeadvisor.com", "angi.com",
    "booking.com", "tripadvisor.com",
}

# Regex patterns
EMAIL_RE = re.compile(
    r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}"
)
# Matches NA (10-digit) and international phone numbers
PHONE_RE = re.compile(
    r"(\+?[\d]{1,3}[\s.\-/(]?)?(\(?\d{2,5}\)?[\s.\-/]?\d{2,5}[\s.\-/]?\d{2,9}"
    r"(?:[\s.\-]\d{1,6})?)"
)
# Phone number that directly follows a phone label, e.g. "Telefon: 09861/9433-0".
# Anchoring on the label avoids grabbing unrelated digits (zip codes, prices).
_PHONE_LABEL_RE = re.compile(
    r"(?:tel\.?|telefon|telephone|phone|fon|ruf(?:nummer)?|mobil)\s*[:.\-]?\s*"
    r"(\+?\d[\d\s./()\-]{6,}\d)",
    re.I,
)
# "Steinsche Gasse 75-77" / "Ingolstädter Str. 2"
_ADDRESS_RE = re.compile(
    r"\b([A-ZÄÖÜ][a-zA-ZäöüÄÖÜß.\-]+(?:\s+[A-Za-zäöüÄÖÜß.\-]+)*\s+\d+[\w\-]*)\b"
)
# "47051 Duisburg" / "86633 Neuburg an der Donau"
_ZIP_CITY_RE = re.compile(
    r"\b(\d{4,6})\s+([A-ZÄÖÜ][A-Za-zäöüÄÖÜß\s\-]{2,40}?)(?=[,\n\r\d]|$)"
)
# Contact sub-page link detection (German + English)
_CONTACT_PATH_RE = re.compile(
    r"(contact|kontakt|impressum|impress|about|ueber-uns|reach|location|adresse)",
    re.I,
)

# Field names from the dataclass — keeps CSV headers always in sync with model
_BUSINESS_FIELDS: List[str] = []  # filled after class definition below


# ═══════════════════════════════════════════════════════════════════════════════
# DATA MODEL
# ═══════════════════════════════════════════════════════════════════════════════
@dataclass
class Business:
    name:         str = ""
    category:     str = ""
    phone:        str = ""
    email:        str = ""
    address:      str = ""
    city:         str = ""
    state:        str = ""
    zip_code:     str = ""
    website:      str = ""
    rating:       str = ""
    review_count: str = ""
    source_url:   str = ""
    scraped_at:   str = field(
        default_factory=lambda: datetime.now().strftime("%Y-%m-%d %H:%M")
    )

    def is_valid(self) -> bool:
        """
        Require a name AND at least one contact/identity field.
        Prevents generic-profile noise (nav items, footers, banners) from
        passing through as real business records.
        """
        if not (self.name and self.name.strip()):
            return False
        filled = sum(
            bool(v)
            for v in (
                self.phone, self.email, self.address,
                self.website, self.category,
            )
        )
        return filled >= 1

    def clean(self) -> "Business":
        """Normalise whitespace on every string field in-place, return self."""
        for f in fields(self):
            val = getattr(self, f.name)
            if isinstance(val, str):
                setattr(self, f.name, " ".join(val.split()))
        return self


_BUSINESS_FIELDS = [f.name for f in fields(Business)]


# ═══════════════════════════════════════════════════════════════════════════════
# SELECTOR PROFILES
# ═══════════════════════════════════════════════════════════════════════════════
PROFILES: Dict[str, Dict] = {
    "yellowpages": {
        "cards":    ".result",
        "name":     "a.business-name span",
        "category": ".categories a",
        "phone":    ".phones.phone.primary",
        "address":  ".street-address",
        "city":     ".city",
        "state":    ".state",
        "zip":      ".zip",
        "rating":   ".result-rating em",
        "reviews":  ".count",
        "website":  "a.track-visit-website",
        "next":     "a.next.ajax-page",
    },
    "yelp": {
        "cards":    "li[class*='css-']",
        "name":     "a[class*='businessName'], h3 a",
        "category": "[class*='category'], span[class*='tag']",
        "phone":    "p[class*='secondaryAttributes']",
        "address":  "address, [class*='secondaryAttributes'] p",
        "city":     "",
        "state":    "",
        "zip":      "",
        "rating":   "div[aria-label*='star']",
        "reviews":  "span[class*='reviewCount']",
        "website":  "a[href*='biz_redir']",
        "next":     "a[aria-label='Next']",
    },
    "generic": {
        "cards":    (
            "[class*='result'],[class*='listing'],[class*='business-item'],"
            "[class*='card'],[class*='entry'],article"
        ),
        "name":     "h2,h3,h4,[class*='name'],[class*='title'],[itemprop='name']",
        "category": "[class*='categ'],[class*='type'],[class*='tag']",
        "phone":    (
            "[class*='phone'],[class*='tel'],"
            "[href^='tel:'],[itemprop='telephone']"
        ),
        "address":  (
            "[class*='address'],[class*='location'],"
            "[itemprop='streetAddress']"
        ),
        "city":     "[class*='city'],[itemprop='addressLocality']",
        "state":    "[class*='state'],[itemprop='addressRegion']",
        "zip":      "[class*='zip'],[class*='postal'],[itemprop='postalCode']",
        "rating":   "[class*='rating'],[class*='stars'],[itemprop='ratingValue']",
        "reviews":  "[class*='review-count'],[class*='reviews']",
        "website":  (
            "a[href^='http']:not([href*='facebook']):not([href*='twitter'])"
            ":not([href*='instagram']):not([href*='linkedin'])"
        ),
        "next":     "a[rel='next'],[class*='next'],a[aria-label*='next' i]",
    },
    # single: no card selectors — handled entirely by _scrape_single_site()
    "single": {},
}


# ═══════════════════════════════════════════════════════════════════════════════
# HTTP SESSION FACTORY
# ═══════════════════════════════════════════════════════════════════════════════
def _make_session() -> requests.Session:
    """
    Build a requests.Session with:
      • Random user-agent rotation
      • Retry-with-backoff on transient errors and rate-limit codes
      • Realistic browser headers
    """
    session = requests.Session()
    session.headers.update(_BASE_HEADERS)
    session.headers["User-Agent"] = random.choice(_USER_AGENTS)

    retry = Retry(
        total=4,
        backoff_factor=1.5,          # waits: 1.5s, 3s, 6s, 12s
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry, pool_connections=8, pool_maxsize=20)
    session.mount("https://", adapter)
    session.mount("http://",  adapter)
    return session


# ═══════════════════════════════════════════════════════════════════════════════
# FIELD EXTRACTION HELPERS
# ═══════════════════════════════════════════════════════════════════════════════
def _bs_text(tag, selector: str) -> str:
    """Safe CSS-select + get_text. Returns '' on any error or miss."""
    if not selector:
        return ""
    try:
        el = tag.select_one(selector)
        return el.get_text(strip=True) if el else ""
    except Exception:
        return ""


def _bs_attr(tag, selector: str, attr: str) -> str:
    """Safe CSS-select + attribute get. Returns '' on any error or miss."""
    if not selector:
        return ""
    try:
        el = tag.select_one(selector)
        return (el.get(attr) or "").strip() if el else ""
    except Exception:
        return ""


def _first_text(soup: BeautifulSoup, *selectors: str) -> str:
    """
    Return the first non-empty text hit across multiple selectors.
    Handles <meta content="…"> transparently.
    """
    for sel in selectors:
        el = soup.select_one(sel)
        if el:
            val = el.get("content") or el.get_text(" ", strip=True)
            if val and val.strip():
                return val.strip()
    return ""


def _label_following_text(soup: BeautifulSoup, label: str) -> str:
    """
    Locate a heading/span whose exact text equals *label* (case-insensitive),
    then return the text of the immediately following sibling element.

    Handles modern JS-framework pages (Next.js, React) that render contact
    info as labelled blocks, e.g.:
        <h3>Telefon</h3>
        <p>Reservierung: +49 203 25545</p>
    """
    target = label.lower()
    for tag in soup.find_all(["h2", "h3", "h4", "h5", "p", "dt", "strong", "b", "span"]):
        if tag.get_text(strip=True).lower() == target:
            for sib in tag.next_siblings:
                if hasattr(sib, "get_text"):
                    text = sib.get_text(" ", strip=True)
                    if text:
                        return text
    return ""


def _normalise_phone(raw: str) -> str:
    """Strip label prefixes and clean a raw phone string."""
    raw = raw.strip()
    if raw.startswith("tel:"):
        raw = raw[4:]
    # Remove leading label: "Reservierung: +49 …" → "+49 …"
    if ":" in raw:
        raw = raw.split(":", 1)[-1].strip()
    return raw


# Generic page-title words that are not part of a business name
_NAME_NOISE = {
    "home", "startseite", "welcome", "willkommen", "index",
    "start", "homepage", "official website", "offizielle website",
}


def _clean_business_name(raw: str) -> str:
    """
    Turn a raw <title>/<h1> string into the actual business name.

    Handles the two common ways a real name gets buried:
      • separators — "Home | Twins Hotel", "Twins Hotel - Duisburg"
        → split and keep the first segment that isn't a generic word
      • greeting prefixes — "Willkommen im TWINS HOTEL", "Welcome to ACME"
        → strip the leading greeting so only the name remains
    """
    raw = " ".join((raw or "").split())
    if not raw:
        return ""

    # Split on real separators only: "|·•" any time, but dashes/colon only when
    # space-padded — so internal-hyphen names like "Twins-Hotel" stay intact.
    parts = [p.strip() for p in re.split(r"\s*[|·•]\s*|\s+[-–—:]\s+", raw) if p.strip()]
    if parts:
        meaningful = [p for p in parts if p.lower() not in _NAME_NOISE]
        raw = meaningful[0] if meaningful else parts[0]

    # Strip leading greeting phrases ("Willkommen im …", "Welcome to …")
    raw = re.sub(
        r"^(?:herzlich\s+)?"
        r"(?:willkommen\s+(?:im|in|bei|zur|zum|auf|der|den)?\s*|"
        r"welcome\s+(?:to\s+)?)",
        "",
        raw,
        flags=re.I,
    ).strip()
    return raw


def _digits(s: str) -> str:
    return re.sub(r"\D", "", s or "")


def _clean_phone(raw: str, *, from_href: bool = False) -> str:
    """
    Normalise a phone string and reject non-phones.

    • strips labels ("Reservierung: …", "tel:")
    • drops slashes/backslashes and stray punctuation so German formats like
      "+49 94 21/755 90 82" lose the slash
    • requires 7–15 digits, otherwise returns "" (so the literal word "Phone",
      icons, or short fragments never pass through)
    """
    raw = _normalise_phone(raw)
    if from_href:
        # tel: hrefs are already machine-clean — keep only "+" and digits.
        compact = re.sub(r"[^\d+]", "", raw)
        d = _digits(compact)
        return compact if 7 <= len(d) <= 15 else ""
    cleaned = re.sub(r"[\\/]+", " ", raw)              # slash → space
    cleaned = re.sub(r"[^\d+()\-\s]", " ", cleaned)    # drop letters/symbols
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" -")
    d = _digits(cleaned)
    return cleaned if 7 <= len(d) <= 15 else ""


def _clean_email(raw: str) -> str:
    """Return a valid e-mail address or '' (rejects the literal word 'Mail')."""
    s = (raw or "").strip()
    s = s.removeprefix("mailto:").split("?")[0].strip()
    m = EMAIL_RE.search(s)
    return m.group(0) if m else ""


# Strong, unambiguous German street suffixes (word-final) used to recognise a
# real street address. Weak ones like "hof"/"berg"/"markt" are excluded because
# they also appear inside city names (Aiter-hof-en, Nürn-berg).
_STREET_RE = re.compile(
    r"(?:stra(?:ß|ss)e|gasse|allee|platz|chaussee|steig|weg|ring|damm|ufer|zeile)\b"
    r"|str\.",
    re.I,
)


def _looks_like_address(s: str) -> bool:
    """
    Accept only short, street-like strings — reject description sentences such
    as 'Region weitreichend als Businessgast…' or 'Our restaurant has…'.
    """
    s = (s or "").strip()
    if not s or len(s) > 70 or "@" in s:
        return False
    if len(s.split()) > 9:
        return False
    # A real sentence break ("…erkunden. Das seit…") — but not the "str."
    # abbreviation followed by a house number ("Hauptstr. 5").
    if re.search(r"[.!?]\s+[A-ZÄÖÜ][a-zäöü]", s):
        return False
    low = s.lower()
    _BAD = (
        "restaurant", "cuisine", "erkunden", "businessgast", "individualreis",
        "willkommen", "welcome", "öffnung", "opening", "reservier", "herzlich",
        "zimmer", "rooms", "frühstück", "breakfast",
    )
    if any(w in low for w in _BAD):
        return False
    # A real zip+city ("34582 Borken"), not a bare year like "2019"
    has_zip    = bool(_ZIP_CITY_RE.search(s))
    has_street = bool(_STREET_RE.search(low) and re.search(r"\d", s))
    return has_zip or has_street


def _name_from_domain(url: str) -> str:
    """Derive a readable business name from the domain: gasthof-linden.de → 'Gasthof Linden'."""
    host  = urlparse(url).netloc.lower().split(":")[0].replace("www.", "")
    label = host.split(".")[0].replace("-", " ").replace("_", " ").strip()
    return label.title()


def _parse_card_bs(card, sel: dict, page_url: str) -> Optional[Business]:
    """Extract one Business from a single HTML card element."""
    b = Business()
    b.name         = _bs_text(card, sel["name"])
    b.category     = _bs_text(card, sel["category"])
    b.address      = _bs_text(card, sel["address"])
    b.city         = _bs_text(card, sel["city"])
    b.state        = _bs_text(card, sel["state"])
    b.zip_code     = _bs_text(card, sel["zip"])
    b.rating       = _bs_text(card, sel["rating"])
    b.review_count = _bs_text(card, sel["reviews"])
    b.source_url   = page_url

    raw_phone = (
        _bs_text(card, sel["phone"]) or
        _bs_attr(card, "a[href^='tel:']", "href").replace("tel:", "")
    )
    m = PHONE_RE.search(raw_phone)
    b.phone = _normalise_phone(m.group(0) if m else raw_phone)

    site = _bs_attr(card, sel["website"], "href")
    if site:
        b.website = site if site.startswith("http") else urljoin(page_url, site)

    emails = EMAIL_RE.findall(str(card))
    b.email = emails[0] if emails else ""

    return b.clean() if b.is_valid() else None


def _extract_results(cards, sel: dict, page_url: str) -> List[Business]:
    """Map _parse_card_bs over a list of card elements, drop None results."""
    out = []
    for card in cards:
        b = _parse_card_bs(card, sel, page_url)
        if b is not None:
            out.append(b)
    return out


def _next_url(
    soup: BeautifulSoup, sel: dict, current_url: str
) -> Optional[str]:
    """Return the next-page URL, or None when pagination is exhausted."""
    el = soup.select_one(sel.get("next", ""))
    if el and el.get("href"):
        h = el["href"]
        return h if h.startswith("http") else urljoin(current_url, h)
    return None


# ═══════════════════════════════════════════════════════════════════════════════
# SINGLE-SITE EXTRACTOR
# ═══════════════════════════════════════════════════════════════════════════════
def _scrape_single_site(
    start_url: str,
    session: requests.Session,
    driver=None,
) -> Business:
    """
    Scrape a single-business website (homepage + contact sub-page) and
    return one Business record with as many fields populated as possible.

    Extraction priority per field:
      1. Label-following  (<h3>Telefon</h3><p>…</p>)  — handles JS frameworks
      2. schema.org microdata ([itemprop='telephone'])
      3. Explicit tel:/mailto: links
      4. Regex sweep over raw page text
    """
    base = "{0.scheme}://{0.netloc}".format(urlparse(start_url))

    # ── fetch helper ──────────────────────────────────────────────────────────
    def get_soup(url: str, timeout: int = 12) -> Optional[BeautifulSoup]:
        # Try static first; if the body is almost empty it's likely a JS app.
        try:
            r = session.get(url, timeout=timeout)
            r.raise_for_status()
            text = r.text
            visible = re.sub(r"<[^>]+>", "", text).strip()
            if len(visible) >= 200:
                return BeautifulSoup(text, "html.parser")
            log.debug("  [single] body too sparse for static (%d chars) → Selenium", len(visible))
        except Exception as exc:
            log.debug("  [single] static fetch failed (%s): %s", url, exc)

        if driver is not None:
            try:
                driver.set_page_load_timeout(20)
                driver.get(url)
                time.sleep(2.5)
                for _ in range(4):
                    driver.execute_script("window.scrollBy(0, 500)")
                    time.sleep(0.3)
                return BeautifulSoup(driver.page_source, "html.parser")
            except Exception as exc:
                log.debug("  [single] Selenium fetch failed (%s): %s", url, exc)
        return None

    # ── Step 1: homepage ──────────────────────────────────────────────────────
    home_soup = get_soup(start_url)
    if not home_soup:
        log.warning("  [single] could not fetch homepage — output will be sparse")
        home_soup = BeautifulSoup("", "html.parser")
    soups = [home_soup]
    log.info("  [single] homepage fetched (%d chars)", len(str(home_soup)))

    # ── Step 2: contact sub-page ──────────────────────────────────────────────
    contact_url: Optional[str] = None
    for a in home_soup.find_all("a", href=True):
        if _CONTACT_PATH_RE.search(a["href"]):
            href = a["href"]
            contact_url = href if href.startswith("http") else urljoin(base, href)
            break

    fallback_paths = [
        "/kontakt", "/contact", "/impressum",
        "/en/contact", "/en/en/contact", "/de/kontakt", "/about",
    ]
    if contact_url and contact_url.rstrip("/") != start_url.rstrip("/"):
        log.info("  [single] fetching contact page: %s", contact_url)
        cs = get_soup(contact_url)
        if cs:
            soups.append(cs)
    else:
        for path in fallback_paths:
            candidate = base + path
            if candidate.rstrip("/") == start_url.rstrip("/"):
                continue
            try:
                r = session.get(candidate, timeout=8)
                if r.ok and len(r.text.strip()) > 300:
                    log.info("  [single] found contact at: %s", candidate)
                    soups.append(BeautifulSoup(r.text, "html.parser"))
                    break
            except Exception:
                continue

    # ── Step 3: combine all HTML ──────────────────────────────────────────────
    combined = BeautifulSoup("\n".join(str(s) for s in soups), "html.parser")
    raw_text = combined.get_text(" ", strip=True)

    b = Business(source_url=start_url, website=base)

    # ── Step 4a: PHONE — tel: link → itemprop → label-following → regex ───────
    #   tel: hrefs are machine-clean and unambiguous, so they win. Every
    #   candidate is validated (7–15 digits) so labels like "Phone" never pass.
    b.phone = _clean_phone(
        _bs_attr(combined, "a[href^='tel:']", "href"), from_href=True
    )
    if not b.phone:
        b.phone = _clean_phone(_first_text(combined, "[itemprop='telephone']"))
    if not b.phone:
        for lbl in ("Telefon", "Phone", "Tel.", "Telephone", "Fon"):
            b.phone = _clean_phone(_label_following_text(combined, lbl))
            if b.phone:
                break
    if not b.phone:
        # Prefer a number sitting right after a "Tel:/Telefon:" label so we
        # don't accidentally pick up a zip code or other digits from the page.
        m = _PHONE_LABEL_RE.search(raw_text)
        if m:
            b.phone = _clean_phone(m.group(1))
    if not b.phone:
        for m in PHONE_RE.finditer(raw_text):
            cand = _clean_phone(m.group(0))
            if cand:
                b.phone = cand
                break

    # ── Step 4b: EMAIL — mailto: link → itemprop → label-following → regex ────
    b.email = _clean_email(_bs_attr(combined, "a[href^='mailto:']", "href"))
    if not b.email:
        b.email = _clean_email(_first_text(combined, "[itemprop='email']"))
    if not b.email:
        for lbl in ("Email", "E-Mail", "E-mail", "Mail"):
            b.email = _clean_email(_label_following_text(combined, lbl))
            if b.email:
                break
    if not b.email:
        for e in EMAIL_RE.findall(raw_text):
            if "noreply" not in e and "example" not in e and "sentry" not in e:
                b.email = e
                break

    # ── Step 4c: NAME — schema/og → title → h1 → domain (all noise-filtered) ──
    _name_candidates = [
        _first_text(combined, "[itemprop='legalName']", "[itemprop='name']",
                    "meta[property='og:site_name']"),
        _clean_business_name(_first_text(combined, "title")),
        _clean_business_name(_first_text(combined, "meta[property='og:title']")),
        _clean_business_name(_first_text(combined, "h1")),
    ]
    b.name = next(
        (c for c in _name_candidates if c and c.lower() not in _NAME_NOISE),
        "",
    ) or _name_from_domain(start_url)

    # ── Step 4d: ADDRESS / CITY / ZIP — schema → label → strict regex ─────────
    #   Only accept street-like text; description sentences are rejected so the
    #   address is either correct or blank (never weird).
    b.city     = _first_text(combined, "[itemprop='addressLocality']")
    b.state    = _first_text(combined, "[itemprop='addressRegion']")
    b.zip_code = _first_text(combined, "[itemprop='postalCode']")

    addr = _first_text(combined, "[itemprop='streetAddress']")
    if not _looks_like_address(addr):
        addr = ""
        for lbl in ("Unsere Adresse", "Adresse", "Address", "Our Address", "Anschrift"):
            cand = _label_following_text(combined, lbl)
            if _looks_like_address(cand):
                addr = cand
                break
    b.address = addr

    # Parse zip + city out of the address block when individually missing
    if b.address and (not b.zip_code or not b.city):
        m = _ZIP_CITY_RE.search(b.address)
        if m:
            b.zip_code = b.zip_code or m.group(1).strip()
            b.city     = b.city     or m.group(2).strip()
            b.address  = _ZIP_CITY_RE.sub("", b.address)
            b.address  = re.sub(r"\s+", " ", b.address).replace("Deutschland", "").strip(" ,")

    if not b.address:
        for m in _ADDRESS_RE.finditer(raw_text):
            if _looks_like_address(m.group(1)):
                b.address = m.group(1).strip()
                break

    if not (b.zip_code and b.zip_code.isdigit()):
        m = _ZIP_CITY_RE.search(raw_text)
        if m:
            b.zip_code = m.group(1).strip()
            b.city     = b.city or m.group(2).strip()

    # Fallback for space-flattened text where the lookahead above can't fire:
    # a strict 5-digit German postcode + single city token ("91635 Windelsbach").
    if not (b.zip_code and b.zip_code.isdigit()):
        m = re.search(r"\b(\d{5})\s+([A-ZÄÖÜ][a-zäöüß]+)\b", raw_text)
        if m:
            b.zip_code = m.group(1).strip()
            b.city     = b.city or m.group(2).strip()

    b.city = (b.city or "").replace("Deutschland", "").strip()

    # Category from meta description is a marketing sentence, not a real
    # category — keep it out so the record only shows trustworthy fields.
    b.category = ""

    log.info(
        "  [single] -> name=%r  phone=%r  email=%r  address=%r  city=%r  zip=%r",
        b.name, b.phone, b.email, b.address, b.city, b.zip_code,
    )
    return b.clean()


def _enrich_business_with_website(
    business: Business,
    session: requests.Session,
    driver=None,
) -> Business:
    """Fetch the business website and fill missing contact fields."""
    if not business.website:
        return business

    if business.phone and business.email and business.address:
        return business

    if business.website.strip().lower().startswith("javascript:"):
        return business

    try:
        enriched = _scrape_single_site(business.website, session, driver)
    except Exception as exc:
        log.warning("  [enrich] failed to scrape website %s: %s", business.website, exc)
        return business

    for field_name in (
        "name", "phone", "email", "address",
        "city", "state", "zip_code", "category",
    ):
        if not getattr(business, field_name) and getattr(enriched, field_name):
            setattr(business, field_name, getattr(enriched, field_name))

    if enriched.website and enriched.website != business.website:
        business.website = enriched.website

    return business.clean()


# ═══════════════════════════════════════════════════════════════════════════════
# STATIC SCRAPER  (requests + BeautifulSoup)
# ═══════════════════════════════════════════════════════════════════════
class StaticScraper:
    """Fast, zero-browser scraper for server-rendered listing pages."""

    def __init__(self, sel: dict):
        self.sel     = sel
        self.session = _make_session()

    def fetch(self, url: str) -> Tuple[List[Business], Optional[str]]:
        try:
            resp = self.session.get(url, timeout=20)
            resp.raise_for_status()
        except Exception as exc:
            log.warning("Static fetch failed (%s): %s", url, exc)
            return [], None

        soup  = BeautifulSoup(resp.text, "html.parser")
        cards = soup.select(self.sel.get("cards", ""))
        log.info("  [static]   %d cards on %s", len(cards), url)

        return _extract_results(cards, self.sel, url), _next_url(soup, self.sel, url)


# ═══════════════════════════════════════════════════════════════════════════════
# DYNAMIC SCRAPER  (Selenium + anti-detection)
# ═══════════════════════════════════════════════════════════════════════════════
class DynamicScraper:
    """
    Chrome via Selenium with stealth patches and human-like scrolling.
    Uses Selenium 4.6+'s built-in selenium-manager for automatic
    ChromeDriver downloads — no webdriver-manager package needed.
    """

    _STEALTH_JS = (
        "Object.defineProperty(navigator,'webdriver',{get:()=>undefined});"
        "Object.defineProperty(navigator,'plugins',{get:()=>[1,2,3]});"
        "Object.defineProperty(navigator,'languages',{get:()=>['en-US','en']});"
    )

    def __init__(self, sel: dict, headless: bool = True):
        self.sel      = sel
        self.headless = headless
        self._driver  = None

    # ── driver lifecycle ──────────────────────────────────────────────────────
    def _get_driver(self):
        if self._driver is not None:
            return self._driver
        try:
            from selenium import webdriver
            from selenium.webdriver.chrome.options import Options
        except ImportError as exc:
            raise RuntimeError(
                "Selenium is not installed. Run:  pip install selenium"
            ) from exc

        opts = Options()
        if self.headless:
            opts.add_argument("--headless=new")
        opts.add_argument("--no-sandbox")
        opts.add_argument("--disable-dev-shm-usage")
        opts.add_argument("--disable-blink-features=AutomationControlled")
        opts.add_argument(f"--user-agent={random.choice(_USER_AGENTS)}")
        opts.add_argument("--window-size=1280,900")
        opts.add_argument("--lang=en-US")
        opts.add_argument("--disable-infobars")
        opts.add_argument("--disable-extensions")
        opts.add_experimental_option("excludeSwitches", ["enable-automation"])
        opts.add_experimental_option("useAutomationExtension", False)

        try:
            driver = webdriver.Chrome(options=opts)
        except Exception as exc:
            raise RuntimeError(
                f"ChromeDriver failed to start: {exc}\n"
                "Ensure Google Chrome is installed."
            ) from exc

        driver.execute_cdp_cmd(
            "Page.addScriptToEvaluateOnNewDocument",
            {"source": self._STEALTH_JS},
        )
        self._driver = driver
        log.debug("Chrome driver started (headless=%s)", self.headless)
        return driver

    def close(self) -> None:
        if self._driver:
            try:
                self._driver.quit()
            except Exception:
                pass
            self._driver = None
            log.debug("Chrome driver closed")

    # ── human-like scroll ─────────────────────────────────────────────────────
    def _scroll(self) -> None:
        driver = self._driver
        # Variable scroll distances and pauses to mimic human reading behaviour
        for step in range(8):
            dist = random.randint(300, 700)
            driver.execute_script(f"window.scrollBy(0, {dist})")
            time.sleep(random.uniform(0.2, 0.5))

    # ── page fetch ────────────────────────────────────────────────────────────
    def fetch(self, url: str) -> Tuple[List[Business], Optional[str]]:
        driver = self._get_driver()
        log.info("  [selenium] %s", url)
        driver.get(url)
        # Random initial wait (looks less robotic)
        time.sleep(random.uniform(1.8, 3.0))
        self._scroll()

        soup  = BeautifulSoup(driver.page_source, "html.parser")
        cards = soup.select(self.sel.get("cards", ""))
        log.info("  [selenium] %d cards found", len(cards))

        return _extract_results(cards, self.sel, url), _next_url(soup, self.sel, url)

    def __enter__(self):
        return self

    def __exit__(self, *_):
        self.close()


# ═══════════════════════════════════════════════════════════════════════════════
# ORCHESTRATOR
# ═══════════════════════════════════════════════════════════════════════════════
class BusinessScraper:
    """
    Top-level controller.  Dispatches to single-site or directory mode,
    manages deduplication, rate-limiting, and optional concurrency.
    """

    def __init__(
        self,
        url:         str,
        max_pages:   int   = 5,
        headless:    bool  = True,
        delay:       float = 1.5,
        profile:     str   = "generic",
        use_js:      str   = "auto",
        concurrency: int   = 1,
    ):
        self.start_url   = url
        self.max_pages   = max_pages
        self.headless    = headless
        self.delay       = delay
        self.use_js      = use_js
        self.profile     = profile
        self.concurrency = max(1, concurrency)
        self.sel         = PROFILES.get(profile, PROFILES["generic"])
        self.results:    List[Business] = []
        self._seen:      set = set()

    # ── deduplication ─────────────────────────────────────────────────────────
    def _dedup(self, items: List[Business]) -> List[Business]:
        """
        Dedup by (normalised_name, phone-or-address).
        Using address as fallback key prevents phone-less records from
        collapsing onto the same key and being silently dropped.
        """
        out = []
        for b in items:
            secondary = b.phone or b.address.lower().strip()
            key = f"{b.name.lower().strip()}|{secondary}"
            if key not in self._seen:
                self._seen.add(key)
                out.append(b)
        return out

    def _wants_js(self, url: str) -> bool:
        if self.use_js == "always":
            return True
        if self.use_js == "never":
            return False
        return any(d in url for d in JS_DOMAINS)

    # ── public entry point ────────────────────────────────────────────────────
    def run(self) -> List[Business]:
        log.info(
            "==  Scraper v4.0 starting  ==  url=%s  pages=%d  profile=%s  js=%s",
            self.start_url, self.max_pages, self.profile, self.use_js,
        )
        if self.profile == "single":
            return self._run_single()
        # The generic profile is the dashboard default. Listing-card extraction
        # is correct for real directories, but on a single business website it
        # splinters one business into several incomplete junk records. Detect
        # that case and fall back to the complete single-site extractor so each
        # business URL yields exactly ONE fully-populated record.
        if self.profile == "generic" and not self._is_directory_page():
            log.info(
                "  [detect] generic URL looks like a single business site "
                "-> extracting one complete record"
            )
            return self._run_single()
        return self._run_directory()

    # ── directory vs single-business detection ─────────────────────────────────
    def _is_directory_page(self) -> bool:
        """
        Decide whether the start URL is a multi-business directory/listing page
        (keep card extraction) or a single business website (use the complete
        single-site extractor).

        A real directory lists many businesses, each with its OWN contact info
        (phone or address). A single business homepage may still match several
        generic "cards" (section headings, service tiles), but those cards share
        — or lack — phone/address. So we count DISTINCT phone-or-address values:
        3+ distinct contacts => genuine directory; otherwise single business.
        """
        items: List[Business] = []
        if self.use_js != "always":
            try:
                items, _ = StaticScraper(self.sel).fetch(self.start_url)
            except Exception:
                items = []
        if not items and self.use_js in ("always", "auto"):
            dynamic = DynamicScraper(self.sel, self.headless)
            try:
                items, _ = dynamic.fetch(self.start_url)
            except Exception:
                items = []
            finally:
                dynamic.close()

        contacts = {
            (b.phone.strip() or b.address.strip().lower())
            for b in items
            if (b.phone.strip() or b.address.strip())
        }
        is_dir = len(contacts) >= 3
        log.info(
            "  [detect] %d card-records | %d distinct contacts -> %s",
            len(items), len(contacts),
            "directory" if is_dir else "single business",
        )
        return is_dir

    # ── single-business mode ──────────────────────────────────────────────────
    def _run_single(self) -> List[Business]:
        static  = StaticScraper(self.sel)
        dynamic = DynamicScraper(self.sel, self.headless)
        driver  = None

        if self.use_js in ("always", "auto"):
            try:
                driver = dynamic._get_driver()
            except RuntimeError as exc:
                log.warning("Selenium unavailable, falling back to static: %s", exc)

        try:
            b = _scrape_single_site(self.start_url, static.session, driver)
        finally:
            dynamic.close()

        if b.name:
            self.results = [b]
        else:
            log.warning("Could not extract any data — check URL and try --js always")

        log.info("==  Done  total=%d record(s)  ==", len(self.results))
        return self.results

    # ── directory mode (sequential) ───────────────────────────────────────────
    def _run_directory(self) -> List[Business]:
        static  = StaticScraper(self.sel)
        dynamic = DynamicScraper(self.sel, self.headless)
        driver  = None

        if self.use_js in ("always", "auto"):
            try:
                driver = dynamic._get_driver()
            except RuntimeError as exc:
                log.warning("Selenium unavailable for website enrichment: %s", exc)

        try:
            urls   = self._collect_page_urls(static, dynamic)
            pages  = self._scrape_pages(urls, static, dynamic)
            for items in pages:
                fresh = self._dedup(items)
                enriched = [
                    _enrich_business_with_website(b, static.session, driver)
                    for b in fresh
                ]
                self.results.extend(enriched)
                log.info("  +%d new  |  %d total", len(enriched), len(self.results))
        except RuntimeError as exc:
            log.error("Fatal: %s", exc)
        finally:
            dynamic.close()

        log.info("==  Done  total=%d record(s)  ==", len(self.results))
        return self.results

    def _collect_page_urls(
        self,
        static:  StaticScraper,
        dynamic: DynamicScraper,
    ) -> List[str]:
        """
        Walk pagination to discover all page URLs up to max_pages.
        Returns a list so we can parallelise the actual scrape afterwards.
        """
        urls    = []
        current = self.start_url

        for pn in range(1, self.max_pages + 1):
            urls.append(current)
            log.info("-- Discovered page %d / %d  %s", pn, self.max_pages, current)

            # Fetch just enough to find the next-page link
            if self._wants_js(current):
                _, nxt = dynamic.fetch(current)
            else:
                _, nxt = static.fetch(current)
                if nxt is None and self.use_js == "auto":
                    _, nxt = dynamic.fetch(current)

            if not nxt:
                break
            current = nxt
            time.sleep(self.delay + random.uniform(0.2, 0.6))

        return urls

    def _scrape_pages(
        self,
        urls:    List[str],
        static:  StaticScraper,
        dynamic: DynamicScraper,
    ):
        """
        Scrape page URLs, optionally in parallel (concurrency > 1).
        Yields lists of Business objects in page order.
        """
        def scrape_one(url: str) -> List[Business]:
            if self._wants_js(url):
                items, _ = dynamic.fetch(url)
            else:
                items, _ = static.fetch(url)
                if not items and self.use_js == "auto":
                    log.info("  Static empty -> Selenium fallback")
                    items, _ = dynamic.fetch(url)
            time.sleep(self.delay + random.uniform(0.2, 0.6))
            return items

        if self.concurrency == 1:
            for url in urls:
                yield scrape_one(url)
        else:
            # Parallel: Selenium is NOT thread-safe — parallel only with static
            with ThreadPoolExecutor(max_workers=self.concurrency) as pool:
                futures = {pool.submit(scrape_one, u): u for u in urls}
                for fut in as_completed(futures):
                    try:
                        yield fut.result()
                    except Exception as exc:
                        log.error("Worker error on %s: %s", futures[fut], exc)


# ═══════════════════════════════════════════════════════════════════════════════
# EXPORT  —  Excel, CSV, JSON
# ═══════════════════════════════════════════════════════════════════════════════
_COLS: List[Tuple[str, str, int]] = [
    ("Business Name",  "name",          30),
    ("Category",       "category",      20),
    ("Phone",          "phone",         18),
    ("Email",          "email",         32),
    ("Address",        "address",       28),
    ("City",           "city",          16),
    ("State",          "state",         10),
    ("ZIP",            "zip_code",      10),
    ("Website",        "website",       36),
    ("Rating",         "rating",        10),
    ("Reviews",        "review_count",  12),
    ("Source URL",     "source_url",    40),
    ("Scraped At",     "scraped_at",    18),
]


def _data_sheet(ws, data: List[Business]) -> None:
    ws.title  = "Business Contacts"

    # Styles
    hdr_fill = PatternFill("solid", fgColor="1B3A5C")
    alt_fill = PatternFill("solid", fgColor="EBF3FB")
    hdr_font = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
    body_f   = Font(name="Calibri", size=10)
    link_f   = Font(name="Calibri", size=10, color="1155CC", underline="single")
    center   = Alignment(horizontal="center", vertical="center", wrap_text=False)
    left     = Alignment(horizontal="left",   vertical="center", wrap_text=False)
    thin     = Side(style="thin", color="C5D5E8")
    border   = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Header row
    ws.row_dimensions[1].height = 26
    for ci, (label, _, width) in enumerate(_COLS, 1):
        c = ws.cell(1, ci, label)
        c.font = hdr_font; c.fill = hdr_fill
        c.alignment = center; c.border = border
        ws.column_dimensions[get_column_letter(ci)].width = width
    ws.freeze_panes = "A2"

    # Data rows
    for ri, biz in enumerate(data, 2):
        d   = asdict(biz)
        alt = alt_fill if ri % 2 == 0 else None
        ws.row_dimensions[ri].height = 16
        for ci, (_, fk, _) in enumerate(_COLS, 1):
            val = d.get(fk, "") or ""
            c   = ws.cell(ri, ci, val)
            c.border = border; c.alignment = left
            if fk == "website" and val.startswith("http"):
                c.hyperlink = val; c.font = link_f
            elif fk == "email" and "@" in val:
                c.hyperlink = f"mailto:{val}"; c.font = link_f
            elif fk == "phone" and val:
                clean_tel = re.sub(r"[^+0-9]", "", val)
                c.hyperlink = f"tel:{clean_tel}"; c.font = link_f
            else:
                c.font = body_f
            if alt:
                c.fill = alt

    # Excel Table with auto-filter
    if data:
        last_col = get_column_letter(len(_COLS))
        ref      = f"A1:{last_col}{len(data) + 1}"
        tbl      = Table(displayName="Businesses", ref=ref)
        tbl.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2", showRowStripes=True, showFirstColumn=False
        )
        ws.add_table(tbl)


def _pct(count: int, total: int) -> str:
    return f"{count}  ({count / total * 100:.0f}%)" if total else "0"


def _summary_sheet(ws, data: List[Business], url: str) -> None:
    ws.title = "Summary"
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 40
    hf     = Font(bold=True, name="Calibri", size=10, color="1B3A5C")
    vf     = Font(name="Calibri", size=10)
    centre = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A1:B1")
    t = ws["A1"]
    t.value     = "Scrape Summary"
    t.font      = Font(bold=True, name="Calibri", size=13, color="FFFFFF")
    t.fill      = PatternFill("solid", fgColor="1B3A5C")
    t.alignment = centre
    ws.row_dimensions[1].height = 30

    n = len(data)
    stats = [
        ("Source URL",        url),
        ("Scraped At",        datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Total Records",     n),
        ("With Phone",        _pct(sum(1 for b in data if b.phone),   n)),
        ("With Email",        _pct(sum(1 for b in data if b.email),   n)),
        ("With Website",      _pct(sum(1 for b in data if b.website), n)),
        ("Unique Cities",     len({b.city     for b in data if b.city})),
        ("Unique Categories", len({b.category for b in data if b.category})),
    ]
    for i, (lbl, val) in enumerate(stats, 3):
        ws.cell(i, 1, lbl).font      = hf
        ws.cell(i, 2, str(val)).font = vf
        ws.row_dimensions[i].height  = 18

    # Top categories table
    cats: Dict[str, int] = {}
    for b in data:
        if b.category:
            cats[b.category] = cats.get(b.category, 0) + 1
    if cats:
        r = 3 + len(stats) + 2
        ws.cell(r, 1, "Top 10 Categories").font = hf
        for j, (cat, cnt) in enumerate(
            sorted(cats.items(), key=lambda x: -x[1])[:10], 1
        ):
            ws.cell(r + j, 1, cat).font = vf
            ws.cell(r + j, 2, cnt).font = vf


def export_excel(
    data: List[Business], url: str, out_dir: Path, ts: str
) -> Path:
    wb   = Workbook()
    ws_d = wb.active
    ws_s = wb.create_sheet()
    _data_sheet(ws_d, data)
    _summary_sheet(ws_s, data, url)
    wb.move_sheet(ws_s, offset=-1)
    out_dir.mkdir(parents=True, exist_ok=True)
    p = out_dir / f"businesses_{ts}.xlsx"
    wb.save(p)
    log.info("Excel  -> %s  (%d rows)", p, len(data))
    return p


def export_csv(data: List[Business], out_dir: Path, ts: str) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    p = out_dir / f"businesses_{ts}.csv"
    with open(p, "w", newline="", encoding="utf-8-sig") as f:
        # utf-8-sig writes the BOM so Excel opens it correctly without
        # garbling non-ASCII characters (German umlauts etc.)
        w = csv.DictWriter(f, fieldnames=_BUSINESS_FIELDS)
        w.writeheader()
        w.writerows(asdict(b) for b in data)
    log.info("CSV    -> %s  (%d rows)", p, len(data))
    return p


def _format_markdown_table(data: List[Business]) -> str:
    """Render business results as a compact markdown table."""
    def _cell(value: Optional[str]) -> str:
        text = (value or "").strip()
        if not text:
            return "Not Available"
        return text.replace("|", "\\|")

    lines = ["| Business Name | Email | Contact Number |", "|---|---|---|"]
    for business in data or [Business()]:
        lines.append(
            f"| {_cell(getattr(business, 'name', ''))} | {_cell(getattr(business, 'email', ''))} | {_cell(getattr(business, 'phone', ''))} |"
        )
    return "\n".join(lines)


def export_json(data: List[Business], out_dir: Path, ts: str) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    p = out_dir / f"businesses_{ts}.json"
    with open(p, "w", encoding="utf-8") as f:
        json.dump([asdict(b) for b in data], f, indent=2, ensure_ascii=False)
    log.info("JSON   -> %s  (%d records)", p, len(data))
    return p


# ═══════════════════════════════════════════════════════════════════════════════
# CLI
# ═══════════════════════════════════════════════════════════════════════════════
def _build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="business_scraper",
        description="Universal Business Contact Scraper v4.0",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Examples:\n"
            "  python business_scraper.py --url https://www.yellowpages.com/search?"
            "search_terms=plumbers&geo_location_terms=Chicago --profile yellowpages\n"
            "  python business_scraper.py --url https://www.twins-hotel.de "
            "--profile single --js always\n"
        ),
    )
    p.add_argument("--url",         required=True,
                   help="Starting URL to scrape")
    p.add_argument("--pages",       type=int,   default=5,
                   help="Max pages to paginate (default: 5)")
    p.add_argument("--profile",     default="generic",
                   choices=list(PROFILES),
                   help="Selector profile (default: generic)")
    p.add_argument("--format",      default="all",
                   choices=["csv", "json", "xlsx", "all"],
                   help="Output format (default: all)")
    p.add_argument("--js",          default="auto",
                   choices=["auto", "always", "never"],
                   help="JavaScript rendering mode (default: auto)")
    p.add_argument("--delay",       type=float, default=1.5,
                   help="Base delay between pages in seconds (default: 1.5)")
    p.add_argument("--concurrency", type=int,   default=1,
                   help="Parallel page workers (static only, default: 1)")
    p.add_argument("--no-headless", action="store_true",
                   help="Show Chrome window during JS rendering")
    p.add_argument("--output",      default="output",
                   help="Output directory (default: output)")
    p.add_argument("--table-only", action="store_true",
                   help="Print a markdown table with Business Name, Email, and Contact Number only")
    p.add_argument("--loglevel",    default="INFO",
                   choices=["DEBUG", "INFO", "WARNING"],
                   help="Console log verbosity (default: INFO)")
    return p


def main() -> None:
    parser = _build_parser()
    args   = parser.parse_args()

    # Re-configure logger with the chosen level
    global log
    log = _build_logger(args.loglevel)

    out = Path(args.output)

    scraper = BusinessScraper(
        url         = args.url,
        max_pages   = args.pages,
        headless    = not args.no_headless,
        delay       = args.delay,
        profile     = args.profile,
        use_js      = args.js,
        concurrency = args.concurrency,
    )
    data = scraper.run()

    if args.table_only:
        print(_format_markdown_table(data))
        return

    if not data:
        log.error("No data extracted.")
        log.error("  > Scraping a SINGLE business site?  -> add --profile single --js always")
        log.error("  > Scraping a LISTING page?          -> try --js always or --no-headless")
        log.error("  > Still nothing?                    -> inspect the page and add a custom profile")
        sys.exit(1)

    ts    = datetime.now().strftime("%Y%m%d_%H%M%S")
    saved = []
    if args.format in ("xlsx", "all"):
        saved.append(export_excel(data, args.url, out, ts))
    if args.format in ("csv",  "all"):
        saved.append(export_csv(data, out, ts))
    if args.format in ("json", "all"):
        saved.append(export_json(data, out, ts))

    print("\n" + "=" * 64)
    print(f"  [OK]  {len(data)} business record(s) extracted")
    for fp in saved:
        print(f"  [FILE]  {fp}")
    print("=" * 64 + "\n")


if __name__ == "__main__":
    main()
