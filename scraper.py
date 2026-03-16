"""
real-estate-data-scraper
=========================
Scrapes property listings from major real-estate portals,
normalises the data, and exports structured results to Excel.

Built for a client in the real estate industry.
"""

import time
import logging
import random
import re
from dataclasses import dataclass, fields, field
from typing import Optional
from pathlib import Path
from datetime import datetime

import requests
from bs4 import BeautifulSoup
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ── Logging ──────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger(__name__)

# ── Config ────────────────────────────────────────────────────────────────────
OUTPUT_DIR      = Path("output")
MAX_PAGES       = 10          # pages to scrape per search
REQUEST_DELAY   = (2.0, 5.0)  # random delay range in seconds
HEADLESS        = True

SEARCH_CONFIGS = [
    {
        "city":     "Cairo",
        "country":  "Egypt",
        "property": "apartment",
        "min_beds": 2,
        "max_price": 5_000_000,   # EGP
    },
    {
        "city":     "New Cairo",
        "country":  "Egypt",
        "property": "villa",
        "min_beds": 3,
        "max_price": 15_000_000,
    },
]


# ── Data classes ──────────────────────────────────────────────────────────────
@dataclass
class Listing:
    title:        str
    price:        Optional[float]
    currency:     str
    bedrooms:     Optional[int]
    bathrooms:    Optional[int]
    area_sqm:     Optional[float]
    location:     str
    city:         str
    property_type: str
    agent_name:   Optional[str]
    agent_phone:  Optional[str]
    listing_url:  str
    platform:     str
    scraped_at:   str = field(default_factory=lambda: datetime.utcnow().isoformat())


# ── Helpers ───────────────────────────────────────────────────────────────────
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/122.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}


def _sleep():
    t = random.uniform(*REQUEST_DELAY)
    log.debug("Sleeping %.1fs", t)
    time.sleep(t)


def _clean_price(raw: str) -> Optional[float]:
    """Extract numeric price from a messy string."""
    cleaned = re.sub(r"[^\d.]", "", raw.replace(",", ""))
    try:
        return float(cleaned)
    except ValueError:
        return None


def _extract_number(text: str) -> Optional[int]:
    m = re.search(r"\d+", text)
    return int(m.group()) if m else None


def _make_driver() -> webdriver.Chrome:
    opts = Options()
    if HEADLESS:
        opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--window-size=1920,1080")
    opts.add_argument(f"user-agent={HEADERS['User-Agent']}")
    return webdriver.Chrome(options=opts)


# ── Scrapers ──────────────────────────────────────────────────────────────────

def scrape_aqarmap(search: dict, max_pages: int = MAX_PAGES) -> list[Listing]:
    """
    Scrapes aqarmap.com (Egypt's largest property portal).
    Uses requests + BeautifulSoup for pagination, Selenium for JS-heavy detail pages.
    """
    listings: list[Listing] = []
    city     = search["city"].lower().replace(" ", "-")
    prop     = search["property"]
    base_url = f"https://aqarmap.com.eg/en/for-sale/{prop}/{city}/"

    driver = _make_driver()

    for page in range(1, max_pages + 1):
        url = f"{base_url}?page={page}"
        log.info("Scraping %s (page %d/%d)", url, page, max_pages)
        try:
            driver.get(url)
            WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, ".listing-card, .property-card"))
            )
        except Exception as exc:
            log.warning("Page %d failed to load: %s", page, exc)
            break

        soup = BeautifulSoup(driver.page_source, "html.parser")
        cards = soup.select(".listing-card") or soup.select(".property-card")

        if not cards:
            log.info("No more listings on page %d, stopping.", page)
            break

        for card in cards:
            try:
                title_el = card.select_one("h2, h3, .listing-title, .property-title")
                price_el  = card.select_one(".price, .listing-price, [class*='price']")
                beds_el   = card.select_one("[class*='bed'], [data-stat='bedrooms']")
                baths_el  = card.select_one("[class*='bath'], [data-stat='bathrooms']")
                area_el   = card.select_one("[class*='area'], [class*='size']")
                loc_el    = card.select_one("[class*='location'], [class*='address']")
                link_el   = card.select_one("a[href]")

                price_raw = price_el.get_text(strip=True) if price_el else ""
                currency  = "EGP" if "EGP" in price_raw or "ج.م" in price_raw else "USD"

                listing = Listing(
                    title        = title_el.get_text(strip=True) if title_el else "N/A",
                    price        = _clean_price(price_raw),
                    currency     = currency,
                    bedrooms     = _extract_number(beds_el.get_text()) if beds_el else None,
                    bathrooms    = _extract_number(baths_el.get_text()) if baths_el else None,
                    area_sqm     = _clean_price(area_el.get_text()) if area_el else None,
                    location     = loc_el.get_text(strip=True) if loc_el else search["city"],
                    city         = search["city"],
                    property_type = search["property"],
                    agent_name   = None,
                    agent_phone  = None,
                    listing_url  = "https://aqarmap.com.eg" + link_el["href"] if link_el else url,
                    platform     = "aqarmap",
                )
                listings.append(listing)
            except Exception as exc:
                log.debug("Failed to parse card: %s", exc)

        _sleep()

    driver.quit()
    log.info("Collected %d listings from aqarmap for %s", len(listings), search["city"])
    return listings


def scrape_propertyfinder(search: dict, max_pages: int = MAX_PAGES) -> list[Listing]:
    """
    Scrapes propertyfinder.eg using requests + BeautifulSoup.
    """
    listings: list[Listing] = []
    city     = search["city"].lower().replace(" ", "-")
    prop     = search["property"]

    for page in range(1, max_pages + 1):
        url = f"https://www.propertyfinder.eg/en/search?c=1&t={prop}&l={city}&page={page}"
        log.info("Scraping PropertyFinder page %d …", page)
        try:
            resp = requests.get(url, headers=HEADERS, timeout=15)
            resp.raise_for_status()
        except requests.RequestException as exc:
            log.warning("Request error: %s", exc)
            break

        soup  = BeautifulSoup(resp.text, "html.parser")
        cards = soup.select("[data-testid='property-card'], .card-list__item")

        if not cards:
            break

        for card in cards:
            try:
                title_el = card.select_one("[data-testid='property-card-title'], h2")
                price_el  = card.select_one("[data-testid='property-card-price'], .price")
                loc_el    = card.select_one("[data-testid='property-card-location'], .location")
                beds_el   = card.select_one("[data-testid='property-card-spec-bedroom']")
                baths_el  = card.select_one("[data-testid='property-card-spec-bathroom']")
                area_el   = card.select_one("[data-testid='property-card-spec-area']")
                link_el   = card.select_one("a[href]")

                price_raw = price_el.get_text(strip=True) if price_el else ""
                currency  = "EGP" if "EGP" in price_raw else "USD"

                listing = Listing(
                    title        = title_el.get_text(strip=True) if title_el else "N/A",
                    price        = _clean_price(price_raw),
                    currency     = currency,
                    bedrooms     = _extract_number(beds_el.get_text()) if beds_el else None,
                    bathrooms    = _extract_number(baths_el.get_text()) if baths_el else None,
                    area_sqm     = _clean_price(area_el.get_text()) if area_el else None,
                    location     = loc_el.get_text(strip=True) if loc_el else search["city"],
                    city         = search["city"],
                    property_type = search["property"],
                    agent_name   = None,
                    agent_phone  = None,
                    listing_url  = "https://www.propertyfinder.eg" + link_el["href"] if link_el else url,
                    platform     = "propertyfinder",
                )
                listings.append(listing)
            except Exception as exc:
                log.debug("Card parse error: %s", exc)

        _sleep()

    log.info("Collected %d listings from PropertyFinder for %s", len(listings), search["city"])
    return listings


# ── Export ────────────────────────────────────────────────────────────────────

def to_dataframe(listings: list[Listing]) -> pd.DataFrame:
    col_names = [f.name for f in fields(Listing)]
    rows = [[getattr(l, f) for f in col_names] for l in listings]
    return pd.DataFrame(rows, columns=col_names)


def export_excel(df: pd.DataFrame, filename: str) -> Path:
    OUTPUT_DIR.mkdir(exist_ok=True)
    path = OUTPUT_DIR / filename
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Listings")
        ws = writer.sheets["Listings"]
        for col in ws.columns:
            max_len = max((len(str(c.value)) for c in col if c.value), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 50)
    log.info("Exported %d rows to %s", len(df), path)
    return path


# ── Entry point ───────────────────────────────────────────────────────────────

def main() -> None:
    all_listings: list[Listing] = []

    for search in SEARCH_CONFIGS:
        log.info("=== Search: %s %s in %s ===", search["property"], search["city"], search["country"])
        all_listings.extend(scrape_aqarmap(search))
        all_listings.extend(scrape_propertyfinder(search))

    if not all_listings:
        log.warning("No listings collected.")
        return

    df = to_dataframe(all_listings)

    # Basic cleaning
    df.drop_duplicates(subset=["listing_url"], inplace=True)
    df.sort_values("price", inplace=True)

    timestamp = datetime.utcnow().strftime("%Y%m%d_%H%M")
    export_excel(df, f"real_estate_listings_{timestamp}.xlsx")

    log.info("Done. Total unique listings: %d", len(df))


if __name__ == "__main__":
    main()
