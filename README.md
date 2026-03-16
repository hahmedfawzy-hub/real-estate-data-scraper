# real-estate-data-scraper

> **Built for a client in the real estate industry** — a property investment consultancy in Cairo needed a way to aggregate and compare listings from multiple portals without manual copy-pasting.

A Python scraper that collects property listings — price, location, bedrooms, bathrooms, area, and agent details — from Egypt's major real-estate portals (Aqarmap, PropertyFinder) and exports clean, analysis-ready data to Excel.

---

## Features

- Scrapes **Aqarmap** (JS-heavy, uses Selenium) and **PropertyFinder** (requests + BeautifulSoup)
- Supports configurable search parameters: city, property type, min bedrooms, max price
- Auto-paginates through results up to a configurable page limit
- Deduplicates listings by URL before export
- Exports to a formatted **Excel workbook** with auto-sized columns
- Human-like random delays to stay below rate limits
- Structured logging throughout

## Tech Stack

| Library | Purpose |
|---|---|
| `selenium` | JS-rendered pages (Aqarmap) |
| `requests` | Static-page requests (PropertyFinder) |
| `BeautifulSoup4` | HTML parsing |
| `pandas` | Data cleaning & deduplication |
| `openpyxl` | Excel export |

## Project Structure

```
real-estate-data-scraper/
├── scraper.py          # All scraping logic + export
├── requirements.txt
└── README.md
```

## Setup

```bash
git clone https://github.com/hahmedfawzy-hub/real-estate-data-scraper.git
cd real-estate-data-scraper
pip install -r requirements.txt
# Also install ChromeDriver matching your Chrome version
```

Edit `SEARCH_CONFIGS` in `scraper.py` to set your target cities and criteria, then:

```bash
python scraper.py
```

Results are saved to `output/real_estate_listings_YYYYMMDD_HHMM.xlsx`.

## Configuration

```python
SEARCH_CONFIGS = [
    {
        "city":     "Cairo",
        "country":  "Egypt",
        "property": "apartment",   # apartment | villa | studio | office
        "min_beds": 2,
        "max_price": 5_000_000,    # EGP
    },
]
MAX_PAGES     = 10       # pages per search
REQUEST_DELAY = (2, 5)   # seconds between requests
HEADLESS      = True     # set False to watch the browser
```

## Output Columns

| Column | Description |
|---|---|
| `title` | Listing headline |
| `price` | Numeric price |
| `currency` | EGP / USD |
| `bedrooms` | Number of bedrooms |
| `bathrooms` | Number of bathrooms |
| `area_sqm` | Size in square metres |
| `location` | Area / neighbourhood |
| `city` | City |
| `property_type` | apartment / villa / etc. |
| `agent_name` | Agent or agency name |
| `listing_url` | Source URL |
| `platform` | aqarmap / propertyfinder |
| `scraped_at` | UTC timestamp |

## Disclaimer

This tool is for personal and research use. Respect each site's Terms of Service and `robots.txt`. Use responsibly.

---

*Developed by [Hamza Ahmed](https://github.com/hahmedfawzy-hub) · Cairo, Egypt*
