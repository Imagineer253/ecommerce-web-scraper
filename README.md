# E-Commerce Web Scraper

A professional Python web scraper that extracts product data from [Books to Scrape](https://books.toscrape.com) — a legal, sandbox e-commerce site built specifically for scraping practice. Results are exported to both **CSV** and a formatted **Excel workbook** with a built-in summary dashboard.

---

## Features

- **Multi-page scraping** — crawls across configurable number of catalogue pages (default: 5)
- **Rich data extraction** — title, price, star rating, availability, category, UPC, and description
- **Detail page crawling** — follows each product link to extract UPC, category breadcrumb, and full description
- **Polite crawling** — 1-second delay between requests with a proper `User-Agent` header
- **Robust error handling** — per-request try/except with graceful skip on failure; full logging to console
- **CSV export** — clean UTF-8 encoded CSV ready for database import or further analysis
- **Excel export** — professionally formatted `.xlsx` with:
  - Frozen, colour-coded header row
  - Alternating row shading
  - Auto-fitted column widths
  - Currency number formatting
  - Separate **Summary sheet** with aggregate stats (total books, avg/min/max price, rating distribution, stock availability) all driven by Excel formulas
- **Console summary** — instant stats printed at the end of each run

---

## Tech Stack

| Library        | Purpose                                  |
|----------------|------------------------------------------|
| `requests`     | HTTP requests with session management    |
| `BeautifulSoup4` | HTML parsing                           |
| `pandas`       | Data manipulation and CSV/Excel export   |
| `openpyxl`     | Excel workbook formatting and styling    |
| `lxml`         | Fast HTML/XML parser backend             |

---

## Project Structure

```
e-commerce-webscraper/
├── ecommerce_scraper.py   # Main scraper script
├── requirements.txt       # Python dependencies
├── README.md              # This file
├── books_data.csv         # Output: raw CSV (generated on run)
└── books_data.xlsx        # Output: formatted Excel workbook (generated on run)
```

---

## Setup Instructions

### 1. Clone / download the project

```bash
git clone https://github.com/Imagineer253/ecommerce-web-scraper.git
cd ecommerce-web-scraper
```

### 2. (Recommended) Create a virtual environment

```bash
python -m venv venv

# Windows
venv\Scripts\activate

# macOS / Linux
source venv/bin/activate
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

---

## Usage

Run the scraper with a single command:

```bash
python ecommerce_scraper.py
```

To change the number of pages scraped, edit the constant near the top of the script:

```python
PAGES_TO_SCRAPE = 5   # change to any value between 1 and 50
```

Each catalogue page contains **20 books**, so 5 pages = ~100 books scraped.

---

## Sample Output

### Console summary (end of run)

```
============================================================
  SCRAPE SUMMARY
============================================================
  Total books scraped : 100
  Average price       : £35.06
  Cheapest book       : £10.00
  Most expensive book : £59.69

  Star Rating Distribution:
    ★☆☆☆☆  (1 star)  : 22 books
    ★★☆☆☆  (2 stars) : 18 books
    ★★★☆☆  (3 stars) : 20 books
    ★★★★☆  (4 stars) : 18 books
    ★★★★★  (5 stars) : 22 books

  Availability:
    In stock          : 96
    Out of stock      : 4
============================================================
```

### CSV (`books_data.csv`)

| Title | Price (£) | Star Rating | Availability | Category | UPC | Description |
|-------|-----------|-------------|--------------|----------|-----|-------------|
| A Light in the Attic | 51.77 | 3 | In stock | Poetry | a897fe39b1053632 | It's hard to... |
| Tipping the Velvet | 53.74 | 1 | In stock | Historical Fiction | 90fa61229261140a | A book about... |
| ... | ... | ... | ... | ... | ... | ... |

### Excel Workbook (`books_data.xlsx`)

- **Sheet 1 — Summary**: Dark teal header, metric cards with live Excel formulas, rating distribution table
- **Sheet 2 — Books Data**: Frozen header row, alternating blue/white row shading, currency-formatted price column, auto-fitted columns

---

## Configuration

All configurable constants are at the top of `ecommerce_scraper.py`:

| Constant         | Default | Description                              |
|------------------|---------|------------------------------------------|
| `PAGES_TO_SCRAPE` | `5`    | Number of catalogue pages to scrape     |
| `REQUEST_DELAY`  | `1.0`   | Delay in seconds between requests       |
| `OUTPUT_CSV`     | `books_data.csv`  | CSV output filename             |
| `OUTPUT_XLSX`    | `books_data.xlsx` | Excel output filename           |

---

## Legal & Ethical Notes

- **books.toscrape.com** is a purpose-built scraping sandbox — scraping it is explicitly encouraged.
- The scraper uses a 1-second delay and proper `User-Agent` to avoid overwhelming the server.
- Do **not** point this scraper at sites without verifying their `robots.txt` and terms of service.

---

## Author

**Sarabjeet C.**
Web Scraping & Data Extraction Portfolio Project
