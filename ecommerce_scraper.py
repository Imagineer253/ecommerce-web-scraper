"""
E-Commerce Web Scraper
======================
Scrapes product data from https://books.toscrape.com — a legal, sandbox
scraping practice site — and exports results to CSV and Excel.

Author : Sarabjeet C.
Created: 2026-03-20
"""

import sys
import time
import logging
import requests
import pandas as pd
from urllib.parse import urljoin
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Logging configuration
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
BASE_URL      = "https://books.toscrape.com"
CATALOGUE_URL = f"{BASE_URL}/catalogue"
PAGES_TO_SCRAPE = 5          # scrape first N catalogue pages
REQUEST_DELAY   = 1.0        # seconds between HTTP requests (polite crawling)
OUTPUT_CSV      = "books_data.csv"
OUTPUT_XLSX     = "books_data.xlsx"

STAR_MAP = {
    "One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5,
}

SESSION = requests.Session()
SESSION.headers.update({
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
})

# ---------------------------------------------------------------------------
# Helper functions
# ---------------------------------------------------------------------------

def fetch_page(url: str) -> BeautifulSoup | None:
    """
    Fetch a URL and return a BeautifulSoup object.

    Returns None on any network or HTTP error so the caller can skip
    the page gracefully without crashing the whole run.
    """
    try:
        response = SESSION.get(url, timeout=15)
        response.raise_for_status()
        return BeautifulSoup(response.text, "html.parser")
    except requests.exceptions.HTTPError as exc:
        logger.error("HTTP error for %s — %s", url, exc)
    except requests.exceptions.ConnectionError:
        logger.error("Connection failed for %s", url)
    except requests.exceptions.Timeout:
        logger.error("Request timed out for %s", url)
    except requests.exceptions.RequestException as exc:
        logger.error("Unexpected request error for %s — %s", url, exc)
    return None


def parse_star_rating(article_tag: BeautifulSoup) -> int:
    """
    Extract the numeric star rating (1–5) from the article element's
    CSS class list.  Returns 0 when the rating cannot be determined.
    """
    p_tag = article_tag.select_one("p.star-rating")
    if not p_tag:
        return 0
    for css_class in p_tag.get("class", []):
        if css_class in STAR_MAP:
            return STAR_MAP[css_class]
    return 0


def parse_price(article_tag: BeautifulSoup) -> float:
    """
    Return the book price as a float, stripping the £ symbol.
    Returns 0.0 when no price element is found.
    """
    price_tag = article_tag.select_one("p.price_color")
    if not price_tag:
        return 0.0
    raw = price_tag.get_text(strip=True).replace("£", "").replace("Â", "")
    try:
        return float(raw)
    except ValueError:
        return 0.0


def parse_availability(article_tag: BeautifulSoup) -> str:
    """Return availability text ('In stock' / 'Out of stock')."""
    avail_tag = article_tag.select_one("p.availability")
    return avail_tag.get_text(strip=True) if avail_tag else "Unknown"


def scrape_detail_page(detail_url: str) -> dict:
    """
    Visit an individual book page and extract UPC, category, and
    description.  Returns a dict with empty strings on failure.
    """
    empty = {"upc": "", "category": "", "description": ""}
    time.sleep(REQUEST_DELAY)
    soup = fetch_page(detail_url)
    if soup is None:
        return empty

    # ---- UPC from the product information table ----
    upc = ""
    table = soup.select_one("table.table-striped")
    if table:
        for row in table.select("tr"):
            header = row.select_one("th")
            value  = row.select_one("td")
            if header and value and header.get_text(strip=True) == "UPC":
                upc = value.get_text(strip=True)
                break

    # ---- Category from breadcrumb ----
    breadcrumb = soup.select("ul.breadcrumb li")
    category = breadcrumb[-2].get_text(strip=True) if len(breadcrumb) >= 2 else ""

    # ---- Description ----
    desc_tag = soup.select_one("article.product_page > p")
    description = desc_tag.get_text(strip=True) if desc_tag else ""

    return {"upc": upc, "category": category, "description": description}


# ---------------------------------------------------------------------------
# Catalogue page scraper
# ---------------------------------------------------------------------------

def scrape_catalogue_page(page_num: int) -> list[dict]:
    """
    Scrape one catalogue page and return a list of book dicts.

    page_num=1 maps to the site root; subsequent pages use the
    /catalogue/page-N.html URL pattern.
    """
    if page_num == 1:
        url = f"{BASE_URL}/index.html"
    else:
        url = f"{CATALOGUE_URL}/page-{page_num}.html"

    logger.info("Scraping catalogue page %d — %s", page_num, url)
    soup = fetch_page(url)
    if soup is None:
        logger.warning("Skipping page %d (fetch failed)", page_num)
        return []

    books = []
    articles = soup.select("article.product_pod")
    logger.info("  Found %d book listings on page %d", len(articles), page_num)

    for article in articles:
        # Build the absolute URL for the book's detail page.
        # Page 1 hrefs start with "catalogue/"; inner pages use "../slug/".
        href = article.select_one("h3 > a")["href"]
        if href.startswith("catalogue/"):
            detail_url = f"{BASE_URL}/{href}"
        else:
            detail_url = f"{CATALOGUE_URL}/{href.replace('../', '')}"

        title = article.select_one("h3 > a")["title"]
        price = parse_price(article)
        stars = parse_star_rating(article)
        availability = parse_availability(article)

        # Fetch detail page for extra fields
        logger.debug("    Fetching detail: %s", detail_url)
        detail = scrape_detail_page(detail_url)

        books.append({
            "Title":        title,
            "Price (£)":   price,
            "Star Rating":  stars,
            "Availability": availability,
            "Category":     detail["category"],
            "UPC":          detail["upc"],
            "Description":  detail["description"],
        })

    time.sleep(REQUEST_DELAY)   # polite delay between catalogue pages
    return books


# ---------------------------------------------------------------------------
# Excel formatting
# ---------------------------------------------------------------------------

def _thin_border() -> Border:
    thin = Side(style="thin", color="BFBFBF")
    return Border(left=thin, right=thin, top=thin, bottom=thin)


def format_excel(filepath: str) -> None:
    """
    Apply professional formatting to the raw Excel file produced by pandas:
    - Frozen header row with bold white text on a dark teal background
    - Alternating row shading for readability
    - Auto-fitted column widths (capped at 60)
    - Numeric columns right-aligned; text columns left-aligned
    - Thin grid borders throughout
    """
    wb = load_workbook(filepath)
    ws = wb.active
    ws.title = "Books Data"

    HEADER_FILL  = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
    ALT_ROW_FILL = PatternFill("solid", start_color="EBF3FB", end_color="EBF3FB")
    WHITE_FILL   = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")
    HEADER_FONT  = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    CELL_FONT    = Font(name="Arial", size=10)
    border       = _thin_border()

    max_col = ws.max_column
    max_row = ws.max_row

    # Format header row
    for col in range(1, max_col + 1):
        cell = ws.cell(row=1, column=col)
        cell.font      = HEADER_FONT
        cell.fill      = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = border

    ws.row_dimensions[1].height = 28

    # Format data rows
    numeric_cols = set()
    for col in range(1, max_col + 1):
        header_val = ws.cell(row=1, column=col).value or ""
        if "Price" in header_val or "Rating" in header_val:
            numeric_cols.add(col)

    for row in range(2, max_row + 1):
        fill = ALT_ROW_FILL if row % 2 == 0 else WHITE_FILL
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.font   = CELL_FONT
            cell.fill   = fill
            cell.border = border
            if col in numeric_cols:
                cell.alignment = Alignment(horizontal="right", vertical="top")
                if "Price" in (ws.cell(row=1, column=col).value or ""):
                    cell.number_format = '£#,##0.00'
            else:
                cell.alignment = Alignment(
                    horizontal="left", vertical="top", wrap_text=(col == max_col)
                )

    # Auto-fit column widths
    for col in range(1, max_col + 1):
        col_letter = get_column_letter(col)
        max_len = len(str(ws.cell(row=1, column=col).value or ""))
        for row in range(2, min(max_row + 1, 50)):   # sample first 50 rows for speed
            cell_val = ws.cell(row=row, column=col).value
            if cell_val:
                max_len = max(max_len, len(str(cell_val)))
        # Cap width; description column gets a fixed narrower width
        if ws.cell(row=1, column=col).value == "Description":
            ws.column_dimensions[col_letter].width = 45
        else:
            ws.column_dimensions[col_letter].width = min(max_len + 4, 40)

    # Freeze header row
    ws.freeze_panes = "A2"

    # Add a Summary sheet
    _add_summary_sheet(wb, ws, max_row)

    wb.save(filepath)
    logger.info("Excel formatting applied → %s", filepath)


def _add_summary_sheet(wb, data_ws, max_row: int) -> None:
    """Create a Summary sheet with aggregate statistics using Excel formulas."""
    if "Summary" in wb.sheetnames:
        del wb["Summary"]
    ws = wb.create_sheet("Summary", 0)   # insert as first sheet

    HEADER_FILL = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
    LABEL_FILL  = PatternFill("solid", start_color="D6E4F0", end_color="D6E4F0")
    VALUE_FILL  = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")
    H_FONT   = Font(name="Arial", bold=True, color="FFFFFF", size=14)
    LBL_FONT = Font(name="Arial", bold=True, size=11)
    VAL_FONT = Font(name="Arial", size=11)
    border   = _thin_border()
    thin     = Side(style="thin", color="BFBFBF")
    bottom_b = Border(bottom=Side(style="medium", color="1F4E79"))

    # Title banner
    ws.merge_cells("A1:D1")
    title_cell = ws["A1"]
    title_cell.value     = "Books.toscrape.com — Scrape Summary"
    title_cell.font      = H_FONT
    title_cell.fill      = HEADER_FILL
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    data_ref  = f"'Books Data'"
    price_col = "B"          # Price (£) column on the data sheet
    star_col  = "C"          # Star Rating column
    last_row  = max_row

    rows = [
        ("",                  ""),
        ("Metric",            "Value"),
        ("Total Books Scraped",  f"=COUNTA('{data_ref}'!A2:A{last_row})"),
        ("Average Price (£)",    f"=AVERAGE('{data_ref}'!{price_col}2:{price_col}{last_row})"),
        ("Min Price (£)",        f"=MIN('{data_ref}'!{price_col}2:{price_col}{last_row})"),
        ("Max Price (£)",        f"=MAX('{data_ref}'!{price_col}2:{price_col}{last_row})"),
        ("",                  ""),
        ("Rating Distribution",  ""),
        ("⭐ 1 Star",            f"=COUNTIF('{data_ref}'!{star_col}2:{star_col}{last_row},1)"),
        ("⭐⭐ 2 Stars",          f"=COUNTIF('{data_ref}'!{star_col}2:{star_col}{last_row},2)"),
        ("⭐⭐⭐ 3 Stars",        f"=COUNTIF('{data_ref}'!{star_col}2:{star_col}{last_row},3)"),
        ("⭐⭐⭐⭐ 4 Stars",      f"=COUNTIF('{data_ref}'!{star_col}2:{star_col}{last_row},4)"),
        ("⭐⭐⭐⭐⭐ 5 Stars",    f"=COUNTIF('{data_ref}'!{star_col}2:{star_col}{last_row},5)"),
        ("",                  ""),
        ("In Stock",             f"=COUNTIF('{data_ref}'!D2:D{last_row},\"In stock\")"),
        ("Out of Stock",         f"=COUNTIF('{data_ref}'!D2:D{last_row},\"Out of stock\")"),
    ]

    for r_idx, (label, value) in enumerate(rows, start=2):
        label_cell = ws.cell(row=r_idx, column=1, value=label)
        value_cell = ws.cell(row=r_idx, column=2, value=value)

        if label == "Metric":
            for cell in (label_cell, value_cell):
                cell.font   = Font(name="Arial", bold=True, size=11, color="1F4E79")
                cell.fill   = LABEL_FILL
                cell.border = border
                cell.alignment = Alignment(horizontal="center")
        elif label in ("Rating Distribution", ""):
            label_cell.font = Font(name="Arial", bold=True, size=11, italic=True)
        else:
            label_cell.font   = LBL_FONT
            label_cell.fill   = LABEL_FILL
            value_cell.font   = VAL_FONT
            value_cell.fill   = VALUE_FILL
            for cell in (label_cell, value_cell):
                cell.border    = border
                cell.alignment = Alignment(horizontal="left", vertical="center")
            if "Price" in label:
                value_cell.number_format = "£#,##0.00"
                value_cell.alignment     = Alignment(horizontal="right")
            elif "Total" in label or "Star" in label or "Stock" in label:
                value_cell.alignment = Alignment(horizontal="center")

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 18


# ---------------------------------------------------------------------------
# Main entry point
# ---------------------------------------------------------------------------

def main() -> None:
    """
    Orchestrate the full scrape, export, and summary.
    """
    logger.info("=" * 60)
    logger.info("E-Commerce Web Scraper — books.toscrape.com")
    logger.info("Author: Sarabjeet C.")
    logger.info("=" * 60)
    logger.info("Will scrape %d catalogue pages …", PAGES_TO_SCRAPE)

    all_books: list[dict] = []

    for page_num in range(1, PAGES_TO_SCRAPE + 1):
        page_books = scrape_catalogue_page(page_num)
        all_books.extend(page_books)
        logger.info("  Running total: %d books", len(all_books))

    if not all_books:
        logger.error("No data collected. Exiting.")
        return

    df = pd.DataFrame(all_books)

    # ---- Export CSV ----
    df.to_csv(OUTPUT_CSV, index=False, encoding="utf-8-sig")
    logger.info("CSV saved → %s  (%d rows)", OUTPUT_CSV, len(df))

    # ---- Export Excel (raw) then apply formatting ----
    df.to_excel(OUTPUT_XLSX, index=False, sheet_name="Books Data", engine="openpyxl")
    format_excel(OUTPUT_XLSX)
    logger.info("Excel saved → %s", OUTPUT_XLSX)

    # ---- Console summary ----
    # Use UTF-8 writer to safely print unicode on Windows consoles
    out = open(sys.stdout.fileno(), mode="w", encoding="utf-8", closefd=False)

    out.write("\n" + "=" * 60 + "\n")
    out.write("  SCRAPE SUMMARY\n")
    out.write("=" * 60 + "\n")
    out.write(f"  Total books scraped : {len(df)}\n")
    out.write(f"  Average price       : \u00a3{df['Price (\u00a3)'].mean():.2f}\n")
    out.write(f"  Cheapest book       : \u00a3{df['Price (\u00a3)'].min():.2f}\n")
    out.write(f"  Most expensive book : \u00a3{df['Price (\u00a3)'].max():.2f}\n")
    out.write("\n")
    out.write("  Star Rating Distribution:\n")
    rating_counts = df["Star Rating"].value_counts().sort_index()
    for stars, count in rating_counts.items():
        bar = "\u2605" * stars + "\u2606" * (5 - stars)
        out.write(f"    {bar}  ({stars} star{'s' if stars != 1 else ''}) : {count} books\n")
    out.write("\n")
    out.write("  Availability:\n")
    for status, count in df["Availability"].value_counts().items():
        out.write(f"    {status:<18}: {count}\n")
    out.write("\n")
    out.write("  Top 5 Categories by Book Count:\n")
    top_cats = df["Category"].value_counts().head(5)
    for cat, count in top_cats.items():
        out.write(f"    {cat:<22}: {count}\n")
    out.write("=" * 60 + "\n")
    out.write(f"\n  Output files:\n")
    out.write(f"    - {OUTPUT_CSV}\n")
    out.write(f"    - {OUTPUT_XLSX}\n")
    out.write("\n")
    out.flush()


if __name__ == "__main__":
    main()
