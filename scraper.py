"""
Books Scraper
-------------
Scrapes every book from https://books.toscrape.com (a sandbox site built for
scraping practice), cleans the data with pandas, and exports a formatted
Excel report with a data sheet and a summary sheet.

Usage:
    python scraper.py                      # scrape all categories
    python scraper.py --categories Travel Poetry
    python scraper.py --delay 1 --output my_books.xlsx

Author: Muhammad Salama
"""

import argparse
import logging
import time
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE_URL = "https://books.toscrape.com/"
RATING_MAP = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
PLACEHOLDER_CATEGORIES = ["Add a comment", "Default"]
HEADERS = {"User-Agent": "Mozilla/5.0 (BooksScraper portfolio project)"}

logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)s  %(message)s")
log = logging.getLogger("scraper")


# ---------------------------------------------------------------- networking
def make_session() -> requests.Session:
    """HTTP session with automatic retries on temporary errors."""
    session = requests.Session()
    retry = Retry(total=3, backoff_factor=1, status_forcelist=[429, 500, 502, 503, 504])
    session.mount("https://", HTTPAdapter(max_retries=retry))
    session.headers.update(HEADERS)
    return session


def get_soup(session: requests.Session, url: str, delay: float) -> BeautifulSoup:
    response = session.get(url, timeout=15)
    response.raise_for_status()
    response.encoding = "utf-8"  # the site is UTF-8; avoids the "Â£" bug
    time.sleep(delay)  # be polite to the server
    return BeautifulSoup(response.text, "html.parser")


# ------------------------------------------------------------------- parsing
def parse_categories(soup: BeautifulSoup, base_url: str) -> dict:
    """Return {category name: category url} from the sidebar."""
    links = soup.select("div.side_categories ul li ul li a")
    return {a.get_text(strip=True): urljoin(base_url, a["href"]) for a in links}


def parse_books(soup: BeautifulSoup, page_url: str, category: str) -> list:
    """Extract every book card on a listing page."""
    books = []
    for card in soup.select("article.product_pod"):
        link = card.select_one("h3 a")
        rating_tag = card.select_one("p.star-rating")
        rating_word = next((c for c in rating_tag["class"] if c != "star-rating"), None)
        books.append({
            "Title": link["title"],
            "Category": category,
            "Price": card.select_one("p.price_color").get_text(strip=True),
            "Rating": RATING_MAP.get(rating_word),
            "Availability": card.select_one("p.availability").get_text(strip=True),
            "URL": urljoin(page_url, link["href"]),
            "Image": urljoin(page_url, card.select_one("img")["src"]),
        })
    return books


def next_page_url(soup: BeautifulSoup, page_url: str):
    nxt = soup.select_one("li.next a")
    return urljoin(page_url, nxt["href"]) if nxt else None


def scrape(categories_filter=None, delay: float = 0.5) -> list:
    session = make_session()
    home = get_soup(session, BASE_URL, delay)
    categories = parse_categories(home, BASE_URL)

    if categories_filter:
        wanted = {c.lower() for c in categories_filter}
        categories = {k: v for k, v in categories.items() if k.lower() in wanted}
        if not categories:
            raise SystemExit("None of the requested categories exist on the site.")

    all_books = []
    for i, (name, url) in enumerate(categories.items(), 1):
        log.info("[%d/%d] Category: %s", i, len(categories), name)
        page_url = url
        while page_url:
            try:
                soup = get_soup(session, page_url, delay)
            except requests.RequestException as exc:
                log.warning("Skipping %s (%s)", page_url, exc)
                break
            all_books.extend(parse_books(soup, page_url, name))
            page_url = next_page_url(soup, page_url)
    log.info("Scraped %d books.", len(all_books))
    return all_books


# ------------------------------------------------------------------ cleaning
def clean(books: list) -> pd.DataFrame:
    df = pd.DataFrame(books)
    if df.empty:
        return df
    df["Price"] = (
        df["Price"].str.replace(r"[^\d.]", "", regex=True).astype(float)
    )
    df["In Stock"] = df["Availability"].str.contains("In stock", case=False)
    df = df.drop(columns="Availability")
    df["Title"] = df["Title"].str.strip()
    # The site files many books under placeholder categories; group them clearly.
    df["Category"] = df["Category"].replace(PLACEHOLDER_CATEGORIES, "Uncategorized")
    df = df.drop_duplicates(subset="URL")
    df = df.sort_values(["Category", "Title"]).reset_index(drop=True)
    return df[["Title", "Category", "Price", "Rating", "In Stock", "URL", "Image"]]


def build_summary(df: pd.DataFrame) -> pd.DataFrame:
    summary = (
        df.groupby("Category")
        .agg(Books=("Title", "count"),
             Avg_Price=("Price", "mean"),
             Min_Price=("Price", "min"),
             Max_Price=("Price", "max"),
             Avg_Rating=("Rating", "mean"))
        .round(2)
        .sort_values("Books", ascending=False)
        .reset_index()
    )
    summary.columns = ["Category", "Books", "Avg Price (£)", "Min Price (£)",
                       "Max Price (£)", "Avg Rating"]
    return summary


# ------------------------------------------------------------------- export
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")


def style_sheet(ws, money_cols=(), widths=None):
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col_idx, column in enumerate(ws.columns, 1):
        letter = get_column_letter(col_idx)
        longest = max(len(str(c.value)) if c.value is not None else 0 for c in column[1:]) if len(column) > 1 else 0
        header_width = len(str(column[0].value)) + 6  # room for the filter arrow
        ws.column_dimensions[letter].width = min(max(longest + 2, header_width), (widths or {}).get(letter, 60))
        header = column[0].value
        for c in column[1:]:
            if header in money_cols:
                c.number_format = '"£"#,##0.00'
            elif header in ("URL", "Image") and c.value:
                c.hyperlink = c.value
                c.style = "Hyperlink"
            if header in ("Rating", "In Stock"):
                c.alignment = Alignment(horizontal="center")


def export(df: pd.DataFrame, path: str):
    summary = build_summary(df)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Books", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False)
        style_sheet(writer.sheets["Books"], money_cols={"Price"}, widths={"A": 50, "F": 45, "G": 45})
        style_sheet(writer.sheets["Summary"],
                    money_cols={"Avg Price (£)", "Min Price (£)", "Max Price (£)"})
    log.info("Saved %d books to %s", len(df), path)


# --------------------------------------------------------------------- main
def main():
    parser = argparse.ArgumentParser(description="Scrape books.toscrape.com into Excel.")
    parser.add_argument("--categories", nargs="*", help="Only these categories (default: all)")
    parser.add_argument("--delay", type=float, default=0.5, help="Seconds between requests")
    parser.add_argument("--output", default="books.xlsx", help="Output Excel file")
    args = parser.parse_args()

    df = clean(scrape(args.categories, args.delay))
    if df.empty:
        raise SystemExit("No books scraped.")
    export(df, args.output)


if __name__ == "__main__":
    main()
