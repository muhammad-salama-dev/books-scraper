# 📚 Books Scraper: Web Scraping to Excel Report

A Python web scraper that collects **every book (~1,000)** from
[books.toscrape.com](https://books.toscrape.com) across all 50 categories,
cleans the data, and exports a **ready-to-use Excel report**.

## Features

- Scrapes all categories automatically, following pagination
- Extracts title, category, price, star rating, stock status, product URL and image URL
- Cleans data: converts prices to numbers, ratings to 1–5, removes duplicates,
  and merges the site's placeholder categories ("Add a comment", "Default") into "Uncategorized"
- Exports a formatted Excel file with two sheets:
  - **Books**: the full dataset with filters, frozen header, currency format and clickable links
  - **Summary**: book count, average/min/max price and average rating per category
- Polite scraping: delay between requests and automatic retries on errors
- Command-line options to choose categories, delay and output file

## Tech Stack

Python · Requests · BeautifulSoup · pandas · openpyxl

## How to Run

```bash
pip install -r requirements.txt

# Scrape everything
python scraper.py

# Only some categories
python scraper.py --categories Travel Poetry Mystery

# Custom delay and output file
python scraper.py --delay 1 --output books_report.xlsx
```

## Output Example

| Title | Category | Price | Rating | In Stock |
|---|---|---|---|---|
| It's Only the Himalayas | Travel | £45.17 | 2 | ✓ |

## Use Cases

The same approach works for real client needs such as:
- Collecting product names and prices from e-commerce stores
- Monitoring competitor prices
- Building lead lists from public business directories

---
Built by **Muhammad Salama**. Available for web scraping, data entry and automation projects.
