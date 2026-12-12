#!/usr/bin/env python3
"""Scrape every book from books.toscrape.com into a formatted Excel file.

books.toscrape.com is a public sandbox built for practising web scraping,
so this sample is safe to run and share.

Collects: title, price, star rating, stock status and URL,
following pagination across all pages, with polite delays and retries.

Usage:
  python books_scraper.py -o books.xlsx
  python books_scraper.py --max-pages 3 -o sample.csv
"""
from __future__ import annotations

import argparse
import sys
import time
from dataclasses import dataclass, asdict
from pathlib import Path
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup

BASE_URL = "https://books.toscrape.com/"
RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
HEADERS = {"User-Agent": "portfolio-scraper/1.0 (practice project)"}


@dataclass
class Book:
    title: str
    price_gbp: float
    rating: int
    in_stock: bool
    url: str


def fetch(session: requests.Session, url: str, retries: int = 3) -> str:
    for attempt in range(1, retries + 1):
        try:
            response = session.get(url, headers=HEADERS, timeout=15)
            response.raise_for_status()
            response.encoding = "utf-8"
            return response.text
        except requests.RequestException as error:
            if attempt == retries:
                raise
            wait = 2 * attempt
            print(f"  retry {attempt} for {url} in {wait}s ({error})")
            time.sleep(wait)
    raise RuntimeError("unreachable")


def parse_listing(html: str, page_url: str) -> tuple[list[Book], str | None]:
    """Return the books on one listing page and the next page's URL."""
    soup = BeautifulSoup(html, "html.parser")
    books = []
    for card in soup.select("article.product_pod"):
        link = card.select_one("h3 a")
        rating_class = card.select_one("p.star-rating")["class"]
        rating_word = next((c for c in rating_class if c in RATINGS), "Zero")
        price_text = card.select_one("p.price_color").get_text(strip=True)
        stock_text = card.select_one("p.availability").get_text(strip=True)
        books.append(
            Book(
                title=link["title"],
                price_gbp=float("".join(ch for ch in price_text if ch.isdigit() or ch == ".")),
                rating=RATINGS.get(rating_word, 0),
                in_stock="In stock" in stock_text,
                url=urljoin(page_url, link["href"]),
            )
        )
    next_link = soup.select_one("li.next a")
    return books, urljoin(page_url, next_link["href"]) if next_link else None


def scrape(max_pages: int | None, delay: float) -> list[Book]:
    session = requests.Session()
    url: str | None = BASE_URL
    all_books: list[Book] = []
    page = 0
    while url and (max_pages is None or page < max_pages):
        page += 1
        print(f"Page {page}: {url}")
        books, url = parse_listing(fetch(session, url), url)
        all_books.extend(books)
        time.sleep(delay)  # be polite to the server
    return all_books


def save(books: list[Book], output: Path) -> None:
    df = pd.DataFrame(asdict(b) for b in books)
    if output.suffix.lower() == ".csv":
        df.to_csv(output, index=False)
        return
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Books")
        summary = (
            df.groupby("rating")
            .agg(books=("title", "count"), avg_price_gbp=("price_gbp", "mean"))
            .round(2)
            .reset_index()
        )
        summary.to_excel(writer, index=False, sheet_name="Summary by rating")
        for sheet in writer.sheets.values():
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions
            for column in sheet.columns:
                width = max(len(str(cell.value or "")) for cell in column) + 2
                sheet.column_dimensions[column[0].column_letter].width = min(width, 60)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("-o", "--output", type=Path, default=Path("books.xlsx"), help=".xlsx or .csv")
    parser.add_argument("--max-pages", type=int, default=None, help="stop after this many pages")
    parser.add_argument("--delay", type=float, default=1.0, help="seconds between requests")
    args = parser.parse_args(argv)

    books = scrape(args.max_pages, args.delay)
    save(books, args.output)
    print(f"Saved {len(books)} books to {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
