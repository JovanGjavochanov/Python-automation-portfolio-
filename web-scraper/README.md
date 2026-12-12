# Web Scraper to Excel

A Python scraper that collects every book from [books.toscrape.com](https://books.toscrape.com/)
(a public site made for scraping practice) and saves it as a formatted Excel file.
Built as a portfolio sample for web scraping and data extraction work.

## What it does

- Follows pagination through every listing page
- Extracts title, price, star rating (as a number), stock status and the product URL
- Waits between requests and retries failed ones, so it is gentle on the server
- Saves an Excel file with two sheets: all books, and a summary by rating
- Adds filters, a frozen header row and sized columns, so the client can use it straight away
- Saves CSV instead with `-o books.csv`

## How to run

```bash
pip install -r requirements.txt
python books_scraper.py -o books.xlsx            # all 50 pages, about 1,000 books
python books_scraper.py --max-pages 3 -o sample.csv
```

Example console output:

```
Page 1: https://books.toscrape.com/
Page 2: https://books.toscrape.com/catalogue/page-2.html
...
Saved 1000 books to books.xlsx
```

## Tests

The parser is tested offline against a saved page, so it can be checked without internet access:

```bash
python tests/test_parse.py
```

## Adapting it for a client

The site-specific parts are the CSS selectors in `parse_listing()`.
For a new site, those selectors and the `Book` fields change; the paging, retries, delay and Excel export stay the same.
