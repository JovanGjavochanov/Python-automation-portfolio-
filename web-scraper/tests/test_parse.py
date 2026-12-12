"""Offline test: parse a saved listing page without touching the network."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from books_scraper import parse_listing, save  # noqa: E402

HTML = (Path(__file__).parent / "sample_page.html").read_text(encoding="utf-8")


def test_parse_listing(tmp_path=None):
    books, next_url = parse_listing(HTML, "https://books.toscrape.com/")
    assert len(books) == 2
    assert books[0].title == "A Light in the Attic"
    assert books[0].price_gbp == 51.77
    assert books[0].rating == 3
    assert books[0].in_stock is True
    assert books[0].url == "https://books.toscrape.com/catalogue/a-light-in-the-attic_1000/index.html"
    assert books[1].rating == 1 and books[1].in_stock is False and books[1].price_gbp == 53.74
    assert next_url == "https://books.toscrape.com/catalogue/page-2.html"


if __name__ == "__main__":
    test_parse_listing()
    print("all tests passed")
