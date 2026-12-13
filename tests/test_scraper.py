"""Unit tests for the books catalog scraper and Excel exporter."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from bs4 import BeautifulSoup
from openpyxl import load_workbook

import scraper


SAMPLE_PAGE_HTML = """
<html>
  <body>
    <article class="product_pod">
      <p class="star-rating Three"></p>
      <h3>
        <a href="catalogue/a-light-in-the-attic_1000/index.html" title="A Light in the Attic (Full Title)">
          A Light in the Attic...
        </a>
      </h3>
      <p class="price_color">Â£51.77</p>
      <p class="availability">
        In stock
      </p>
    </article>
    <article class="product_pod">
      <p class="star-rating Invalid"></p>
      <h3><a href="broken.html" title="Broken Book">Broken Book</a></h3>
      <p class="price_color">£10.00</p>
    </article>
  </body>
</html>
"""


class ScraperTests(unittest.TestCase):
    """Tests covering URL building, HTML parsing, and Excel styling."""

    def test_build_page_url(self) -> None:
        self.assertEqual(scraper.build_page_url(1), "https://books.toscrape.com/")
        self.assertEqual(
            scraper.build_page_url(2),
            "https://books.toscrape.com/catalogue/page-2.html",
        )
        with self.assertRaises(ValueError):
            scraper.build_page_url(0)

    def test_parse_price(self) -> None:
        self.assertAlmostEqual(scraper.parse_price("£51.77"), 51.77)
        self.assertAlmostEqual(scraper.parse_price("Â£19.95"), 19.95)
        with self.assertRaises(ValueError):
            scraper.parse_price("Free")

    def test_parse_star_rating(self) -> None:
        for word, expected in [("One", 1), ("Two", 2), ("Three", 3), ("Four", 4), ("Five", 5)]:
            soup = BeautifulSoup(
                f'<article class="product_pod"><p class="star-rating {word}"></p></article>',
                "html.parser",
            )
            card = soup.select_one("article.product_pod")
            assert card is not None
            self.assertEqual(scraper.parse_star_rating(card), expected)

        bad_soup = BeautifulSoup('<article class="product_pod"></article>', "html.parser")
        bad_card = bad_soup.select_one("article.product_pod")
        assert bad_card is not None
        with self.assertRaises(ValueError):
            scraper.parse_star_rating(bad_card)

    def test_parse_catalog_page_extracts_valid_records(self) -> None:
        records = scraper.parse_catalog_page(SAMPLE_PAGE_HTML, "https://books.toscrape.com/")
        self.assertEqual(len(records), 1)
        record = records[0]
        self.assertEqual(record.title, "A Light in the Attic (Full Title)")
        self.assertAlmostEqual(record.price_gbp, 51.77)
        self.assertEqual(record.star_rating, 3)
        self.assertEqual(record.availability, "In stock")
        self.assertEqual(
            record.product_url,
            "https://books.toscrape.com/catalogue/a-light-in-the-attic_1000/index.html",
        )

    def test_export_to_excel_writes_formatted_workbook(self) -> None:
        books = [
            scraper.BookRecord(
                title="Sample Book",
                price_gbp=24.5,
                star_rating=4,
                availability="In stock",
                product_url="https://books.toscrape.com/catalogue/sample_1/index.html",
            )
        ]
        with tempfile.TemporaryDirectory() as tmp_dir:
            output_file = Path(tmp_dir) / "nested" / "catalog.xlsx"
            saved = scraper.export_to_excel(books, output_file)
            self.assertTrue(saved.exists())

            wb = load_workbook(saved)
            ws = wb.active
            self.assertEqual(ws.title, "Books Catalog")
            self.assertEqual(ws.freeze_panes, "A2")
            self.assertEqual(ws.auto_filter.ref, "A1:E2")
            self.assertEqual(ws["A2"].value, "Sample Book")
            self.assertEqual(ws["B2"].value, 24.5)
            self.assertEqual(ws["B2"].number_format, "£0.00")
            self.assertEqual(ws["C2"].value, 4)
            self.assertEqual(
                ws["E2"].hyperlink.target,
                "https://books.toscrape.com/catalogue/sample_1/index.html",
            )


if __name__ == "__main__":
    unittest.main()
