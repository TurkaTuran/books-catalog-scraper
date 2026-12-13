"""Production scraper for books.toscrape.com exporting styled Excel catalogs."""

from __future__ import annotations

import argparse
import logging
import re
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Sequence
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup, Tag
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_URL = "https://books.toscrape.com/"
DEFAULT_PAGES = 3
DEFAULT_OUTPUT = Path("books_catalog.xlsx")
REQUEST_TIMEOUT_SECONDS = 15
POLITE_DELAY_SECONDS = 1.0

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}

RATING_MAP: dict[str, int] = {
    "One": 1,
    "Two": 2,
    "Three": 3,
    "Four": 4,
    "Five": 5,
}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)


@dataclass(frozen=True, slots=True)
class BookRecord:
    """Structured product record extracted from a catalog listing."""

    title: str
    price_gbp: float
    star_rating: int
    availability: str
    product_url: str


def build_page_url(page_number: int) -> str:
    """Return the catalog URL for a 1-indexed page number."""
    if page_number < 1:
        raise ValueError("page_number must be >= 1")
    if page_number == 1:
        return BASE_URL
    return urljoin(BASE_URL, f"catalogue/page-{page_number}.html")


def parse_price(raw_price: str) -> float:
    """Extract a numeric GBP price from text such as '£51.77' or 'Â£51.77'."""
    match = re.search(r"\d+(?:\.\d+)?", raw_price)
    if not match:
        raise ValueError(f"Unable to parse numeric price from: {raw_price!r}")
    return float(match.group())


def parse_star_rating(card: Tag) -> int:
    """Convert the star-rating CSS class ('One'..'Five') into an integer 1..5."""
    rating_el = card.select_one("p.star-rating")
    if rating_el is None:
        raise ValueError("Missing star-rating element")

    for css_class in rating_el.get("class", []):
        if css_class in RATING_MAP:
            return RATING_MAP[css_class]

    raise ValueError(f"Unrecognized star-rating classes: {rating_el.get('class')}")


def parse_book_card(card: Tag, page_url: str) -> BookRecord:
    """Parse a single <article class='product_pod'> element into a BookRecord."""
    title_link = card.select_one("h3 a")
    if title_link is None:
        raise ValueError("Missing title link element")

    # The anchor's 'title' attribute stores the full untruncated title.
    title = (title_link.get("title") or title_link.get_text(strip=True)).strip()
    href = title_link.get("href")
    if not title or not href:
        raise ValueError("Book card is missing title or href")

    price_el = card.select_one("p.price_color")
    if price_el is None:
        raise ValueError(f"Missing price element for {title!r}")
    price_gbp = parse_price(price_el.get_text(strip=True))

    star_rating = parse_star_rating(card)

    availability_el = card.select_one("p.availability")
    availability = (
        availability_el.get_text(" ", strip=True)
        if availability_el is not None
        else "Unknown"
    )

    product_url = urljoin(page_url, str(href))

    return BookRecord(
        title=title,
        price_gbp=price_gbp,
        star_rating=star_rating,
        availability=availability,
        product_url=product_url,
    )


def fetch_page_html(session: requests.Session, url: str) -> str:
    """Fetch HTML for a single page with UTF-8 decoding and status validation."""
    response = session.get(url, timeout=REQUEST_TIMEOUT_SECONDS)
    response.raise_for_status()
    response.encoding = "utf-8"
    return response.text


def parse_catalog_page(html: str, page_url: str) -> list[BookRecord]:
    """Extract all valid BookRecord items from a catalog HTML page."""
    soup = BeautifulSoup(html, "html.parser")
    cards = soup.select("article.product_pod")
    records: list[BookRecord] = []

    for index, card in enumerate(cards, start=1):
        try:
            records.append(parse_book_card(card, page_url))
        except ValueError as exc:
            logger.warning("Skipping malformed item #%d on %s: %s", index, page_url, exc)

    return records


def scrape_books(
    pages: int = DEFAULT_PAGES,
    delay_seconds: float = POLITE_DELAY_SECONDS,
) -> list[BookRecord]:
    """Scrape the first `pages` catalog pages from books.toscrape.com."""
    all_books: list[BookRecord] = []

    with requests.Session() as session:
        session.headers.update(HEADERS)

        for page_num in range(1, pages + 1):
            page_url = build_page_url(page_num)
            logger.info("Fetching page %d/%d: %s", page_num, pages, page_url)

            try:
                html = fetch_page_html(session, page_url)
            except requests.RequestException as exc:
                logger.error("Failed to fetch page %d (%s): %s", page_num, page_url, exc)
                continue

            page_books = parse_catalog_page(html, page_url)
            logger.info("Extracted %d books from page %d", len(page_books), page_num)
            all_books.extend(page_books)

            if page_num < pages and delay_seconds > 0:
                time.sleep(delay_seconds)

    return all_books


def export_to_excel(books: Iterable[BookRecord], output_path: Path) -> Path:
    """Write scraped book records to a formatted Excel workbook."""
    book_list = list(books)
    if not book_list:
        raise ValueError("No book records available to export.")

    wb = Workbook()
    ws = wb.active
    ws.title = "Books Catalog"

    headers = [
        "Book Title",
        "Price (GBP)",
        "Star Rating",
        "Availability",
        "Product URL",
    ]
    ws.append(headers)

    # Style header row: bold white text on dark slate background.
    header_fill = PatternFill(fill_type="solid", start_color="1F2937", end_color="1F2937")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_alignment = Alignment(horizontal="left", vertical="center")
    thin_border_side = Side(style="thin", color="E5E7EB")
    cell_border = Border(
        left=thin_border_side,
        right=thin_border_side,
        top=thin_border_side,
        bottom=thin_border_side,
    )

    ws.row_dimensions[1].height = 26
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = cell_border

    zebra_fill = PatternFill(fill_type="solid", start_color="F9FAFB", end_color="F9FAFB")
    body_font = Font(name="Calibri", size=10, color="111827")
    link_font = Font(name="Calibri", size=10, color="2563EB", underline="single")

    for row_idx, book in enumerate(book_list, start=2):
        ws.append(
            [
                book.title,
                book.price_gbp,
                book.star_rating,
                book.availability,
                book.product_url,
            ]
        )
        ws.row_dimensions[row_idx].height = 20

        is_even = row_idx % 2 == 0
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            cell.border = cell_border
            if is_even:
                cell.fill = zebra_fill

            if col_idx == 2:
                cell.number_format = "£0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx == 3:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 5:
                cell.hyperlink = book.product_url
                cell.font = link_font
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Freeze top header row and enable filter dropdowns for easy analysis.
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(book_list) + 1}"

    # Auto-adjust column widths based on cell values with comfortable padding.
    for col_idx in range(1, len(headers) + 1):
        column_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, len(book_list) + 2):
            value = ws.cell(row=row_idx, column=col_idx).value
            if value is None:
                continue
            formatted_len = len(f"£{value:.2f}") if col_idx == 2 and row_idx > 1 else len(str(value))
            if formatted_len > max_len:
                max_len = formatted_len
        ws.column_dimensions[column_letter].width = min(max(max_len + 4, 12), 75)

    if output_path.parent != Path("."):
        output_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        wb.save(output_path)
    except OSError as exc:
        raise OSError(
            f"Could not save Excel file to {output_path}. "
            "Ensure the file is not open in another program."
        ) from exc

    return output_path


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    """Parse command-line options for the catalog scraper."""
    parser = argparse.ArgumentParser(
        description="Scrape books.toscrape.com listings and export a styled Excel workbook."
    )
    parser.add_argument(
        "--pages",
        type=int,
        default=DEFAULT_PAGES,
        help=f"Number of catalog pages to scrape (default: {DEFAULT_PAGES}).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUTPUT,
        help=f"Destination Excel file path (default: {DEFAULT_OUTPUT}).",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=POLITE_DELAY_SECONDS,
        help=f"Polite delay in seconds between requests (default: {POLITE_DELAY_SECONDS}).",
    )
    args = parser.parse_args(argv)
    if args.pages < 1:
        parser.error("--pages must be >= 1")
    if args.delay < 0:
        parser.error("--delay must be >= 0")
    return args


def main(argv: Sequence[str] | None = None) -> int:
    """Run the scraping pipeline and export the styled Excel catalog."""
    args = parse_args(argv)
    logger.info("Starting catalog scrape (first %d pages)...", args.pages)
    books = scrape_books(pages=args.pages, delay_seconds=args.delay)

    if not books:
        logger.error("No books were scraped. Exiting without creating %s.", args.output)
        return 1

    try:
        saved_path = export_to_excel(books, args.output)
    except (ValueError, OSError) as exc:
        logger.error("Export failed: %s", exc)
        return 1

    logger.info("Successfully exported %d books to %s", len(books), saved_path.resolve())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
