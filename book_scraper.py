import argparse
import csv
from pathlib import Path
import time
from urllib.parse import urljoin
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
import requests


def parse_args():
    parser = argparse.ArgumentParser(description="Scrape book data")
    parser.add_argument("output_dir", help="Required folder for output files.")
    parser.add_argument(
        "--pages", type=int, default=None, help="Optional page limit."
    )
    return parser.parse_args()


def parse_gbp_price(raw_price):
    if not raw_price:
        return None
    cleaned = raw_price.replace("£", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return None


def main():
    args = parse_args()
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    csv_path = output_dir / "book_scraped.csv"
    xlsx_path = output_dir / "book_scraped.xlsx"
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (X11; Linux x86_64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/124.0.0.0 Safari/537.36"
        )
    }
    csv_file = open(csv_path, "w", newline="", encoding="utf-8")
    csv_writer = csv.writer(csv_file)
    csv_writer.writerow(
        ["book_name", "book_price", "book_rating", "book_availability"]
    )

    wb = Workbook()
    ws = wb.active
    ws.append(["book_name", "book_price", "book_rating", "book_availability"])
    pages_scraped = 0

    url = "https://books.toscrape.com/"
    try:
        while url:
            try:
                response = requests.get(url, headers=headers, timeout=15)
                response.raise_for_status()
            except (
                    requests.exceptions.ConnectionError,
                    requests.exceptions.Timeout,
            ) as e:
                print(f"Network/connection error while fetching {url}: {e}")
                break
            except requests.exceptions.RequestException as e:
                print(f"Request error while fetching {url}: {e}")
                break

            soup = BeautifulSoup(response.content, "lxml")

            book_selector = soup.find_all("article", class_="product_pod")
            for book in book_selector:
                try:
                    book_name = book.find("h3").a.get("title")
                except (AttributeError, TypeError, KeyError):
                    book_name = None

                try:
                    raw_price = (
                        book.find("div", class_="product_price")
                        .find("p", class_="price_color")
                        .text.strip()
                    )
                    book_price = parse_gbp_price(raw_price)
                except (AttributeError, TypeError):
                    book_price = None

                try:
                    book_rating = book.find("p").get("class")[1]
                except (AttributeError, TypeError, IndexError):
                    book_rating = None

                try:
                    book_availability = book.find(
                        "p", class_="instock availability"
                    ).text.strip()
                except (AttributeError, TypeError):
                    book_availability = None

                row = [book_name, book_price, book_rating, book_availability]
                csv_writer.writerow(row)
                ws.append(row)
            pages_scraped += 1
            if args.pages is not None and pages_scraped >= args.pages:
                break
            next_li = soup.find("li", class_="next")
            if next_li and next_li.a and next_li.a.get("href"):
                url = urljoin(response.url, next_li.a["href"])
                time.sleep(1)
            else:
                url = None
        ws.column_dimensions["A"].width = 45
        ws.column_dimensions["B"].width = 12
        ws.column_dimensions["C"].width = 12
        ws.column_dimensions["D"].width = 17
        for cell in ws["A"]:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        for cell in ws[1]:
            cell.font = Font(bold=True)
        for cell in ws["B"][1:]:
            if isinstance(cell.value, (int, float)):
                cell.number_format = "£#,##0.00"
                cell.alignment = Alignment(horizontal="left")
        ws.freeze_panes = "A2"
        wb.save(xlsx_path)
    finally:
        csv_file.close()


if __name__ == "__main__":
    main()
