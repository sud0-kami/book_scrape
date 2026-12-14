# Book Scraper

Scrapes every book from [books.toscrape.com](https://books.toscrape.com) (a practice site made for scraping) and saves the data as a CSV and a formatted Excel file.

## Setup

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Usage

```bash
python book_scraper.py book_data
```

The argument is the folder for the output files. It's created if it doesn't exist.

## What it does

- Follows the "next" link through all 50 catalogue pages
- Collects the title, price, star rating and availability of each book
- Converts the price to a number and the rating (One to Five) to 1 to 5
- Sends a User-Agent header and waits between requests, and skips pages that return an error

## Output

- `book_data/book_scraped.csv`: 1000 books, one per row
- `book_data/book_scraped.xlsx`: the same data with a bold, frozen header row, sized columns and a `£` format on the price

| book_name | book_price | book_rating | book_availability |
|-----------|-----------|-------------|-------------------|
| A Light in the Attic | 51.77 | 3 | In stock |

## Built with

Python, requests, BeautifulSoup (lxml), openpyxl
