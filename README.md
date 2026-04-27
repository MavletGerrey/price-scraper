# Book Price Scraper

A Python script that scrapes book data from [books.toscrape.com](https://books.toscrape.com) and exports it to a formatted Excel file.

## What it does

- Parses multiple pages of the bookstore catalog
- Collects book title, price, and star rating for each book
- Saves everything to a clean `.xlsx` file with proper column widths

## Output example

| Title | Price | Rating (out of 5) |
|-------|-------|-------------------|
| A Light in the Attic | $51.77 | 3 |
| Tipping the Velvet | $53.74 | 1 |
| ... | ... | ... |

## Tech stack

- **Python 3**
- `requests` — fetching web pages
- `beautifulsoup4` — parsing HTML
- `openpyxl` — writing Excel files

## Installation

```bash
pip install requests beautifulsoup4 openpyxl
```

## Usage

```bash
python scraper.py
```

The script scrapes the first 3 pages (60 books) and saves the result as `books_YYYYMMDD_HHMMSS.xlsx`.

## Customization

To scrape more pages, change this line in `scraper.py`:

```python
while page <= 3:  # change 3 to any number up to 50
```
