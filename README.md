# Catalog Export Tool (Python)

Reads a paginated product listing and writes a clean CSV and/or Excel file.
Demo target: https://books.toscrape.com/ (a public practice site made for scraping tests).

![Real run output](docs/screenshot.png)

_Captured output of a real run (3 pages of the practice site)._

    pip install -r requirements.txt
    python export_catalog.py --url https://books.toscrape.com/ --pages 3 --out books --format both

What it does: follows "next" links, de-duplicates, parses price/currency/rating/stock, skips broken cards and counts them,
retries failed requests, waits between requests (--delay), checks robots.txt first, limits pages (1-50), refuses non-http URLs.
CSV is UTF-8 with BOM so Excel opens it correctly. The Excel file has a styled header, frozen row, filter and numeric prices.

## Tests
Install the dependencies first, then run the checks:

    pip install -r requirements.txt
    python tests/test_export.py

That runs 18 checks against a local fixture server (no internet needed): pagination, de-duplication, price/currency/rating/stock parsing, broken cards, robots.txt handling, argument validation, CSV/XLSX output, and a second markup layout driven by a selector config. Each check prints `PASS` or `FAIL`, and the last line is a summary such as `{'passed': 18, 'total': 18}` — read that summary to confirm every check passed. CI (`.github/workflows/tests.yml`) installs `requirements.txt` and runs test discovery on Python 3.12.

Live run checked once on 24 Nov 2026: 3 pages, 60 unique items, 0 skipped (sample-output.csv / .xlsx).

Other sites: pass `--config my-site.json` with CSS selectors (item, title, link, price, rating, stock, next, in_stock_text). See `selectors.example.json`. Unknown keys are rejected.

## Limits
- Static HTML pages only: no JavaScript-rendered shops, no logins, and no CAPTCHA or anti-bot bypass.
- Pagination follows the "next" link selector only, up to 50 pages (`--pages 1-50`); products are de-duplicated by URL.
- Output fields are fixed: title, price, currency, rating, in_stock, url. No images, descriptions or SKUs.
- Price parsing is simple (first number in the price element, comma decimals handled), so price ranges, thousands separators or "was/now" prices should be checked by hand.
- Selectors must match the target site. The config path is tested against a local fixture site with different markup, not against a real second website, so check the first page of any new site before trusting a full run.
- robots.txt is checked before starting (unless `--ignore-robots`, not recommended), but that check is best-effort: if robots.txt is missing or unreachable, the tool proceeds. Respect each site's terms and robots.txt, and keep `--delay` reasonable.
