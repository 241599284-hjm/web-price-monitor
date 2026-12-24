# Web Price Monitor

![Python](https://img.shields.io/badge/python-3.10%2B-blue)
![Version](https://img.shields.io/badge/version-0.1.0-blue)
![License: MIT](https://img.shields.io/badge/license-MIT-green)

A small Python automation tool that checks product prices on web pages,
remembers every check, and writes a formatted Excel report highlighting
what changed. This is a **portfolio sample project** built with fictional
data — the store, products, and prices are invented, and the demo runs
fully offline against bundled sample pages.

## The problem it solves

Checking a list of product pages by hand every day to spot price drops (or
a competitor's price increases) is slow and easy to get wrong. This script
does it in one run: it reads a CSV of products to watch, extracts each
price, compares it with the previous check, and produces a spreadsheet
where drops are highlighted green and increases red — plus a running
price history you can audit.

## What it does

- Reads the products to watch from `products.csv`, each with its own CSS
  selector for the price element (the sample uses four different styles:
  `.price-current`, `#price`, `[data-price]`, and `.price`)
- Fetches each page with `requests` and parses it with BeautifulSoup.
  Local HTML files and http(s) URLs go through **exactly the same parsing
  code**, so swapping the offline sample for a real public product URL is
  a one-line CSV change
- Handles common price formats: thousands separators (`$1,149.00`),
  currency codes before/after the amount (`Now USD 37.95`), a sale price
  next to a struck-through list price and a "Save $17.00" badge (the
  selector decides which number is the price), and `data-price`
  attributes
- Appends every check to `output/price_history.csv` and compares each
  price against the previous check for that product
- Writes `output/price_report.xlsx` with two sheets:
  - `Current Prices` — latest price, previous price, change, change %,
    and status (`Price drop` / `Price increase` / `Unchanged` /
    `New (baseline)` / `Error`), with drops highlighted green and
    increases red
  - `Price Changes` — every change ever detected from the history
- One bad page (missing file, selector not found, HTTP error) is flagged
  in the report with a `WARNING:` line and does not stop the other
  products

## Responsible use

This tool is for **public pages you are allowed to access** only:

- It does not bypass logins, paywalls, or CAPTCHAs, and has no options
  for doing so
- Before fetching a URL it checks the site's `robots.txt` and skips
  pages that disallow it
- It waits between web requests (`--delay`, default 1 second) and
  identifies itself with a descriptive User-Agent
- Always follow the target site's terms of service; if a site offers an
  official API or price feed, prefer that

Note it parses static HTML (like `requests` sees it), so pages that only
render prices with JavaScript would need a different approach.

## Input / output

- **Input:** `sample_data/products.csv` with columns
  `product_id, product_name, store, source, price_selector, currency`,
  where `source` is a local HTML file (relative to the CSV) or a public
  http(s) URL, and `price_selector` is the CSS selector of the price
  element on that page. The bundled sample points at four fictional
  product pages in `sample_data/` so it works offline. Blank lines,
  stray whitespace, lowercase currency codes, and a blank
  `product_name` (falls back to the page's `<h1>`) are all tolerated.
- **Output:** `output/price_report.xlsx` (sheets above) and the running
  history in `output/price_history.csv`.

To watch a real public page instead, replace a row's `source` with the
page URL (for example `https://example.com/product-page`) and set
`price_selector` to the CSS selector of its price element, which you can
find with your browser's developer tools.

### Example result (bundled sample data)

The included `output/` files come from running the monitor twice: first
with the lamp at $49.99 and the kettle at $34.50 (baseline), then after
editing those two sample pages to $42.99 and $37.95 (the chair stayed at
$129.00 and the desk at $1,149.00). The second run prints:

```
Products checked: 4 (4 ok, 0 error(s))
Price changes detected: 2 (1 drop(s), 1 increase(s))
Unchanged: 2   New baselines: 0
  Aurora Desk Lamp: 49.99 -> 42.99 USD (-7.00, -14.00%)
  Nimbus Electric Kettle: 34.50 -> 37.95 USD (+3.45, +10.00%)
Report : output/price_report.xlsx
History: output/price_history.csv (8 checks recorded)
```

To reproduce the demo yourself: delete `output/price_history.csv`, run
once to record a baseline, change a price in one of the sample HTML
files, and run again — the change is detected and highlighted in the
report. (Running it again with unchanged pages simply reports
everything as unchanged, while the `Price Changes` sheet keeps the full
change history.)

## Run it with Python

```bash
pip install -r requirements.txt
python price_monitor.py                       # uses the sample data
python price_monitor.py my_products.csv       # your own product list
python price_monitor.py --output report.xlsx --history history.csv --delay 2
python price_monitor.py --version
```

## Configuration / parameters

| Parameter | Default | Meaning |
|---|---|---|
| `products.csv` (positional) | `sample_data/products.csv` (next to the script/.exe first, then the bundled copy) | Product list to check |
| `--output` | `output/price_report.xlsx` | Excel report path |
| `--history` | `output/price_history.csv` | Price-history CSV; keep it between runs, it is what changes are compared against |
| `--delay` | `1.0` | Seconds to wait between web requests (local files are never delayed) |
| `--version` | — | Print the version and exit |

`products.csv` columns:

| Column | Notes |
|---|---|
| `product_id` | Stable unique ID; history is keyed by it, so don't rename it between runs |
| `product_name` | Display name; may be blank to use the page title/`<h1>` |
| `store` | Display name of the store |
| `source` | Local HTML file (relative to the CSV) or public http(s) URL |
| `price_selector` | CSS selector of the price element; blank = try built-in fallbacks (`product:price:amount` meta, `[data-price]`, `.price-current`, `.price`, `#price`) |
| `currency` | Currency code for display, e.g. `USD` (case-insensitive) |

## Project structure

```
web-price-monitor/
├── price_monitor.py            # the whole tool (single file)
├── sample_data/
│   ├── products.csv            # 4 fictional products to watch
│   ├── aurora_desk_lamp.html   # sale price + list price + save badge
│   ├── nimbus_electric_kettle.html  # "Now USD 37.95", low stock
│   ├── orbit_ergonomic_chair.html   # data-price attribute, out of stock
│   └── halo_standing_desk.html      # $1,149.00 thousands separator
├── output/
│   ├── price_report.xlsx       # generated example report (regenerable)
│   └── price_history.csv       # checks recorded by the demo runs
├── tests/
│   ├── conftest.py
│   └── test_price_monitor.py
├── requirements.txt            # requests, beautifulsoup4, openpyxl
├── requirements-dev.txt        # + pytest
├── price_monitor.spec          # PyInstaller packaging
├── build_exe.bat               # one-click Windows .exe build
├── .github/workflows/build-exe.yml
├── CHANGELOG.md
└── LICENSE
```

## Tests

```bash
pip install -r requirements-dev.txt
python -m pytest tests/ -q
```

The suite (22 tests) runs fully offline — product pages are local HTML
strings/files in pytest temp directories, never the network — and never
modifies `sample_data/`. It covers price-format parsing, selector and
fallback behaviour, out-of-stock/missing-selector errors, product and
history loading, change detection, a two-run end-to-end scenario, and
parsing the bundled sample pages.

## Run it as a Windows .exe (no Python needed)

If a prebuilt `WebPriceMonitor.exe` is provided (for example from the
GitHub Actions artifact or a release download), just double-click it:

- With no setup, it runs on the bundled sample data and writes
  `output/price_report.xlsx` and `output/price_history.csv` next to the
  .exe. Keep that `output` folder: the history file is what the next run
  compares against.
- To watch your own products, create a `sample_data` folder next to the
  .exe and put your `products.csv` (and any local HTML files it points
  to) in it, then double-click again. Files next to the .exe always take
  priority over the bundled sample.
- You can also run it from a terminal:
  `WebPriceMonitor.exe my_products.csv --delay 2`
- The console window stays open when double-clicked so you can read the
  result or any error message.

## Build the .exe yourself (developers, Windows)

PyInstaller cannot cross-compile, so the .exe must be built on Windows:

- **Easiest:** double-click `build_exe.bat` (requires Python 3.10+). It
  installs dependencies and produces `dist\WebPriceMonitor.exe`.
- **Manually:**
  ```bat
  pip install -r requirements.txt pyinstaller
  pyinstaller --clean --noconfirm price_monitor.spec
  ```
- **GitHub Actions:** `.github/workflows/build-exe.yml` builds the .exe on a
  `windows-latest` runner and uploads it as a downloadable artifact. Note the
  workflow file must sit at the repository root, i.e. this project folder
  should be the root of its GitHub repository.

## FAQ / limitations

- **The price only appears after JavaScript runs.** Not supported — this
  tool parses the static HTML `requests` receives. Check with "view
  source" whether the price is in the initial HTML.
- **A page shows a price range (`$42.99 - $59.99`).** The first value is
  recorded. Point the selector at a single-variant price element if the
  page has one.
- **European formats (`1.149,00 €`)?** Not parsed correctly yet; the
  parser expects `.` as the decimal separator (see roadmap).
- **Out-of-stock products.** Stock status is not tracked: if the page
  still displays a price (like the sample chair), it is recorded as
  usual; if the price element is replaced by "Out of stock" text, that
  product is reported as `Error` for that run.
- **How often should I run it?** Manually or on your own schedule
  (Task Scheduler/cron); the tool itself is a single check per run, and
  `--delay` keeps request spacing polite.
- **Alerts?** None built in — the report and console summary are the
  output (see roadmap).

## Roadmap

Not implemented yet, in rough priority order:

- [ ] Track availability (in stock / low stock / out of stock) alongside price
- [ ] Target-price alerts (e.g. email when a product drops below X)
- [ ] European number formats (`1.149,00`) and more currency symbols
- [ ] Price-history chart sheet in the Excel report

## Tech

Python 3.10+, requests, BeautifulSoup, openpyxl. Single-file .exe
packaging via PyInstaller (`price_monitor.spec`). See
[CHANGELOG.md](CHANGELOG.md) for release history.

## License

MIT — see [LICENSE](LICENSE).
