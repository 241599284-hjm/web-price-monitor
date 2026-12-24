"""Monitor product prices on public web pages and report changes in Excel.

What it does
------------
- Reads a list of products to watch from a CSV file (``products.csv``)
- Fetches each product page and extracts the price with BeautifulSoup,
  using a per-product CSS selector from the CSV
- Local HTML files and http(s) URLs go through exactly the same parsing
  code, so the bundled fictional sample pages work fully offline and a
  real public product URL can be dropped into the CSV instead
- Handles common price formats: thousands separators (``$1,149.00``),
  currency codes before/after the amount (``USD 37.95``), a sale price
  shown next to a struck-through list price (the configured selector
  decides which one is read), and ``data-price`` attributes
- Appends every check to a price-history CSV and compares each price
  against the previous check for the same product
- Writes a formatted Excel report with a "Current Prices" sheet and a
  "Price Changes" sheet (drops highlighted green, increases red)

Responsible use
---------------
Only fetch pages you are allowed to access. This tool does not bypass
logins, paywalls, or CAPTCHAs, it checks robots.txt before fetching a
URL and skips pages that disallow it, and it waits between requests
(``--delay``, default 1 second). Always follow the target site's terms
of service.

Usage
-----
    python price_monitor.py [products.csv] [--output report.xlsx]
                            [--history price_history.csv] [--delay 1.0]

Defaults: sample_data/products.csv -> output/price_report.xlsx
          with history in output/price_history.csv
"""

import argparse
import csv
import logging
import re
import sys
import time
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from urllib.parse import urljoin, urlparse
from urllib.robotparser import RobotFileParser

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from bs4.element import Tag
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

__version__ = "0.1.0"

logger = logging.getLogger(__name__)


def _app_dir() -> Path:
    """Folder the program lives in (the .exe folder when frozen)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _resource_dir() -> Path:
    """Folder holding bundled files (PyInstaller one-file extraction dir)."""
    return Path(getattr(sys, "_MEIPASS", _app_dir()))


BASE_DIR = _app_dir()
USER_AGENT = f"WebPriceMonitor/{__version__} (portfolio sample; respects robots.txt)"

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
DROP_FILL = PatternFill("solid", fgColor="C6EFCE")
DROP_FONT = Font(color="006100", bold=True)
RISE_FILL = PatternFill("solid", fgColor="FFC7CE")
RISE_FONT = Font(color="9C0006", bold=True)
ERROR_FILL = PatternFill("solid", fgColor="FFF2CC")

HISTORY_FIELDS = ["checked_at", "product_id", "product_name", "store",
                  "source", "price", "currency"]

# Tried in order when a product row has no price_selector of its own.
FALLBACK_SELECTORS = [
    'meta[property="product:price:amount"]',
    "[data-price]",
    ".price-current",
    ".price",
    "#price",
]

PRICE_RE = re.compile(r"\d{1,3}(?:,\d{3})*(?:\.\d{1,2})?|\d+(?:\.\d{1,2})?")


def default_config() -> Path:
    """Find the default products CSV: next to the program first, then bundled.

    If neither exists (e.g. the .exe was moved on its own), ask the user
    to type or paste a path instead of crashing.
    """
    for candidate in (BASE_DIR / "sample_data" / "products.csv",
                      _resource_dir() / "sample_data" / "products.csv"):
        if candidate.exists():
            return candidate
    entered = input("products.csv not found. Enter the path to your "
                    "products CSV file: ").strip().strip('"')
    return Path(entered)


def pause_if_double_clicked() -> None:
    """Keep the console open when run by double-clicking the .exe."""
    if getattr(sys, "frozen", False) and len(sys.argv) == 1:
        try:
            input("\nPress Enter to close...")
        except EOFError:
            pass


def display_path(path: Path) -> str:
    """Show paths relative to the current folder when possible."""
    try:
        return str(path.resolve().relative_to(Path.cwd().resolve()))
    except ValueError:
        return str(path)


# --------------------------------------------------------------------------
# Fetching (local file or public URL) and parsing
# --------------------------------------------------------------------------

class RobotsChecker:
    """Cache robots.txt per site and answer can_fetch() for our user agent."""

    def __init__(self) -> None:
        self._parsers: dict[str, RobotFileParser] = {}

    def allowed(self, url: str) -> bool:
        parts = urlparse(url)
        origin = f"{parts.scheme}://{parts.netloc}"
        if origin not in self._parsers:
            parser = RobotFileParser()
            parser.set_url(urljoin(origin + "/", "robots.txt"))
            try:
                parser.read()
            except Exception:
                # No readable robots.txt: fall back to allowing the fetch,
                # but the site's terms of service still apply.
                parser.allow_all = True
            self._parsers[origin] = parser
        return self._parsers[origin].can_fetch(USER_AGENT, url)


def fetch_html(source: str, config_dir: Path, session: requests.Session,
               robots: RobotsChecker, timeout: float = 15.0) -> str:
    """Return the HTML for one product source (URL or local file)."""
    if source.lower().startswith(("http://", "https://")):
        if not robots.allowed(source):
            raise PermissionError(
                f"robots.txt disallows fetching {source} - skipped")
        response = session.get(source, timeout=timeout)
        response.raise_for_status()
        return response.text

    path = Path(source)
    if not path.is_absolute():
        path = config_dir / path
    if not path.exists():
        raise FileNotFoundError(f"Local page not found: {path}")
    return path.read_text(encoding="utf-8", errors="replace")


def parse_price_text(text: str) -> Decimal | None:
    """Extract the first money-like number from text.

    Handles '$1,299.00', 'USD 37.95', '37.95 USD' and 'Now $42.99'.
    For a range like '$42.99 - $59.99' the first (lowest) value wins.
    Returns None when the text contains no number (e.g. 'Out of stock').
    """
    match = PRICE_RE.search(text or "")
    if not match:
        return None
    try:
        return Decimal(match.group(0).replace(",", ""))
    except InvalidOperation:
        return None


def _element_price(element: Tag) -> Decimal | None:
    """Price from an element's data-price/content attribute, else its text."""
    for attr in ("data-price", "content"):
        value = element.get(attr)
        if value:
            price = parse_price_text(str(value))
            if price is not None:
                return price
    return parse_price_text(element.get_text(" ", strip=True))


def extract_price(soup: BeautifulSoup, selector: str) -> Decimal:
    """Find the price using the configured CSS selector (or fallbacks)."""
    if selector:
        element = soup.select_one(selector)
        if element is None:
            raise ValueError(f"Price selector '{selector}' not found on page")
        price = _element_price(element)
        if price is None:
            raise ValueError(
                f"No price number found in element matching '{selector}'")
        return price

    for fallback in FALLBACK_SELECTORS:
        element = soup.select_one(fallback)
        if element is not None:
            price = _element_price(element)
            if price is not None:
                return price
    raise ValueError("Could not find a price on the page; "
                     "add a price_selector for this product in the CSV")


def extract_title(soup: BeautifulSoup) -> str:
    heading = soup.select_one("h1")
    if heading and heading.get_text(strip=True):
        return heading.get_text(" ", strip=True)
    meta = soup.select_one('meta[property="og:title"]')
    if meta and meta.get("content"):
        return str(meta["content"]).strip()
    return soup.title.get_text(strip=True) if soup.title else ""


def parse_product_page(html: str, selector: str) -> tuple[str, Decimal]:
    """Parse one product page. Same code path for files and URLs."""
    soup = BeautifulSoup(html, "html.parser")
    return extract_title(soup), extract_price(soup, selector)


# --------------------------------------------------------------------------
# Products CSV and price history
# --------------------------------------------------------------------------

def load_products(config_path: Path) -> list[dict[str, str]]:
    """Read and validate the products CSV.

    Blank lines are skipped, surrounding whitespace is trimmed, and the
    currency code is upper-cased, so hand-edited CSVs still load.
    """
    if not config_path.exists():
        raise FileNotFoundError(f"Products file not found: {config_path}")
    with config_path.open(newline="", encoding="utf-8-sig") as handle:
        rows = list(csv.DictReader(handle))

    products = []
    for line, row in enumerate(rows, start=2):
        row = {(k or "").strip(): (v or "").strip() for k, v in row.items()}
        if not any(row.values()):
            continue  # skip blank lines
        if not row.get("product_id") or not row.get("source"):
            raise ValueError(
                f"{config_path.name} line {line}: every product needs a "
                "product_id and a source (local HTML file or public URL)")
        products.append({
            "product_id": row["product_id"],
            "product_name": row.get("product_name", ""),
            "store": row.get("store", ""),
            "source": row["source"],
            "price_selector": row.get("price_selector", ""),
            "currency": (row.get("currency") or "USD").upper(),
        })
    if not products:
        raise ValueError(f"No products listed in {config_path}")
    return products


def load_history(history_path: Path) -> list[dict[str, object]]:
    """Read past checks; returns [] when there is no history yet."""
    if not history_path.exists():
        return []
    history = []
    with history_path.open(newline="", encoding="utf-8-sig") as handle:
        for row in csv.DictReader(handle):
            try:
                row["price"] = Decimal(row["price"])
            except (InvalidOperation, KeyError, TypeError):
                continue  # ignore a malformed history line
            history.append(row)
    return history


def append_history(history_path: Path, new_rows: list[dict[str, object]]) -> None:
    """Append check rows to the history CSV, writing the header if new."""
    history_path.parent.mkdir(parents=True, exist_ok=True)
    write_header = not history_path.exists() or history_path.stat().st_size == 0
    with history_path.open("a", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=HISTORY_FIELDS)
        if write_header:
            writer.writeheader()
        for row in new_rows:
            writer.writerow({**row, "price": f"{row['price']:.2f}"})


def find_change_events(history: list[dict[str, object]]) -> list[dict[str, object]]:
    """Every point where a product's price differed from its previous check."""
    events = []
    last_price: dict[str, Decimal] = {}
    for row in history:
        product_id = row["product_id"]
        price = row["price"]
        previous = last_price.get(product_id)
        if previous is not None and price != previous:
            change = price - previous
            events.append({
                "product_id": product_id,
                "product_name": row.get("product_name", product_id),
                "store": row.get("store", ""),
                "previous_price": previous,
                "new_price": price,
                "change": change,
                "change_pct": float(change / previous) if previous else None,
                "direction": "Price drop" if change < 0 else "Price increase",
                "detected_at": row.get("checked_at", ""),
                "source": row.get("source", ""),
                "currency": row.get("currency", "USD"),
            })
        last_price[product_id] = price
    return events


# --------------------------------------------------------------------------
# Excel report
# --------------------------------------------------------------------------

def _money_format(currency: str) -> str:
    return '"$"#,##0.00' if currency == "USD" else '#,##0.00'


def _style_sheet(ws: Worksheet, headers: list[str]) -> None:
    """Write the header row and apply the standard header styling."""
    ws.append(headers)
    ws.freeze_panes = "A2"
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _finish_sheet(ws: Worksheet) -> None:
    """Add the auto-filter and auto-size columns (capped at 45 chars)."""
    ws.auto_filter.ref = ws.dimensions
    for col_idx, col_cells in enumerate(ws.columns, start=1):
        width = max(len(str(c.value or "")) for c in col_cells) + 2
        ws.column_dimensions[get_column_letter(col_idx)].width = min(width, 45)


def _highlight(cell: object, change: Decimal) -> None:
    """Green for a price drop, red for an increase."""
    if change < 0:
        cell.fill, cell.font = DROP_FILL, DROP_FONT
    elif change > 0:
        cell.fill, cell.font = RISE_FILL, RISE_FONT


def write_workbook(results: list[dict[str, object]],
                   events: list[dict[str, object]],
                   out_path: Path) -> None:
    """Write the Current Prices / Price Changes workbook."""
    wb = Workbook()

    ws = wb.active
    ws.title = "Current Prices"
    _style_sheet(ws, ["Product", "Store", "Current Price", "Currency",
                      "Previous Price", "Change", "Change %", "Status",
                      "Source", "Checked At"])
    for r in results:
        ws.append([
            r["product_name"], r["store"],
            float(r["price"]) if r["price"] is not None else None,
            r["currency"],
            float(r["previous_price"]) if r["previous_price"] is not None else None,
            float(r["change"]) if r["change"] is not None else None,
            r["change_pct"], r["status"], r["source"], r["checked_at"],
        ])
        row = ws.max_row
        money = _money_format(r["currency"])
        for col in (3, 5, 6):
            ws.cell(row=row, column=col).number_format = money
        ws.cell(row=row, column=7).number_format = "0.00%"
        if r["change"]:
            _highlight(ws.cell(row=row, column=6), r["change"])
            _highlight(ws.cell(row=row, column=7), r["change"])
            _highlight(ws.cell(row=row, column=8), r["change"])
        elif r["status"] == "Error":
            ws.cell(row=row, column=8).fill = ERROR_FILL
    _finish_sheet(ws)

    ws = wb.create_sheet("Price Changes")
    _style_sheet(ws, ["Product", "Store", "Previous Price", "New Price",
                      "Change", "Change %", "Direction", "Detected At",
                      "Source"])
    if not events:
        ws.append(["No price changes recorded yet - run the monitor again "
                   "after a price moves to see changes here."])
        ws["A2"].font = Font(italic=True, color="595959")
    for e in events:
        ws.append([
            e["product_name"], e["store"], float(e["previous_price"]),
            float(e["new_price"]), float(e["change"]), e["change_pct"],
            e["direction"], e["detected_at"], e["source"],
        ])
        row = ws.max_row
        money = _money_format(e["currency"])
        for col in (3, 4, 5):
            ws.cell(row=row, column=col).number_format = money
        ws.cell(row=row, column=6).number_format = "0.00%"
        _highlight(ws.cell(row=row, column=5), e["change"])
        _highlight(ws.cell(row=row, column=6), e["change"])
        _highlight(ws.cell(row=row, column=7), e["change"])
    _finish_sheet(ws)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def check_products(products: list[dict[str, str]], config_dir: Path,
                   previous_prices: dict[str, Decimal], delay: float,
                   checked_at: str
                   ) -> tuple[list[dict[str, object]],
                              list[dict[str, object]]]:
    """Fetch and parse every product; returns (results, history rows)."""
    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT})
    robots = RobotsChecker()

    results, history_rows = [], []
    urls_fetched = 0
    for product in products:
        result = {**product, "price": None,
                  "previous_price": previous_prices.get(product["product_id"]),
                  "change": None, "change_pct": None,
                  "status": "Error", "checked_at": checked_at, "error": ""}
        try:
            if product["source"].lower().startswith(("http://", "https://")):
                if urls_fetched and delay > 0:
                    time.sleep(delay)  # be polite: space out requests
                urls_fetched += 1
            html = fetch_html(product["source"], config_dir, session, robots)
            title, price = parse_product_page(html, product["price_selector"])
            result["product_name"] = product["product_name"] or title \
                or product["product_id"]
            result["price"] = price

            previous = result["previous_price"]
            if previous is None:
                result["status"] = "New (baseline)"
            else:
                change = price - previous
                result["change"] = change
                result["change_pct"] = float(change / previous) \
                    if previous else None
                result["status"] = ("Price drop" if change < 0 else
                                    "Price increase" if change > 0 else
                                    "Unchanged")
            history_rows.append({
                "checked_at": checked_at,
                "product_id": product["product_id"],
                "product_name": result["product_name"],
                "store": product["store"],
                "source": product["source"],
                "price": price,
                "currency": product["currency"],
            })
        except Exception as exc:  # one bad page must not stop the others
            result["error"] = str(exc)
            result["product_name"] = product["product_name"] \
                or product["product_id"]
            logger.warning("%s: %s", result["product_name"], exc)
        results.append(result)
    return results, history_rows


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Check product prices and write an Excel change report.")
    parser.add_argument("--version", action="version",
                        version=f"%(prog)s {__version__}")
    parser.add_argument("config", nargs="?", type=Path,
                        help="products CSV (default: sample_data/products.csv)")
    parser.add_argument("--output", type=Path,
                        default=BASE_DIR / "output" / "price_report.xlsx",
                        help="Excel report path "
                             "(default: output/price_report.xlsx)")
    parser.add_argument("--history", type=Path,
                        default=BASE_DIR / "output" / "price_history.csv",
                        help="price history CSV "
                             "(default: output/price_history.csv)")
    parser.add_argument("--delay", type=float, default=1.0,
                        help="seconds to wait between web requests "
                             "(default: 1.0)")
    args = parser.parse_args(argv)

    config_path = args.config if args.config else default_config()
    products = load_products(config_path)
    history = load_history(args.history)
    previous_prices = {row["product_id"]: row["price"] for row in history}

    checked_at = datetime.now().isoformat(timespec="seconds")
    results, new_rows = check_products(
        products, config_path.resolve().parent, previous_prices,
        delay=max(args.delay, 0.0), checked_at=checked_at)

    if new_rows:
        append_history(args.history, new_rows)
    events = find_change_events(history + new_rows)
    write_workbook(results, events, args.output)

    drops = sum(1 for r in results if r["status"] == "Price drop")
    rises = sum(1 for r in results if r["status"] == "Price increase")
    unchanged = sum(1 for r in results if r["status"] == "Unchanged")
    new = sum(1 for r in results if r["status"].startswith("New"))
    errors = sum(1 for r in results if r["status"] == "Error")

    print(f"Products checked: {len(results)} "
          f"({len(results) - errors} ok, {errors} error(s))")
    print(f"Price changes detected: {drops + rises} "
          f"({drops} drop(s), {rises} increase(s))")
    print(f"Unchanged: {unchanged}   New baselines: {new}")
    for r in results:
        if r["status"] in ("Price drop", "Price increase"):
            print(f"  {r['product_name']}: {r['previous_price']:.2f} -> "
                  f"{r['price']:.2f} {r['currency']} "
                  f"({r['change']:+.2f}, {r['change_pct']:+.2%})")
    print(f"Report : {display_path(args.output)}")
    print(f"History: {display_path(args.history)} "
          f"({len(history) + len(new_rows)} checks recorded)")

    if errors == len(results):
        print("\nNo prices could be read. Check the sources and "
              "price_selector values in your products CSV.")
        return 1
    return 0


if __name__ == "__main__":
    logging.basicConfig(level=logging.WARNING,
                        format="%(levelname)s: %(message)s")
    try:
        exit_code = main()
    except Exception as exc:  # keep the error visible on double-click
        print(f"\nError: {exc}")
        pause_if_double_clicked()
        raise SystemExit(1)
    pause_if_double_clicked()
    raise SystemExit(exit_code)
