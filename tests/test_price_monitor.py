"""Tests for price_monitor. Everything runs offline: product pages are
local HTML strings/files in tmp_path, never the network. The bundled
sample_data is only read, never modified."""

from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook

import price_monitor as pm

SAMPLE_DIR = Path(__file__).resolve().parent.parent / "sample_data"

LAMP_HTML = """<!DOCTYPE html><html><head><title>Lamp</title></head><body>
<h1>Aurora Desk Lamp</h1>
<p><s class="price-was">$59.99</s>
<span class="price-current">$42.99</span>
<span>Save $17.00 (28%)</span></p>
<p>or 4 interest-free payments of $10.75</p>
</body></html>"""

DESK_HTML = """<!DOCTYPE html><html><body>
<h1>Halo Standing Desk</h1>
<p><s>List price: $1,399.00</s> <span class="price">$1,149.00</span></p>
<p>Only 3 left in stock</p>
</body></html>"""


# ----------------------------------------------------------------------
# parse_price_text
# ----------------------------------------------------------------------

@pytest.mark.parametrize("text,expected", [
    ("$42.99", "42.99"),
    ("$1,149.00", "1149.00"),          # thousands separator
    ("Now USD 37.95", "37.95"),        # currency code before amount
    ("37.95 USD", "37.95"),            # currency code after amount
    ("$42.99 - $59.99", "42.99"),      # range: first value wins
    ("129", "129"),
])
def test_parse_price_text(text, expected):
    assert pm.parse_price_text(text) == Decimal(expected)


@pytest.mark.parametrize("text", ["Out of stock", "", "Notify me"])
def test_parse_price_text_no_number(text):
    assert pm.parse_price_text(text) is None


# ----------------------------------------------------------------------
# parse_product_page / extract_price
# ----------------------------------------------------------------------

def test_parse_sale_page_reads_current_not_list_price():
    title, price = pm.parse_product_page(LAMP_HTML, ".price-current")
    assert title == "Aurora Desk Lamp"
    assert price == Decimal("42.99")   # not $59.99, not the $10.75 instalment


def test_parse_thousands_separator_price():
    _, price = pm.parse_product_page(DESK_HTML, ".price")
    assert price == Decimal("1149.00")


def test_parse_data_price_attribute_wins_over_text():
    html = '<h1>Chair</h1><span data-price="129.00">$139.00</span>'
    _, price = pm.parse_product_page(html, "[data-price]")
    assert price == Decimal("129.00")


def test_fallback_selectors_when_none_configured():
    html = ('<html><head>'
            '<meta property="product:price:amount" content="42.99">'
            '</head><body><h1>Lamp</h1></body></html>')
    _, price = pm.parse_product_page(html, "")
    assert price == Decimal("42.99")


def test_missing_selector_raises():
    with pytest.raises(ValueError, match="not found on page"):
        pm.parse_product_page(LAMP_HTML, ".does-not-exist")


def test_out_of_stock_element_without_price_raises():
    html = '<h1>Chair</h1><span class="price">Out of stock</span>'
    with pytest.raises(ValueError, match="No price number"):
        pm.parse_product_page(html, ".price")


# ----------------------------------------------------------------------
# load_products / history
# ----------------------------------------------------------------------

def test_load_products_tolerates_blank_lines_and_case(tmp_path):
    config = tmp_path / "products.csv"
    config.write_text(
        "product_id,product_name,store,source,price_selector,currency\n"
        "lamp, Lamp ,Store,lamp.html,.price,usd\n"
        "\n"
        "desk,,Store,desk.html,.price,USD\n", encoding="utf-8")
    products = pm.load_products(config)
    assert [p["product_id"] for p in products] == ["lamp", "desk"]
    assert products[0]["product_name"] == "Lamp"
    assert products[0]["currency"] == "USD"   # upper-cased


def test_load_products_missing_source_raises(tmp_path):
    config = tmp_path / "products.csv"
    config.write_text(
        "product_id,product_name,store,source,price_selector,currency\n"
        "lamp,Lamp,Store,,.price,USD\n", encoding="utf-8")
    with pytest.raises(ValueError, match="product_id and a source"):
        pm.load_products(config)


def test_history_roundtrip_and_malformed_line_skipped(tmp_path):
    history = tmp_path / "history.csv"
    pm.append_history(history, [{
        "checked_at": "2026-12-23T10:00:00", "product_id": "lamp",
        "product_name": "Lamp", "store": "Store", "source": "lamp.html",
        "price": Decimal("49.99"), "currency": "USD"}])
    with history.open("a", encoding="utf-8") as handle:
        handle.write("bad,row,with,not-a-price,x,xx,USD\n")
    rows = pm.load_history(history)
    assert len(rows) == 1
    assert rows[0]["price"] == Decimal("49.99")
    assert pm.load_history(tmp_path / "missing.csv") == []


def test_find_change_events():
    def row(pid, price, at):
        return {"product_id": pid, "product_name": pid, "store": "S",
                "source": "x.html", "price": Decimal(price),
                "currency": "USD", "checked_at": at}
    history = [row("lamp", "49.99", "t1"), row("kettle", "34.50", "t1"),
               row("lamp", "42.99", "t2"), row("kettle", "34.50", "t2"),
               row("kettle", "37.95", "t3")]
    events = pm.find_change_events(history)
    assert [(e["product_id"], e["direction"]) for e in events] == [
        ("lamp", "Price drop"), ("kettle", "Price increase")]
    assert events[0]["change"] == Decimal("-7.00")
    assert events[0]["change_pct"] == pytest.approx(-0.14, abs=1e-3)


# ----------------------------------------------------------------------
# check_products / main, fully offline against local files
# ----------------------------------------------------------------------

def _write_sample_site(tmp_path: Path, lamp_price: str) -> Path:
    (tmp_path / "lamp.html").write_text(
        f'<h1>Lamp</h1><span class="price-current">${lamp_price}</span>',
        encoding="utf-8")
    config = tmp_path / "products.csv"
    config.write_text(
        "product_id,product_name,store,source,price_selector,currency\n"
        "lamp,Lamp,Store,lamp.html,.price-current,USD\n"
        "ghost,Ghost,Store,missing.html,.price,USD\n", encoding="utf-8")
    return config


def test_check_products_one_bad_page_does_not_stop_others(tmp_path):
    config = _write_sample_site(tmp_path, "42.99")
    products = pm.load_products(config)
    results, rows = pm.check_products(
        products, tmp_path, {"lamp": Decimal("49.99")},
        delay=0, checked_at="2026-12-23T10:00:00")
    by_id = {r["product_id"]: r for r in results}
    assert by_id["lamp"]["status"] == "Price drop"
    assert by_id["lamp"]["change"] == Decimal("-7.00")
    assert by_id["ghost"]["status"] == "Error"
    assert len(rows) == 1  # only the successful check enters history


def test_main_end_to_end_detects_change_on_second_run(tmp_path, capsys):
    config = _write_sample_site(tmp_path, "49.99")
    out, history = tmp_path / "report.xlsx", tmp_path / "history.csv"
    argv = [str(config), "--output", str(out), "--history", str(history),
            "--delay", "0"]
    assert pm.main(argv) == 0
    assert "New baselines: 1" in capsys.readouterr().out

    _write_sample_site(tmp_path, "42.99")  # price drops between runs
    assert pm.main(argv) == 0
    printed = capsys.readouterr().out
    assert "1 drop(s)" in printed
    assert "49.99 -> 42.99" in printed

    wb = load_workbook(out)
    assert wb.sheetnames == ["Current Prices", "Price Changes"]
    assert wb["Price Changes"].max_row == 2  # header + one change


def test_bundled_sample_pages_parse_offline():
    """The shipped demo data: 4 fictional products, known prices."""
    products = pm.load_products(SAMPLE_DIR / "products.csv")
    results, _ = pm.check_products(
        products, SAMPLE_DIR, {}, delay=0,
        checked_at="2026-12-23T10:00:00")
    prices = {r["product_id"]: r["price"] for r in results}
    assert prices == {
        "aurora-desk-lamp": Decimal("42.99"),
        "nimbus-electric-kettle": Decimal("37.95"),
        "orbit-ergonomic-chair": Decimal("129.00"),
        "halo-standing-desk": Decimal("1149.00"),
    }
    # Blank product_name in the CSV falls back to the page <h1>.
    desk = next(r for r in results if r["product_id"] == "halo-standing-desk")
    assert desk["product_name"] == "Halo Standing Desk"
