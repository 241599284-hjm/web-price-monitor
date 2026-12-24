# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.1.0] - 2026-12-23

### Added

- Initial release as a portfolio sample project with fictional data.
- Reads a products CSV, fetches each product page (local HTML file or
  public http(s) URL through the same parsing code), and extracts the
  price with a per-product CSS selector, with fallback selectors when
  none is configured.
- Handles common price formats: thousands separators, currency codes
  before/after the amount, sale price next to a struck-through list
  price, and `data-price` attributes.
- Appends every check to a price-history CSV and writes a formatted
  Excel report (Current Prices and Price Changes sheets) with drops
  highlighted green and increases red. One bad page is flagged and does
  not stop the other products.
- Responsible-use safeguards: checks `robots.txt` before fetching a URL,
  waits between requests (`--delay`), and sends a descriptive
  User-Agent. No login/paywall/CAPTCHA bypassing.
- Bundled fictional sample store (4 product pages) that runs fully
  offline, plus the example report/history under `output/`.
- Offline pytest suite covering price parsing, product/history loading,
  change detection, and an end-to-end two-run change scenario.
- Windows `.exe` packaging via PyInstaller (`price_monitor.spec`,
  `build_exe.bat`, and a GitHub Actions build workflow).
