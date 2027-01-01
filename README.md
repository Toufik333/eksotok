# BD Desktop RAM Price Tracker & Multi-Store Comparator

Tracks **DDR4** and **DDR5** (**8GB**, **16GB**, and **32GB**) desktop RAM prices across **8 Bangladesh PC stores**:
- **Star Tech** (`https://www.startech.com.bd/component/ram`)
- **Potaka IT** (`https://potakait.com/desktop-ram`)
- **Ryans** (`https://www.ryans.com/category/desktop-component-desktop-ram`)
- **TechLand** (`https://www.techlandbd.com/pc-components/shop-desktop-ram`)
- **Skyland** (`https://www.skyland.com.bd/desktop-ram`)
- **PCB Store** (`https://pcbstore.com.bd/pc-components/desktop-ram`)
- **UltraTech** (`https://www.ultratech.com.bd/ram`)
- **UCC** (`https://www.ucc.com.bd/desktop-ram`)

Every run saves a dated snapshot so you can compare today's prices against tomorrow, next week, or any previous date.

## Quick Start

Double-click **`update_prices.bat`**, or run in terminal:

```powershell
python scraper.py
```

Optional flags:
- Include out-of-stock / upcoming items on Star Tech too:
  ```powershell
  python scraper.py --include-all-startech
  ```
- Save under a custom snapshot date (e.g., testing multi-day diffs):
  ```powershell
  python scraper.py --date 2027-01-02
  ```

## Output Files

| File | Description |
|------|-------------|
| `output/RAM_Price_Tracker_YYYY-MM-DD.xlsx` | Dated Excel report with Dashboard, Charts, Store Comparison, Price History & Diff, All Products, and per-category sheets (`DDR4 8GB`, `DDR4 16GB`, `DDR4 32GB`, `DDR5 8GB`, `DDR5 16GB`, `DDR5 32GB`). |
| `output/RAM_Price_Tracker_LATEST.xlsx` | Always overwritten with the newest Excel report for easy bookmarking. |
| `output/RAM_Price_Dashboard.html` | Interactive, presentation-ready browser dashboard (double-click to open — no server required). Filter by Store (all 8), Type, Capacity (8GB/16GB/32GB), Stock, Search, and Compare any two saved dates. |
| `data/snapshots/ram_prices_YYYY-MM-DD.csv` | Raw dated CSV snapshot. |
| `data/price_history.json` | Persistent multi-day price history used for trend & diff calculations. |
