"""Generate presentation-ready Excel (.xlsx) and interactive HTML reports."""

from __future__ import annotations

import json
import statistics
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output"

STORES = [
    "Star Tech",
    "Potaka IT",
    "Ryans",
    "TechLand",
    "Skyland",
    "PCB Store",
    "UltraTech",
    "UCC",
]
CATEGORIES = [
    ("DDR4", "8GB"),
    ("DDR4", "16GB"),
    ("DDR4", "32GB"),
    ("DDR5", "8GB"),
    ("DDR5", "16GB"),
    ("DDR5", "32GB"),
]
CAP_ORDER = {"8GB": 0, "16GB": 1, "32GB": 2}

# Palette (modern slate / indigo executive theme)
NAVY = "1E293B"
INDIGO = "3730A3"
INDIGO_LIGHT = "EEF2FF"
SLATE_HEADER = "334155"
ROW_ALT = "F8FAFC"
BORDER_COLOR = "CBD5E1"
GREEN_BG = "DCFCE7"
GREEN_FG = "166534"
RED_BG = "FEE2E2"
RED_FG = "991B1B"
AMBER_BG = "FEF3C7"
AMBER_FG = "92400E"
GRAY_BG = "F1F5F9"
GRAY_FG = "475569"
BEST_BG = "D1FAE5"

THIN_SIDE = Side(style="thin", color=BORDER_COLOR)
BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Calibri", size=10, color="0F172A")
BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="0F172A")
LINK_FONT = Font(name="Calibri", size=10, color="2563EB", underline="single")
CURRENCY_FMT = '#,##0 "৳"'
DIFF_FMT = '+#,##0 "৳";-#,##0 "৳";0 "৳"'
PCT_FMT = '+0.0%;-0.0%;0.0%'


def _latest_record(entry: dict[str, Any], dates: list[str], target_date: str | None = None) -> tuple[str | None, dict[str, Any] | None]:
    hist = entry.get("history", {})
    if target_date and target_date in hist:
        return target_date, hist[target_date]
    for d in reversed(dates):
        if d in hist:
            return d, hist[d]
    return None, None


def _style_header_row(ws, row: int, start_col: int, end_col: int, fill_hex: str = SLATE_HEADER, height: float = 24) -> None:
    ws.row_dimensions[row].height = height
    fill = PatternFill("solid", fgColor=fill_hex)
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = HEADER_FONT
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def _autofit_columns(ws, min_width: int = 10, max_width: int = 58) -> None:
    widths: dict[int, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            val_str = str(cell.value)
            if val_str.startswith("="):
                continue
            lines = val_str.split("\n")
            length = max((len(line) for line in lines), default=0)
            col = cell.column
            widths[col] = max(widths.get(col, 0), length)
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width + 3, min_width), max_width)


def _apply_stock_style(cell, stock: str) -> None:
    s = (stock or "").lower()
    if s == "in stock":
        cell.fill = PatternFill("solid", fgColor=GREEN_BG)
        cell.font = Font(name="Calibri", size=10, bold=True, color=GREEN_FG)
    elif s == "out of stock":
        cell.fill = PatternFill("solid", fgColor=RED_BG)
        cell.font = Font(name="Calibri", size=10, bold=True, color=RED_FG)
    elif "pre" in s or "up" in s:
        cell.fill = PatternFill("solid", fgColor=AMBER_BG)
        cell.font = Font(name="Calibri", size=10, bold=True, color=AMBER_FG)
    else:
        cell.fill = PatternFill("solid", fgColor=GRAY_BG)
        cell.font = Font(name="Calibri", size=10, color=GRAY_FG)


def _build_latest_rows(history: dict[str, Any], target_date: str) -> list[dict[str, Any]]:
    dates = history.get("dates", [])
    rows: list[dict[str, Any]] = []
    for entry in history.get("products", {}).values():
        d, rec = _latest_record(entry, dates, target_date)
        if not rec or d != target_date:
            continue
        rows.append(
            {
                "store": entry["store"],
                "ram_type": entry["ram_type"],
                "capacity": entry["capacity"],
                "kit_info": entry.get("kit_info", "Single"),
                "bus_speed": entry.get("bus_speed", "N/A"),
                "brand": entry.get("brand", ""),
                "name": entry["name"],
                "price": rec.get("price"),
                "regular_price": rec.get("regular_price"),
                "stock": rec.get("stock", ""),
                "url": entry["url"],
            }
        )
    rows.sort(
        key=lambda p: (
            p["ram_type"] or "ZZ",
            CAP_ORDER.get(p["capacity"], 9),
            0 if p["stock"] == "In Stock" and p["price"] is not None else 1,
            p["price"] if p["price"] is not None else 9_999_999,
            p["store"],
            p["name"],
        )
    )
    return rows


def _populate_product_sheet(ws, title: str, rows: list[dict[str, Any]], date_str: str) -> None:
    ws.views.sheetView[0].showGridLines = True
    headers = [
        "Store",
        "Type",
        "Capacity",
        "Kit",
        "Bus Speed",
        "Brand",
        "Product Name",
        "Price (BDT)",
        "Regular Price",
        "Discount",
        "Stock Status",
        "Product Link",
    ]
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    tcell = ws.cell(row=1, column=1, value=f"{title}  •  Snapshot Date: {date_str}  •  {len(rows)} Items")
    tcell.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    tcell.fill = PatternFill("solid", fgColor=NAVY)
    tcell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=2, column=col_idx, value=h)
    _style_header_row(ws, 2, 1, len(headers), fill_hex=INDIGO, height=24)

    alt_fill = PatternFill("solid", fgColor=ROW_ALT)
    for idx, p in enumerate(rows, start=3):
        is_alt = idx % 2 == 0
        discount = None
        if p["regular_price"] and p["price"] and p["regular_price"] > p["price"]:
            discount = p["regular_price"] - p["price"]

        values = [
            p["store"],
            p["ram_type"],
            p["capacity"],
            p["kit_info"],
            p["bus_speed"],
            p["brand"],
            p["name"],
            p["price"],
            p["regular_price"],
            discount,
            p["stock"],
            "Open Page",
        ]
        for col_idx, val in enumerate(values, start=1):
            c = ws.cell(row=idx, column=col_idx, value=val)
            c.font = BODY_FONT
            c.border = BORDER
            c.alignment = Alignment(vertical="center")
            if is_alt:
                c.fill = alt_fill

            if col_idx in (2, 3, 4, 5, 11, 12):
                c.alignment = Alignment(horizontal="center", vertical="center")
            if col_idx in (8, 9, 10):
                c.alignment = Alignment(horizontal="right", vertical="center")
                if val is not None:
                    c.number_format = CURRENCY_FMT
                if col_idx == 8 and val is not None:
                    c.font = BOLD_FONT
            if col_idx == 11:
                _apply_stock_style(c, p["stock"])
            if col_idx == 12:
                c.hyperlink = p["url"]
                c.font = LINK_FONT

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(headers))}{max(2, len(rows) + 2)}"
    _autofit_columns(ws)
    ws.column_dimensions["G"].width = 52
    ws.column_dimensions["L"].width = 14


def _build_dashboard_sheet(ws, rows: list[dict[str, Any]], history: dict[str, Any], date_str: str) -> None:
    ws.views.sheetView[0].showGridLines = False
    n_stores = len(STORES)
    last_col_idx = 1 + n_stores + 5  # Category + 8 stores + Best + Store + Qty + Avg + Product
    last_col_letter = get_column_letter(last_col_idx)

    # Banner
    ws.merge_cells(f"A1:{last_col_letter}1")
    banner = ws["A1"]
    banner.value = f"BD Desktop RAM Price Tracker  —  Executive Dashboard ({date_str})"
    banner.font = Font(name="Calibri", size=18, bold=True, color="FFFFFF")
    banner.fill = PatternFill("solid", fgColor=NAVY)
    banner.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 42

    ws.merge_cells(f"A2:{last_col_letter}2")
    sub = ws["A2"]
    sub.value = (
        f"Stores ({n_stores}): {', '.join(STORES)}  |  Categories: DDR4 & DDR5 (8GB / 16GB / 32GB)  |  "
        f"Dates: {len(history.get('dates', []))}  |  Updated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    )
    sub.font = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    sub.fill = PatternFill("solid", fgColor=SLATE_HEADER)
    sub.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    # KPI Cards
    in_stock_rows = [r for r in rows if r["stock"] == "In Stock" and r["price"] is not None]
    kpis = [
        ("A", "C", "TOTAL TRACKED", len(rows)),
        ("D", "F", "IN-STOCK ITEMS", len(in_stock_rows)),
        ("G", "I", "STORES TRACKED", n_stores),
        ("J", "L", "DATES RECORDED", len(history.get("dates", []))),
        ("M", last_col_letter, "LOWEST IN-STOCK", min((r["price"] for r in in_stock_rows), default=0)),
    ]
    ws.row_dimensions[4].height = 18
    ws.row_dimensions[5].height = 30
    for start_l, end_l, label, val in kpis:
        ws.merge_cells(f"{start_l}4:{end_l}4")
        ws.merge_cells(f"{start_l}5:{end_l}5")
        lbl_cell = ws[f"{start_l}4"]
        val_cell = ws[f"{start_l}5"]
        lbl_cell.value = label
        lbl_cell.font = Font(name="Calibri", size=9, bold=True, color="475569")
        lbl_cell.fill = PatternFill("solid", fgColor=INDIGO_LIGHT)
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center")
        val_cell.value = val
        val_cell.font = Font(name="Calibri", size=16, bold=True, color=INDIGO)
        val_cell.fill = PatternFill("solid", fgColor=INDIGO_LIGHT)
        val_cell.alignment = Alignment(horizontal="center", vertical="center")
        if label.startswith("LOWEST"):
            val_cell.number_format = CURRENCY_FMT
        start_c = ws[f"{start_l}4"].column
        end_c = ws[f"{end_l}4"].column
        for r_idx in (4, 5):
            for c_idx in range(start_c, end_c + 1):
                ws.cell(row=r_idx, column=c_idx).border = BORDER

    # Section 1: Best (Lowest) In-Stock Price by Store & Category
    ws.cell(row=7, column=1, value="1. Lowest In-Stock Price by Category & Store (BDT)").font = Font(
        name="Calibri", size=12, bold=True, color=NAVY
    )
    low_headers = ["Category", *STORES, "Best Price", "Cheapest Store", "In-Stock Qty", "Avg Price", "Best Deal Product"]
    for c_idx, h in enumerate(low_headers, start=1):
        ws.cell(row=8, column=c_idx, value=h)
    _style_header_row(ws, 8, 1, len(low_headers), fill_hex=INDIGO, height=24)

    for i, (rtype, cap) in enumerate(CATEGORIES):
        row_idx = 9 + i
        cat_label = f"{rtype} {cap}"
        cat_in_stock = [r for r in in_stock_rows if r["ram_type"] == rtype and r["capacity"] == cap]
        store_mins = []
        for s in STORES:
            prices = [r["price"] for r in cat_in_stock if r["store"] == s and r["price"] is not None]
            store_mins.append(min(prices) if prices else None)

        best_price = min((r["price"] for r in cat_in_stock), default=None)
        best_item = next((r for r in cat_in_stock if r["price"] == best_price), None)
        avg_price = round(statistics.mean(r["price"] for r in cat_in_stock)) if cat_in_stock else None

        vals = [
            cat_label,
            *store_mins,
            best_price,
            best_item["store"] if best_item else "—",
            len(cat_in_stock),
            avg_price,
            best_item["name"] if best_item else "—",
        ]
        for c_idx, v in enumerate(vals, start=1):
            c = ws.cell(row=row_idx, column=c_idx, value=v)
            c.border = BORDER
            c.font = BOLD_FONT if c_idx in (1, 1 + n_stores + 1, 1 + n_stores + 2) else BODY_FONT
            c.alignment = Alignment(
                horizontal="left"
                if c_idx in (1, last_col_idx)
                else ("center" if c_idx in (1 + n_stores + 2, 1 + n_stores + 3) else "right"),
                vertical="center",
            )
            if (2 <= c_idx <= 1 + n_stores + 1 or c_idx == 1 + n_stores + 4) and v is not None:
                c.number_format = CURRENCY_FMT
            if 2 <= c_idx <= 1 + n_stores and v is not None and v == best_price:
                c.fill = PatternFill("solid", fgColor=BEST_BG)
                c.font = Font(name="Calibri", size=10, bold=True, color=GREEN_FG)
            elif i % 2 == 1:
                c.fill = PatternFill("solid", fgColor=ROW_ALT)

    # Section 2: Average In-Stock Price by Category & Store (also feeds Chart 2)
    avg_title_row = 9 + len(CATEGORIES) + 2
    avg_header_row = avg_title_row + 1
    avg_last_row = avg_header_row + len(CATEGORIES)
    ws.cell(row=avg_title_row, column=1, value="2. Average In-Stock Price by Category & Store (BDT)").font = Font(
        name="Calibri", size=12, bold=True, color=NAVY
    )
    avg_headers = ["Category", *STORES]
    for c_idx, h in enumerate(avg_headers, start=1):
        ws.cell(row=avg_header_row, column=c_idx, value=h)
    _style_header_row(ws, avg_header_row, 1, len(avg_headers), fill_hex=SLATE_HEADER, height=24)

    for i, (rtype, cap) in enumerate(CATEGORIES):
        row_idx = avg_header_row + 1 + i
        cat_label = f"{rtype} {cap}"
        cat_in_stock = [r for r in in_stock_rows if r["ram_type"] == rtype and r["capacity"] == cap]
        row_vals = [cat_label]
        for s in STORES:
            prices = [r["price"] for r in cat_in_stock if r["store"] == s and r["price"] is not None]
            row_vals.append(round(statistics.mean(prices)) if prices else None)
        for c_idx, v in enumerate(row_vals, start=1):
            c = ws.cell(row=row_idx, column=c_idx, value=v)
            c.border = BORDER
            c.font = BOLD_FONT if c_idx == 1 else BODY_FONT
            c.alignment = Alignment(horizontal="left" if c_idx == 1 else "right", vertical="center")
            if c_idx >= 2 and v is not None:
                c.number_format = CURRENCY_FMT
            if i % 2 == 1:
                c.fill = PatternFill("solid", fgColor=ROW_ALT)

    # Embedded Charts
    chart_row = avg_last_row + 3
    chart1 = BarChart()
    chart1.type = "col"
    chart1.grouping = "clustered"
    chart1.title = "Lowest In-Stock Price by Store (BDT)"
    chart1.y_axis.title = "BDT (৳)"
    chart1.y_axis.majorGridlines = None
    data_ref1 = Reference(ws, min_col=2, max_col=1 + n_stores, min_row=8, max_row=8 + len(CATEGORIES))
    cats_ref1 = Reference(ws, min_col=1, min_row=9, max_row=8 + len(CATEGORIES))
    chart1.add_data(data_ref1, titles_from_data=True)
    chart1.set_categories(cats_ref1)
    chart1.width = 21
    chart1.height = 10.5
    chart1.legend.position = "b"
    ws.add_chart(chart1, f"A{chart_row}")

    chart2 = BarChart()
    chart2.type = "col"
    chart2.grouping = "clustered"
    chart2.title = "Average In-Stock Price by Store (BDT)"
    chart2.y_axis.title = "BDT (৳)"
    data_ref2 = Reference(ws, min_col=2, max_col=1 + n_stores, min_row=avg_header_row, max_row=avg_last_row)
    cats_ref2 = Reference(ws, min_col=1, min_row=avg_header_row + 1, max_row=avg_last_row)
    chart2.add_data(data_ref2, titles_from_data=True)
    chart2.set_categories(cats_ref2)
    chart2.width = 21
    chart2.height = 10.5
    chart2.legend.position = "b"
    ws.add_chart(chart2, f"H{chart_row}")

    # Column widths
    ws.column_dimensions["A"].width = 14
    for col_idx in range(2, 2 + n_stores):
        ws.column_dimensions[get_column_letter(col_idx)].width = 13
    ws.column_dimensions[get_column_letter(2 + n_stores)].width = 13
    ws.column_dimensions[get_column_letter(3 + n_stores)].width = 15
    ws.column_dimensions[get_column_letter(4 + n_stores)].width = 12
    ws.column_dimensions[get_column_letter(5 + n_stores)].width = 13
    ws.column_dimensions[get_column_letter(6 + n_stores)].width = 48


def _build_comparison_sheet(ws, rows: list[dict[str, Any]], date_str: str) -> None:
    """Compare lowest in-stock prices across all stores grouped by Category + Bus Speed."""
    headers = ["Category", "Bus Speed", *STORES, "Best Price", "Best Store", "Total In-Stock"]
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    t = ws.cell(row=1, column=1, value=f"Multi-Store Side-by-Side Comparison by Speed  •  {date_str}")
    t.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    t.fill = PatternFill("solid", fgColor=NAVY)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row=2, column=c_idx, value=h)
    _style_header_row(ws, 2, 1, len(headers), fill_hex=INDIGO, height=24)

    groups: dict[tuple[str, str, str], dict[str, list[int]]] = defaultdict(lambda: {s: [] for s in STORES})
    for r in rows:
        if r["stock"] == "In Stock" and r["price"] is not None:
            key = (r["ram_type"], r["capacity"], r["bus_speed"] or "N/A")
            if r["store"] in groups[key]:
                groups[key][r["store"]].append(r["price"])

    def speed_num(s: str) -> int:
        digits = "".join(ch for ch in s if ch.isdigit())
        return int(digits) if digits else 99999

    sorted_keys = sorted(
        groups.keys(),
        key=lambda k: (k[0], CAP_ORDER.get(k[1], 9), speed_num(k[2])),
    )

    n_stores = len(STORES)
    for idx, (rtype, cap, speed) in enumerate(sorted_keys, start=3):
        by_store = groups[(rtype, cap, speed)]
        mins = [min(by_store[s]) if by_store[s] else None for s in STORES]
        valid_mins = [(price, STORES[i]) for i, price in enumerate(mins) if price is not None]
        best_price, best_store = min(valid_mins) if valid_mins else (None, "—")
        total_qty = sum(len(v) for v in by_store.values())

        vals = [f"{rtype} {cap}", speed, *mins, best_price, best_store, total_qty]
        for c_idx, v in enumerate(vals, start=1):
            c = ws.cell(row=idx, column=c_idx, value=v)
            c.border = BORDER
            c.font = BOLD_FONT if c_idx in (1, 3 + n_stores, 4 + n_stores) else BODY_FONT
            c.alignment = Alignment(
                horizontal="left" if c_idx == 1 else ("center" if c_idx in (2, 4 + n_stores, 5 + n_stores) else "right"),
                vertical="center",
            )
            if 3 <= c_idx <= 3 + n_stores and v is not None:
                c.number_format = CURRENCY_FMT
            if 3 <= c_idx < 3 + n_stores and v is not None and v == best_price:
                c.fill = PatternFill("solid", fgColor=BEST_BG)
                c.font = Font(name="Calibri", size=10, bold=True, color=GREEN_FG)
            elif idx % 2 == 0:
                c.fill = PatternFill("solid", fgColor=ROW_ALT)

    ws.freeze_panes = "C3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(headers))}{max(2, len(sorted_keys) + 2)}"
    _autofit_columns(ws)


def _build_history_sheet(ws, history: dict[str, Any]) -> None:
    dates = history.get("dates", [])
    headers = ["Store", "Type", "Capacity", "Bus Speed", "Brand", "Product Name", "Latest Stock"]
    headers.extend(dates)
    headers.extend(["Change (৳)", "Change (%)", "Trend"])

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    t = ws.cell(
        row=1,
        column=1,
        value=f"Price History & Date Comparison  •  {len(dates)} Date(s): {', '.join(dates)}",
    )
    t.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    t.fill = PatternFill("solid", fgColor=NAVY)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row=2, column=c_idx, value=h)
    _style_header_row(ws, 2, 1, len(headers), fill_hex=INDIGO, height=24)

    entries = list(history.get("products", {}).values())
    entries.sort(
        key=lambda e: (
            e.get("ram_type") or "ZZ",
            CAP_ORDER.get(e.get("capacity"), 9),
            e.get("store", ""),
            e.get("name", ""),
        )
    )

    for idx, entry in enumerate(entries, start=3):
        hist = entry.get("history", {})
        latest_date, latest_rec = _latest_record(entry, dates)
        latest_stock = latest_rec.get("stock", "") if latest_rec else ""
        latest_price = latest_rec.get("price") if latest_rec else None

        # Compare latest price vs earliest different prior snapshot (or previous date)
        prev_price = None
        for d in reversed(dates):
            if d == latest_date:
                continue
            rec = hist.get(d)
            if rec and rec.get("price") is not None:
                prev_price = rec["price"]
                break

        diff = (latest_price - prev_price) if (latest_price is not None and prev_price is not None) else None
        pct = (diff / prev_price) if (diff is not None and prev_price) else None
        if diff is None:
            trend = "New" if len(dates) > 1 else "Baseline"
        elif diff < 0:
            trend = "▼ Dropped"
        elif diff > 0:
            trend = "▲ Increased"
        else:
            trend = "— Same"

        vals: list[Any] = [
            entry.get("store", ""),
            entry.get("ram_type", ""),
            entry.get("capacity", ""),
            entry.get("bus_speed", ""),
            entry.get("brand", ""),
            entry.get("name", ""),
            latest_stock,
        ]
        for d in dates:
            vals.append(hist[d]["price"] if d in hist else None)
        vals.extend([diff, pct, trend])

        for c_idx, v in enumerate(vals, start=1):
            c = ws.cell(row=idx, column=c_idx, value=v)
            c.border = BORDER
            c.font = BODY_FONT
            c.alignment = Alignment(vertical="center")
            if idx % 2 == 0:
                c.fill = PatternFill("solid", fgColor=ROW_ALT)

            if c_idx in (2, 3, 4, 7, len(headers)):
                c.alignment = Alignment(horizontal="center", vertical="center")
            if c_idx == 7:
                _apply_stock_style(c, latest_stock)
            if 8 <= c_idx < 8 + len(dates):
                c.alignment = Alignment(horizontal="right", vertical="center")
                if v is not None:
                    c.number_format = CURRENCY_FMT
            if c_idx == 8 + len(dates):
                c.alignment = Alignment(horizontal="right", vertical="center")
                if v is not None:
                    c.number_format = DIFF_FMT
            if c_idx == 9 + len(dates):
                c.alignment = Alignment(horizontal="right", vertical="center")
                if v is not None:
                    c.number_format = PCT_FMT
            if c_idx in (8 + len(dates), 9 + len(dates), 10 + len(dates)):
                if diff is not None and diff < 0:
                    c.fill = PatternFill("solid", fgColor=GREEN_BG)
                    c.font = Font(name="Calibri", size=10, bold=True, color=GREEN_FG)
                elif diff is not None and diff > 0:
                    c.fill = PatternFill("solid", fgColor=RED_BG)
                    c.font = Font(name="Calibri", size=10, bold=True, color=RED_FG)

    ws.freeze_panes = "G3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(headers))}{max(2, len(entries) + 2)}"
    _autofit_columns(ws)
    ws.column_dimensions["F"].width = 50


def build_excel_report(history: dict[str, Any], date_str: str) -> tuple[Path, Path | None]:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    rows = _build_latest_rows(history, date_str)

    wb = Workbook()
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    _build_dashboard_sheet(ws_dash, rows, history, date_str)

    ws_comp = wb.create_sheet("Store Comparison")
    _build_comparison_sheet(ws_comp, rows, date_str)

    ws_hist = wb.create_sheet("Price History & Diff")
    _build_history_sheet(ws_hist, history)

    ws_all = wb.create_sheet("All Products")
    _populate_product_sheet(ws_all, "All DDR4 & DDR5 (8GB / 16GB / 32GB) Desktop RAM", rows, date_str)

    for rtype, cap in CATEGORIES:
        cat_rows = [r for r in rows if r["ram_type"] == rtype and r["capacity"] == cap]
        ws_cat = wb.create_sheet(f"{rtype} {cap}")
        _populate_product_sheet(ws_cat, f"{rtype} {cap} Desktop RAM", cat_rows, date_str)

    dated_path = OUTPUT_DIR / f"RAM_Price_Tracker_{date_str}.xlsx"
    latest_path: Path | None = OUTPUT_DIR / "RAM_Price_Tracker_LATEST.xlsx"
    try:
        wb.save(dated_path)
    except PermissionError:
        alt_path = OUTPUT_DIR / f"RAM_Price_Tracker_{date_str}_new.xlsx"
        print(f"  WARNING: {dated_path.name} is open in Excel. Saved to {alt_path.name} instead.")
        wb.save(alt_path)
        dated_path = alt_path
    try:
        wb.save(latest_path)
    except PermissionError:
        print(
            f"  WARNING: {latest_path.name} is open in Excel — close it and re-run "
            f"if you want the LATEST copy overwritten."
        )
        latest_path = None
    return dated_path, latest_path


def build_html_dashboard(history: dict[str, Any], date_str: str) -> Path:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    payload_json = json.dumps(
        {
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "latest_date": date_str,
            "dates": history.get("dates", []),
            "products": list(history.get("products", {}).values()),
        },
        ensure_ascii=False,
    )

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>BD RAM Price Tracker & Comparator</title>
<style>
  :root {{
    --bg: #f1f5f9;
    --card: #ffffff;
    --text: #0f172a;
    --muted: #64748b;
    --border: #e2e8f0;
    --primary: #3730a3;
    --primary-light: #eef2ff;
    --green-bg: #dcfce7;
    --green-fg: #166534;
    --red-bg: #fee2e2;
    --red-fg: #991b1b;
    --amber-bg: #fef3c7;
    --amber-fg: #92400e;
  }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    background: var(--bg);
    color: var(--text);
    line-height: 1.45;
  }}
  header {{
    background: linear-gradient(135deg, #1e293b 0%, #3730a3 100%);
    color: #fff;
    padding: 24px 32px;
    box-shadow: 0 2px 12px rgba(15, 23, 42, 0.15);
  }}
  header h1 {{ font-size: 1.5rem; margin-bottom: 4px; }}
  header p {{ color: #cbd5e1; font-size: 0.9rem; }}
  main {{ max-width: 1400px; margin: 0 auto; padding: 24px; }}
  .kpi-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
    gap: 16px;
    margin-bottom: 24px;
  }}
  .kpi {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 18px 20px;
    box-shadow: 0 1px 3px rgba(0,0,0,0.04);
  }}
  .kpi .label {{ font-size: 0.75rem; text-transform: uppercase; letter-spacing: 0.05em; color: var(--muted); font-weight: 600; }}
  .kpi .value {{ font-size: 1.6rem; font-weight: 700; color: var(--primary); margin-top: 4px; }}
  .kpi .sub {{ font-size: 0.8rem; color: var(--muted); margin-top: 2px; }}
  .compare-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(280px, 1fr));
    gap: 16px;
    margin-bottom: 24px;
  }}
  .cat-card {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 18px;
  }}
  .cat-card h3 {{ font-size: 1rem; margin-bottom: 12px; display: flex; justify-content: space-between; align-items: center; }}
  .bar-row {{ margin-bottom: 10px; }}
  .bar-meta {{ display: flex; justify-content: space-between; font-size: 0.85rem; margin-bottom: 4px; }}
  .bar-track {{ background: #e2e8f0; border-radius: 6px; height: 10px; overflow: hidden; }}
  .bar-fill {{ height: 100%; border-radius: 6px; background: #6366f1; }}
  .bar-fill.best {{ background: #10b981; }}
  .controls {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 16px;
    margin-bottom: 16px;
    display: flex;
    flex-wrap: wrap;
    gap: 12px;
    align-items: end;
  }}
  .control {{ display: flex; flex-direction: column; gap: 4px; }}
  .control label {{ font-size: 0.72rem; font-weight: 600; color: var(--muted); text-transform: uppercase; }}
  .control input, .control select {{
    padding: 8px 10px;
    border: 1px solid var(--border);
    border-radius: 8px;
    font-size: 0.88rem;
    background: #fff;
    color: var(--text);
  }}
  .control input[type="search"] {{ min-width: 240px; }}
  .table-wrap {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    overflow-x: auto;
    box-shadow: 0 1px 3px rgba(0,0,0,0.04);
  }}
  table {{ width: 100%; border-collapse: collapse; font-size: 0.86rem; }}
  thead {{ background: #f8fafc; position: sticky; top: 0; }}
  th {{
    text-align: left;
    padding: 12px 10px;
    border-bottom: 2px solid var(--border);
    font-weight: 600;
    color: #334155;
    cursor: pointer;
    user-select: none;
    white-space: nowrap;
  }}
  td {{ padding: 10px; border-bottom: 1px solid var(--border); vertical-align: middle; }}
  tr:hover td {{ background: #f8fafc; }}
  .badge {{
    display: inline-block;
    padding: 3px 8px;
    border-radius: 999px;
    font-size: 0.74rem;
    font-weight: 600;
    white-space: nowrap;
  }}
  .in-stock {{ background: var(--green-bg); color: var(--green-fg); }}
  .out-stock {{ background: var(--red-bg); color: var(--red-fg); }}
  .other-stock {{ background: var(--amber-bg); color: var(--amber-fg); }}
  .diff-down {{ color: var(--green-fg); font-weight: 700; }}
  .diff-up {{ color: var(--red-fg); font-weight: 700; }}
  .price {{ font-weight: 700; white-space: nowrap; }}
  a.prod-link {{ color: var(--primary); text-decoration: none; font-weight: 500; }}
  a.prod-link:hover {{ text-decoration: underline; }}
  .empty {{ padding: 32px; text-align: center; color: var(--muted); }}
</style>
</head>
<body>
<header>
  <h1>BD Desktop RAM Price Tracker &amp; Comparator</h1>
  <p id="subtitle">8 BD Stores — DDR4 &amp; DDR5 (8GB, 16GB &amp; 32GB)</p>
</header>
<main>
  <div class="kpi-grid" id="kpis"></div>
  <div class="compare-grid" id="catCards"></div>

  <div class="controls">
    <div class="control">
      <label>Search</label>
      <input type="search" id="search" placeholder="Search brand, model, MHz..." />
    </div>
    <div class="control">
      <label>Store</label>
      <select id="storeFilter">
        <option value="">All Stores (8)</option>
        <option value="Star Tech">Star Tech</option>
        <option value="Potaka IT">Potaka IT</option>
        <option value="Ryans">Ryans</option>
        <option value="TechLand">TechLand</option>
        <option value="Skyland">Skyland</option>
        <option value="PCB Store">PCB Store</option>
        <option value="UltraTech">UltraTech</option>
        <option value="UCC">UCC</option>
      </select>
    </div>
    <div class="control">
      <label>Type</label>
      <select id="typeFilter">
        <option value="">DDR4 &amp; DDR5</option>
        <option value="DDR4">DDR4</option>
        <option value="DDR5">DDR5</option>
      </select>
    </div>
    <div class="control">
      <label>Capacity</label>
      <select id="capFilter">
        <option value="">8GB, 16GB &amp; 32GB</option>
        <option value="8GB">8GB</option>
        <option value="16GB">16GB</option>
        <option value="32GB">32GB</option>
      </select>
    </div>
    <div class="control">
      <label>Stock</label>
      <select id="stockFilter">
        <option value="in">In Stock Only</option>
        <option value="">All Status</option>
      </select>
    </div>
    <div class="control">
      <label>Compare Date</label>
      <select id="compareDate"></select>
    </div>
    <div class="control">
      <label>Active Date</label>
      <select id="activeDate"></select>
    </div>
    <div class="control">
      <label>Sort By</label>
      <select id="sortBy">
        <option value="price_asc">Lowest Price First</option>
        <option value="price_desc">Highest Price First</option>
        <option value="diff_asc">Biggest Price Drop</option>
        <option value="diff_desc">Biggest Price Increase</option>
        <option value="name_asc">Name (A → Z)</option>
      </select>
    </div>
  </div>

  <div class="table-wrap">
    <table>
      <thead>
        <tr>
          <th>Store</th>
          <th>Type</th>
          <th>Cap</th>
          <th>Speed</th>
          <th>Brand</th>
          <th>Product Name</th>
          <th>Price</th>
          <th>Change</th>
          <th>Stock</th>
        </tr>
      </thead>
      <tbody id="tbody"></tbody>
    </table>
  </div>
</main>

<script>
const DATA = {payload_json};
const STORES = ["Star Tech", "Potaka IT", "Ryans", "TechLand", "Skyland", "PCB Store", "UltraTech", "UCC"];
const CATS = [["DDR4","8GB"],["DDR4","16GB"],["DDR4","32GB"],["DDR5","8GB"],["DDR5","16GB"],["DDR5","32GB"]];

const fmt = n => n == null ? "—" : n.toLocaleString("en-US") + " ৳";
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({{"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}}[c]));

const activeSel = document.getElementById("activeDate");
const compareSel = document.getElementById("compareDate");

DATA.dates.slice().reverse().forEach((d, idx) => {{
  const o1 = new Option(d, d, idx === 0, idx === 0);
  activeSel.add(o1);
}});
compareSel.add(new Option("None", "", DATA.dates.length < 2, DATA.dates.length < 2));
DATA.dates.slice().reverse().forEach((d, idx) => {{
  const isPrev = DATA.dates.length >= 2 && idx === 1;
  compareSel.add(new Option(d, d, isPrev, isPrev));
}});

document.getElementById("subtitle").textContent =
  `${{STORES.join(" • ")}} — DDR4 & DDR5 (8GB, 16GB & 32GB)  |  Updated: ${{DATA.generated_at}}  |  Dates: ${{DATA.dates.join(", ")}}`;

function getRows() {{
  const aDate = activeSel.value;
  const cDate = compareSel.value;
  return DATA.products.map(p => {{
    const cur = p.history[aDate];
    if (!cur) return null;
    const prev = cDate && cDate !== aDate ? p.history[cDate] : null;
    const diff = (cur.price != null && prev && prev.price != null) ? cur.price - prev.price : null;
    return {{ ...p, price: cur.price, regular_price: cur.regular_price, stock: cur.stock, prev_price: prev ? prev.price : null, diff }};
  }}).filter(Boolean);
}}

function render() {{
  const allRows = getRows();
  const inStock = allRows.filter(r => r.stock === "In Stock" && r.price != null);
  const dropped = allRows.filter(r => r.diff != null && r.diff < 0).length;

  // KPIs
  document.getElementById("kpis").innerHTML = `
    <div class="kpi"><div class="label">Tracked Products</div><div class="value">${{allRows.length}}</div><div class="sub">Active date: ${{activeSel.value}}</div></div>
    <div class="kpi"><div class="label">In Stock</div><div class="value">${{inStock.length}}</div><div class="sub">Across ${{STORES.length}} BD stores</div></div>
    <div class="kpi"><div class="label">Lowest Price</div><div class="value">${{fmt(inStock.length ? Math.min(...inStock.map(r => r.price)) : null)}}</div><div class="sub">Across all categories</div></div>
    <div class="kpi"><div class="label">Price Drops</div><div class="value">${{dropped}}</div><div class="sub">vs ${{compareSel.value || "no compare date"}}</div></div>
  `;

  // Category store comparison bars
  document.getElementById("catCards").innerHTML = CATS.map(([t, c]) => {{
    const subset = inStock.filter(r => r.ram_type === t && r.capacity === c);
    const byStore = STORES.map(s => {{
      const prices = subset.filter(r => r.store === s).map(r => r.price);
      return {{ store: s, min: prices.length ? Math.min(...prices) : null, count: prices.length }};
    }});
    const valid = byStore.filter(x => x.min != null).map(x => x.min);
    const best = valid.length ? Math.min(...valid) : null;
    const maxv = valid.length ? Math.max(...valid) : 1;
    return `<div class="cat-card">
      <h3><span>${{t}} ${{c}}</span><span style="font-size:0.8rem;color:#64748b">${{subset.length}} in stock</span></h3>
      ${{byStore.map(x => {{
        const pct = x.min ? Math.max(18, Math.round((x.min / maxv) * 100)) : 0;
        const isBest = x.min != null && x.min === best;
        return `<div class="bar-row">
          <div class="bar-meta"><span>${{x.store}} (${{x.count}})</span><strong style="color:${{isBest ? '#059669' : '#0f172a'}}">${{fmt(x.min)}}${{isBest ? ' ★' : ''}}</strong></div>
          <div class="bar-track"><div class="bar-fill ${{isBest ? 'best' : ''}}" style="width:${{pct}}%"></div></div>
        </div>`;
      }}).join("")}}
    </div>`;
  }}).join("");

  // Filters
  const q = document.getElementById("search").value.trim().toLowerCase();
  const st = document.getElementById("storeFilter").value;
  const ty = document.getElementById("typeFilter").value;
  const ca = document.getElementById("capFilter").value;
  const sk = document.getElementById("stockFilter").value;
  const so = document.getElementById("sortBy").value;

  let filtered = allRows.filter(r => {{
    if (st && r.store !== st) return false;
    if (ty && r.ram_type !== ty) return false;
    if (ca && r.capacity !== ca) return false;
    if (sk === "in" && r.stock !== "In Stock") return false;
    if (q && !(r.name + " " + r.brand + " " + r.bus_speed + " " + r.store).toLowerCase().includes(q)) return false;
    return true;
  }});

  filtered.sort((a, b) => {{
    if (so === "price_asc") return (a.price ?? 9e9) - (b.price ?? 9e9);
    if (so === "price_desc") return (b.price ?? -1) - (a.price ?? -1);
    if (so === "diff_asc") return (a.diff ?? 9e9) - (b.diff ?? 9e9);
    if (so === "diff_desc") return (b.diff ?? -9e9) - (a.diff ?? -9e9);
    return a.name.localeCompare(b.name);
  }});

  const tbody = document.getElementById("tbody");
  if (!filtered.length) {{
    tbody.innerHTML = `<tr><td colspan="9" class="empty">No matching RAM listings found.</td></tr>`;
    return;
  }}
  tbody.innerHTML = filtered.map(r => {{
    const sClass = r.stock === "In Stock" ? "in-stock" : (r.stock === "Out of Stock" ? "out-stock" : "other-stock");
    let diffHtml = "—";
    if (r.diff != null) {{
      if (r.diff < 0) diffHtml = `<span class="diff-down">▼ ${{fmt(Math.abs(r.diff))}}</span>`;
      else if (r.diff > 0) diffHtml = `<span class="diff-up">▲ ${{fmt(r.diff)}}</span>`;
      else diffHtml = `<span style="color:#64748b">Same</span>`;
    }}
    return `<tr>
      <td>${{esc(r.store)}}</td>
      <td>${{esc(r.ram_type)}}</td>
      <td>${{esc(r.capacity)}}</td>
      <td>${{esc(r.bus_speed)}}</td>
      <td>${{esc(r.brand)}}</td>
      <td><a class="prod-link" href="${{esc(r.url)}}" target="_blank" rel="noopener">${{esc(r.name)}}</a></td>
      <td class="price">${{fmt(r.price)}}</td>
      <td>${{diffHtml}}</td>
      <td><span class="badge ${{sClass}}">${{esc(r.stock)}}</span></td>
    </tr>`;
  }}).join("");
}}

["search","storeFilter","typeFilter","capFilter","stockFilter","compareDate","activeDate","sortBy"].forEach(id => {{
  document.getElementById(id).addEventListener("input", render);
  document.getElementById(id).addEventListener("change", render);
}});

render();
</script>
</body>
</html>
"""
    html_path = OUTPUT_DIR / "RAM_Price_Dashboard.html"
    html_path.write_text(html, encoding="utf-8")
    return html_path
