#!/usr/bin/env python3
"""Turn a messy sales CSV export into a formatted multi-sheet Excel report.

Usage:
    python report_builder.py sample_data/raw_sales.csv -o output/sales_report.xlsx
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

REQUIRED_COLUMNS = [
    "Order ID", "Order Date", "Customer", "Region", "Category",
    "Product", "Quantity", "Unit Price", "Status",
]

DATE_FORMATS = [
    "%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y", "%d-%b-%Y", "%b %d, %Y",
    "%B %d, %Y", "%d %b %Y",
]

CLEAN_HEADERS = REQUIRED_COLUMNS + ["Revenue", "Month"]

HEADER_FILL = PatternFill("solid", fgColor="1F5F4A")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=16, color="1F5F4A")
LABEL_FONT = Font(bold=True)
ALT_FILL = PatternFill("solid", fgColor="F2F6F4")
THIN = Side(style="thin", color="C9D3CE")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '"$"#,##0.00'
PERCENT = "0.0%"


class ReportError(Exception):
    """Raised for problems with the input file."""


@dataclass
class CleanResult:
    rows: list[dict] = field(default_factory=list)
    duplicates_removed: int = 0
    blank_rows_removed: int = 0
    rejected: list[tuple[int, str]] = field(default_factory=list)  # (source line, reason)
    total_input_rows: int = 0


# ------------------------------------------------------------------ cleaning

def normalize_header(name: str) -> str:
    return re.sub(r"[\s_]+", " ", name.strip()).lower()


def clean_text(value: str | None) -> str:
    return re.sub(r"\s+", " ", (value or "").strip())


def title_case(value: str) -> str:
    words = clean_text(value).split(" ")
    out = []
    for i, word in enumerate(words):
        lower = word.lower()
        out.append(lower if i > 0 and lower in {"and", "of", "the"} else lower.capitalize())
    return " ".join(w for w in out if w)


def parse_date(value: str) -> date | None:
    value = clean_text(value)
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            continue
    return None


def parse_number(value: str) -> float | None:
    value = clean_text(value)
    value = re.sub(r"(?i)^(cad|usd|c\$)\s*", "", value)
    value = value.replace("$", "").replace(",", "").strip()
    if value.startswith("(") and value.endswith(")"):
        value = "-" + value[1:-1]
    try:
        return float(value)
    except ValueError:
        return None


def read_rows(path: str | Path) -> list[tuple[int, dict]]:
    path = Path(path)
    if not path.exists():
        raise ReportError(f"Input file not found: {path}")

    with path.open(newline="", encoding="utf-8-sig") as fh:
        reader = csv.reader(fh)
        try:
            header = next(reader)
        except StopIteration:
            raise ReportError(f"Input file is empty: {path}") from None

        lookup = {normalize_header(h): i for i, h in enumerate(header)}
        missing = [c for c in REQUIRED_COLUMNS if normalize_header(c) not in lookup]
        if missing:
            raise ReportError("Input file is missing column(s): " + ", ".join(missing))

        rows = []
        for line_no, raw in enumerate(reader, start=2):
            record = {}
            for col in REQUIRED_COLUMNS:
                idx = lookup[normalize_header(col)]
                record[col] = raw[idx] if idx < len(raw) else ""
            rows.append((line_no, record))
    return rows


def clean_rows(raw_rows: list[tuple[int, dict]]) -> CleanResult:
    result = CleanResult(total_input_rows=len(raw_rows))
    seen: set[tuple] = set()

    for line_no, raw in raw_rows:
        if not any(clean_text(v) for v in raw.values()):
            result.blank_rows_removed += 1
            continue

        order_id = clean_text(raw["Order ID"]).upper()
        if not order_id:
            result.rejected.append((line_no, "missing order ID"))
            continue

        order_date = parse_date(raw["Order Date"])
        if order_date is None:
            result.rejected.append((line_no, f"unreadable date '{clean_text(raw['Order Date'])}'"))
            continue

        quantity = parse_number(raw["Quantity"])
        if quantity is None or quantity <= 0 or quantity != int(quantity):
            result.rejected.append((line_no, f"invalid quantity '{clean_text(raw['Quantity'])}'"))
            continue

        price = parse_number(raw["Unit Price"])
        if price is None or price < 0:
            result.rejected.append((line_no, f"invalid unit price '{clean_text(raw['Unit Price'])}'"))
            continue

        row = {
            "Order ID": order_id,
            "Order Date": order_date,
            "Customer": clean_text(raw["Customer"]) or "Unknown",
            "Region": title_case(raw["Region"]) or "Unknown",
            "Category": title_case(raw["Category"]) or "Uncategorized",
            "Product": clean_text(raw["Product"]) or "Unknown",
            "Quantity": int(quantity),
            "Unit Price": round(price, 2),
            "Status": title_case(raw["Status"]) or "Unknown",
        }

        key = tuple(row.values())
        if key in seen:
            result.duplicates_removed += 1
            continue
        seen.add(key)
        result.rows.append(row)

    result.rows.sort(key=lambda r: (r["Order Date"], r["Order ID"]))
    return result


# ----------------------------------------------------------------- workbook

def style_header(ws, row: int, first_col: int, last_col: int):
    for col in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BOX


def autofit(ws, skip_title_row: bool = True, min_width: int = 10, max_width: int = 45):
    widths: dict[int, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            if skip_title_row and cell.row == 1:
                continue  # the merged-looking title shouldn't stretch column A
            text = str(cell.value)
            if text.startswith("="):
                text = "0,000,000.00"  # formula cells show numbers or dates
            widths[cell.column] = max(widths.get(cell.column, 0), len(text))
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = min(max(width + 3, min_width), max_width)


def data_range(column: str, n_rows: int) -> str:
    last = max(n_rows + 1, 2)
    return f"'Clean Data'!${column}$2:${column}${last}"


def build_clean_data_sheet(wb: Workbook, rows: list[dict]):
    ws = wb.active
    ws.title = "Clean Data"
    ws.append(CLEAN_HEADERS)
    style_header(ws, 1, 1, len(CLEAN_HEADERS))

    for i, row in enumerate(rows, start=2):
        ws.append([
            row["Order ID"], row["Order Date"], row["Customer"], row["Region"],
            row["Category"], row["Product"], row["Quantity"], row["Unit Price"],
            row["Status"],
            f"=G{i}*H{i}",
            f'=TEXT(B{i},"yyyy-mm")',
        ])
        ws.cell(row=i, column=2).number_format = "yyyy-mm-dd"
        ws.cell(row=i, column=8).number_format = MONEY
        ws.cell(row=i, column=10).number_format = MONEY

    last = max(len(rows) + 1, 2)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(CLEAN_HEADERS))}{last}"
    autofit(ws, skip_title_row=False)
    return ws


def build_category_sheet(wb: Workbook, rows: list[dict]):
    ws = wb.create_sheet("By Category")
    ws["A1"] = "Sales by Category"
    ws["A1"].font = TITLE_FONT

    headers = ["Category", "Orders", "Units Sold", "Revenue", "Average Order", "Share of Revenue"]
    for col, name in enumerate(headers, start=1):
        ws.cell(row=3, column=col, value=name)
    style_header(ws, 3, 1, len(headers))

    n = len(rows)
    categories = sorted({r["Category"] for r in rows if r["Status"] != "Cancelled"})
    first = 4
    total_row = first + len(categories)
    for offset, cat in enumerate(categories):
        r = first + offset
        ws.cell(row=r, column=1, value=cat)
        ws.cell(row=r, column=2, value=f'=COUNTIFS({data_range("E", n)},A{r},{data_range("I", n)},"<>Cancelled")')
        ws.cell(row=r, column=3, value=f'=SUMIFS({data_range("G", n)},{data_range("E", n)},A{r},{data_range("I", n)},"<>Cancelled")')
        ws.cell(row=r, column=4, value=f'=SUMIFS({data_range("J", n)},{data_range("E", n)},A{r},{data_range("I", n)},"<>Cancelled")')
        ws.cell(row=r, column=5, value=f"=IF(B{r}=0,0,D{r}/B{r})")
        ws.cell(row=r, column=6, value=f"=IF($D${total_row}=0,0,D{r}/$D${total_row})")

    last_cat = max(total_row - 1, first)
    ws.cell(row=total_row, column=1, value="Total")
    for col, letter in ((2, "B"), (3, "C"), (4, "D")):
        ws.cell(row=total_row, column=col, value=f"=SUM({letter}{first}:{letter}{last_cat})")
    ws.cell(row=total_row, column=5, value=f"=IF(B{total_row}=0,0,D{total_row}/B{total_row})")
    ws.cell(row=total_row, column=6, value=f"=SUM(F{first}:F{last_cat})")

    for r in range(first, total_row + 1):
        for col in (4, 5):
            ws.cell(row=r, column=col).number_format = MONEY
        ws.cell(row=r, column=6).number_format = PERCENT
        for col in (2, 3):
            ws.cell(row=r, column=col).number_format = "#,##0"
        for col in range(1, 7):
            ws.cell(row=r, column=col).border = BOX
            if (r - first) % 2 == 1 and r != total_row:
                ws.cell(row=r, column=col).fill = ALT_FILL
    for col in range(1, 7):
        ws.cell(row=total_row, column=col).font = LABEL_FONT

    if categories:
        chart = BarChart()
        chart.type = "col"
        chart.title = "Revenue by Category"
        chart.y_axis.title = "Revenue"
        chart.legend = None
        data = Reference(ws, min_col=4, min_row=3, max_row=total_row - 1)
        cats = Reference(ws, min_col=1, min_row=first, max_row=total_row - 1)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.height = 8
        chart.width = 16
        ws.add_chart(chart, "H3")

    ws.freeze_panes = "A4"
    autofit(ws)
    return ws


def build_monthly_sheet(wb: Workbook, rows: list[dict]):
    ws = wb.create_sheet("Monthly Trends")
    ws["A1"] = "Monthly Trends"
    ws["A1"].font = TITLE_FONT

    headers = ["Month", "Month Start", "Orders", "Revenue", "Average Order", "Cancelled Orders", "Change vs Previous"]
    for col, name in enumerate(headers, start=1):
        ws.cell(row=3, column=col, value=name)
    style_header(ws, 3, 1, len(headers))

    n = len(rows)
    months = sorted({r["Order Date"].replace(day=1) for r in rows})
    first = 4
    for offset, month in enumerate(months):
        r = first + offset
        ws.cell(row=r, column=1, value=month.strftime("%b %Y"))
        ws.cell(row=r, column=2, value=month).number_format = "yyyy-mm-dd"
        # The Month column on Clean Data stores text like 2026-01.
        key = f'TEXT(B{r},"yyyy-mm")'
        ws.cell(row=r, column=3, value=f'=COUNTIFS({data_range("K", n)},{key},{data_range("I", n)},"<>Cancelled")')
        ws.cell(row=r, column=4, value=f'=SUMIFS({data_range("J", n)},{data_range("K", n)},{key},{data_range("I", n)},"<>Cancelled")')
        ws.cell(row=r, column=5, value=f"=IF(C{r}=0,0,D{r}/C{r})")
        ws.cell(row=r, column=6, value=f'=COUNTIFS({data_range("K", n)},{key},{data_range("I", n)},"Cancelled")')
        if offset == 0:
            ws.cell(row=r, column=7, value="-")
        else:
            ws.cell(row=r, column=7, value=f'=IF(D{r - 1}=0,"-",(D{r}-D{r - 1})/D{r - 1})')

    last = first + len(months) - 1
    for r in range(first, last + 1):
        for col in (4, 5):
            ws.cell(row=r, column=col).number_format = MONEY
        ws.cell(row=r, column=7).number_format = "+0.0%;-0.0%;0.0%"
        for col in range(1, 8):
            ws.cell(row=r, column=col).border = BOX

    if months:
        chart = LineChart()
        chart.title = "Revenue by Month"
        chart.y_axis.title = "Revenue"
        chart.legend = None
        chart.style = 12
        data = Reference(ws, min_col=4, min_row=3, max_row=last)
        cats = Reference(ws, min_col=1, min_row=first, max_row=last)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.height = 8
        chart.width = 18
        ws.add_chart(chart, "I3")

    ws.freeze_panes = "A4"
    autofit(ws)
    return ws


def build_summary_sheet(wb: Workbook, result: CleanResult, source_name: str):
    ws = wb.create_sheet("Summary", 0)
    rows = result.rows
    n = len(rows)

    ws["A1"] = "Sales Report"
    ws["A1"].font = TITLE_FONT
    note_font = Font(italic=True, color="5B6661")
    ws["A2"] = f"Source: {source_name}"
    ws["B2"] = f"Generated: {datetime.now():%Y-%m-%d %H:%M}"
    ws["A2"].font = note_font
    ws["B2"].font = note_font

    ws["A4"] = "Key figures"
    ws["A4"].font = Font(bold=True, size=12)
    ws["A5"], ws["B5"] = "Metric", "Value"
    style_header(ws, 5, 1, 2)

    status = data_range("I", n)
    revenue = data_range("J", n)
    qty = data_range("G", n)
    metrics = [
        ("Total revenue (excl. cancelled)", f'=SUMIF({status},"<>Cancelled",{revenue})', MONEY),
        ("Completed orders", f'=COUNTIF({status},"Completed")', "#,##0"),
        ("Pending orders", f'=COUNTIF({status},"Pending")', "#,##0"),
        ("Cancelled orders", f'=COUNTIF({status},"Cancelled")', "#,##0"),
        ("Orders counted (excl. cancelled)", f'=COUNTIF({status},"<>Cancelled")', "#,##0"),
        ("Average order value", "=IF(B10=0,0,B6/B10)", MONEY),
        ("Units sold (excl. cancelled)", f'=SUMIF({status},"<>Cancelled",{qty})', "#,##0"),
        ("Average revenue per unit", "=IF(B12=0,0,B6/B12)", MONEY),
    ]
    for i, (label, formula, fmt) in enumerate(metrics, start=6):
        ws.cell(row=i, column=1, value=label).border = BOX
        cell = ws.cell(row=i, column=2, value=formula)
        cell.number_format = fmt
        cell.border = BOX

    # Revenue by region
    start = 16
    ws.cell(row=start - 1, column=1, value="Revenue by region").font = Font(bold=True, size=12)
    for col, name in enumerate(["Region", "Orders", "Revenue", "Share of Revenue"], start=1):
        ws.cell(row=start, column=col, value=name)
    style_header(ws, start, 1, 4)

    regions = sorted({r["Region"] for r in rows if r["Status"] != "Cancelled"})
    region_col = data_range("D", n)
    first = start + 1
    total_row = first + len(regions)
    for offset, region in enumerate(regions):
        r = first + offset
        ws.cell(row=r, column=1, value=region)
        ws.cell(row=r, column=2, value=f'=COUNTIFS({region_col},A{r},{status},"<>Cancelled")')
        ws.cell(row=r, column=3, value=f'=SUMIFS({revenue},{region_col},A{r},{status},"<>Cancelled")')
        ws.cell(row=r, column=4, value=f"=IF($C${total_row}=0,0,C{r}/$C${total_row})")

    last_region = max(total_row - 1, first)
    ws.cell(row=total_row, column=1, value="Total")
    ws.cell(row=total_row, column=2, value=f"=SUM(B{first}:B{last_region})")
    ws.cell(row=total_row, column=3, value=f"=SUM(C{first}:C{last_region})")
    ws.cell(row=total_row, column=4, value=f"=SUM(D{first}:D{last_region})")
    for r in range(first, total_row + 1):
        ws.cell(row=r, column=3).number_format = MONEY
        ws.cell(row=r, column=4).number_format = PERCENT
        for col in range(1, 5):
            ws.cell(row=r, column=col).border = BOX
    for col in range(1, 5):
        ws.cell(row=total_row, column=col).font = LABEL_FONT

    if regions:
        chart = BarChart()
        chart.type = "bar"
        chart.title = "Revenue by Region"
        chart.legend = None
        data = Reference(ws, min_col=3, min_row=start, max_row=total_row - 1)
        cats = Reference(ws, min_col=1, min_row=first, max_row=total_row - 1)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.height = 7
        chart.width = 14
        ws.add_chart(chart, "F4")

    # Data cleaning log
    log_start = total_row + 3
    ws.cell(row=log_start, column=1, value="Data cleaning").font = Font(bold=True, size=12)
    log_rows = [
        ("Rows in source file", result.total_input_rows),
        ("Blank rows removed", result.blank_rows_removed),
        ("Duplicate rows removed", result.duplicates_removed),
        ("Invalid rows skipped", len(result.rejected)),
        ("Rows in report", len(rows)),
    ]
    for i, (label, value) in enumerate(log_rows, start=log_start + 1):
        ws.cell(row=i, column=1, value=label).border = BOX
        ws.cell(row=i, column=2, value=value).border = BOX

    if result.rejected:
        r = log_start + len(log_rows) + 2
        ws.cell(row=r, column=1, value="Skipped rows (source line: reason)").font = LABEL_FONT
        for j, (line_no, reason) in enumerate(result.rejected, start=1):
            ws.cell(row=r + j, column=1, value=f"Line {line_no}")
            ws.cell(row=r + j, column=2, value=reason)

    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 17
    return ws


def build_report(input_path: str | Path, output_path: str | Path) -> CleanResult:
    raw_rows = read_rows(input_path)
    result = clean_rows(raw_rows)
    if not result.rows:
        raise ReportError("No usable rows found after cleaning; nothing to report.")

    wb = Workbook()
    build_clean_data_sheet(wb, result.rows)
    build_category_sheet(wb, result.rows)
    build_monthly_sheet(wb, result.rows)
    build_summary_sheet(wb, result, Path(input_path).name)
    wb.move_sheet("Clean Data", offset=len(wb.sheetnames))
    wb.active = 0

    # Ask Excel to recalculate all formulas when the file is opened.
    wb.calculation.fullCalcOnLoad = True

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return result


# ---------------------------------------------------------------------- CLI

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Build a formatted Excel sales report from a raw CSV export.",
    )
    parser.add_argument("input", help="raw sales CSV file")
    parser.add_argument("-o", "--output", default="output/sales_report.xlsx",
                        help="where to save the workbook (default: output/sales_report.xlsx)")
    parser.add_argument("--rejected", metavar="CSV",
                        help="also write skipped rows' line numbers and reasons to this CSV")
    args = parser.parse_args(argv)

    try:
        result = build_report(args.input, args.output)
    except ReportError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    print(f"Read {result.total_input_rows} row(s) from {args.input}")
    print(f"  blank rows removed:     {result.blank_rows_removed}")
    print(f"  duplicate rows removed: {result.duplicates_removed}")
    print(f"  invalid rows skipped:   {len(result.rejected)}")
    for line_no, reason in result.rejected:
        print(f"    line {line_no}: {reason}")
    print(f"  rows in report:         {len(result.rows)}")

    statuses = Counter(r["Status"] for r in result.rows)
    revenue = sum(r["Quantity"] * r["Unit Price"] for r in result.rows if r["Status"] != "Cancelled")
    print(f"Revenue (excl. cancelled): ${revenue:,.2f}")
    print("Status counts: " + ", ".join(f"{k} {v}" for k, v in sorted(statuses.items())))
    print(f"Saved {args.output}")

    if args.rejected:
        path = Path(args.rejected)
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("w", newline="", encoding="utf-8") as fh:
            writer = csv.writer(fh)
            writer.writerow(["Source Line", "Reason"])
            writer.writerows(result.rejected)
        print(f"Saved {path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
