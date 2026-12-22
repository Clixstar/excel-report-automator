"""Tests for the Excel report builder."""

import csv
import shutil
import subprocess
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

from report_builder import (
    ReportError,
    build_report,
    clean_rows,
    main,
    parse_date,
    parse_number,
    read_rows,
)

ROOT = Path(__file__).resolve().parent.parent
SAMPLE = ROOT / "sample_data" / "raw_sales.csv"
HEADER = ["Order ID", "Order Date", "Customer", "Region", "Category", "Product", "Quantity", "Unit Price", "Status"]


def write_csv(path, rows, header=HEADER):
    with open(path, "w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow(header)
        writer.writerows(rows)
    return path


@pytest.fixture
def report(tmp_path):
    out = tmp_path / "report.xlsx"
    result = build_report(SAMPLE, out)
    return result, load_workbook(out)


# ------------------------------------------------------------- parsing helpers

@pytest.mark.parametrize("text,expected", [
    ("2026-03-04", date(2026, 3, 4)),
    ("2026/03/04", date(2026, 3, 4)),
    ("03/04/2026", date(2026, 3, 4)),
    ("04-Mar-2026", date(2026, 3, 4)),
    ("Mar 04, 2026", date(2026, 3, 4)),
    ("March 4, 2026", date(2026, 3, 4)),
    ("sometime in June", None),
    ("", None),
])
def test_parse_date_handles_common_formats(text, expected):
    assert parse_date(text) == expected


@pytest.mark.parametrize("text,expected", [
    ("12.50", 12.5),
    ("$12.50", 12.5),
    (" $1,234.50 ", 1234.5),
    ("CAD 49.00", 49.0),
    ("(5.00)", -5.0),
    ("n/a", None),
    ("", None),
])
def test_parse_number_strips_currency_symbols(text, expected):
    assert parse_number(text) == expected


# ------------------------------------------------------------------- cleaning

def test_sample_file_cleaning_counts():
    result = clean_rows(read_rows(SAMPLE))
    assert result.total_input_rows == 262
    assert result.blank_rows_removed == 5
    assert result.duplicates_removed == 12
    assert len(result.rejected) == 5
    assert len(result.rows) == 240
    reasons = sorted(reason.split(" '")[0] for _, reason in result.rejected)
    assert reasons == ["invalid quantity", "invalid quantity", "invalid unit price", "missing order ID", "unreadable date"]


def test_cleaning_normalizes_text_and_sorts_by_date():
    rows = clean_rows(read_rows(SAMPLE)).rows
    assert {r["Category"] for r in rows} <= {"Beverages", "Bakery", "Pantry", "Gift Boxes", "Kitchenware"}
    assert {r["Region"] for r in rows} <= {"Ontario", "Quebec", "British Columbia", "Alberta", "Atlantic"}
    assert {r["Status"] for r in rows} <= {"Completed", "Pending", "Cancelled"}
    assert all(r["Customer"] == r["Customer"].strip() for r in rows)
    dates = [r["Order Date"] for r in rows]
    assert dates == sorted(dates)
    keys = [tuple(r.values()) for r in rows]
    assert len(keys) == len(set(keys))


def test_duplicates_compare_cleaned_values(tmp_path):
    path = write_csv(tmp_path / "dups.csv", [
        ["ord-1", "2026-01-05", "Harbour Cafe", "Ontario", "Bakery", "Sourdough Loaf", "2", "7.50", "Completed"],
        ["ORD-1", "01/05/2026", "Harbour Cafe  ", "ontario", " BAKERY ", "Sourdough Loaf", " 2 ", "$7.50", "completed"],
        ["ORD-2", "2026-01-06", "Harbour Cafe", "Ontario", "Bakery", "Sourdough Loaf", "1", "7.50", "Completed"],
    ])
    result = clean_rows(read_rows(path))
    assert result.duplicates_removed == 1
    assert [r["Order ID"] for r in result.rows] == ["ORD-1", "ORD-2"]


def test_headers_are_matched_regardless_of_case_and_order(tmp_path):
    header = ["status", "unit_price", "quantity", "product", "CATEGORY", "Region", "customer", "order date", "Order ID"]
    path = write_csv(tmp_path / "shuffled.csv", [
        ["Completed", "$10.00", "3", "Ceramic Mug", "Kitchenware", "Quebec", "Old Mill Inn", "2026-02-01", "ORD-9"],
    ], header=header)
    rows = clean_rows(read_rows(path)).rows
    assert rows[0]["Order ID"] == "ORD-9"
    assert rows[0]["Unit Price"] == 10.0
    assert rows[0]["Quantity"] == 3


def test_missing_columns_and_missing_file(tmp_path):
    path = write_csv(tmp_path / "bad.csv", [["ORD-1"]], header=["Order ID"])
    with pytest.raises(ReportError, match="missing column"):
        read_rows(path)
    with pytest.raises(ReportError, match="not found"):
        read_rows(tmp_path / "nope.csv")


# ------------------------------------------------------------------ workbook

def test_workbook_has_expected_sheets_in_order(report):
    _, wb = report
    assert wb.sheetnames == ["Summary", "By Category", "Monthly Trends", "Clean Data"]
    assert wb.active.title == "Summary"


def test_clean_data_sheet(report):
    result, wb = report
    ws = wb["Clean Data"]
    assert [c.value for c in ws[1]] == HEADER + ["Revenue", "Month"]
    assert ws.max_row == len(result.rows) + 1
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref == f"A1:K{ws.max_row}"
    assert ws["J2"].value == "=G2*H2"
    assert ws["K2"].value == '=TEXT(B2,"yyyy-mm")'
    assert ws["H2"].number_format == '"$"#,##0.00'
    assert ws["A1"].font.bold and ws["A1"].font.color.rgb.endswith("FFFFFF")


def test_summary_formulas(report):
    _, wb = report
    ws = wb["Summary"]
    assert ws["B6"].value == '=SUMIF(\'Clean Data\'!$I$2:$I$241,"<>Cancelled",\'Clean Data\'!$J$2:$J$241)'
    assert ws["B7"].value == '=COUNTIF(\'Clean Data\'!$I$2:$I$241,"Completed")'
    assert ws["B9"].value == '=COUNTIF(\'Clean Data\'!$I$2:$I$241,"Cancelled")'
    assert ws["B11"].value == "=IF(B10=0,0,B6/B10)"
    assert ws["B6"].number_format == '"$"#,##0.00'
    regions = [ws.cell(row=r, column=1).value for r in range(17, 22)]
    assert regions == ["Alberta", "Atlantic", "British Columbia", "Ontario", "Quebec"]
    assert ws["C17"].value.startswith("=SUMIFS(")
    assert len(ws._charts) == 1
    assert ws._charts[0].type == "bar"


def test_category_sheet_and_chart(report):
    _, wb = report
    ws = wb["By Category"]
    cats = [ws.cell(row=r, column=1).value for r in range(4, 9)]
    assert cats == ["Bakery", "Beverages", "Gift Boxes", "Kitchenware", "Pantry"]
    assert ws["B4"].value.startswith("=COUNTIFS(")
    assert ws["D4"].value.startswith("=SUMIFS(")
    assert ws["A9"].value == "Total"
    assert ws["D9"].value == "=SUM(D4:D8)"
    assert len(ws._charts) == 1
    chart = ws._charts[0]
    assert isinstance(chart, type(ws._charts[0]))
    assert chart.title.tx.rich.p[0].r[0].t == "Revenue by Category"


def test_monthly_sheet(report):
    _, wb = report
    ws = wb["Monthly Trends"]
    months = [ws.cell(row=r, column=1).value for r in range(4, 15)]
    assert months[0] == "Jan 2026" and months[-1] == "Nov 2026" and len(months) == 11
    assert ws["G4"].value == "-"
    assert ws["G5"].value.startswith("=IF(D4=0")
    assert len(ws._charts) == 1


def test_column_widths_are_set(report):
    _, wb = report
    for name in wb.sheetnames:
        ws = wb[name]
        assert ws.column_dimensions["A"].width >= 10


# ----------------------------------------------------------------------- CLI

def test_cli_builds_report(tmp_path, capsys):
    out = tmp_path / "cli.xlsx"
    rejected = tmp_path / "skipped.csv"
    assert main([str(SAMPLE), "-o", str(out), "--rejected", str(rejected)]) == 0
    assert out.exists()
    text = capsys.readouterr().out
    assert "rows in report:         240" in text
    with rejected.open() as fh:
        assert len(list(csv.reader(fh))) == 6  # header + 5 skipped rows


def test_cli_errors(tmp_path, capsys):
    assert main([str(tmp_path / "missing.csv"), "-o", str(tmp_path / "x.xlsx")]) == 1
    assert "Error: Input file not found" in capsys.readouterr().err

    empty = write_csv(tmp_path / "empty.csv", [])
    assert main([str(empty), "-o", str(tmp_path / "x.xlsx")]) == 1
    assert "No usable rows" in capsys.readouterr().err


# ------------------------------------------- values after Excel recalculation

@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice not installed")
def test_formulas_calculate_to_expected_totals(tmp_path):
    out = tmp_path / "report.xlsx"
    result = build_report(SAMPLE, out)
    subprocess.run(
        ["soffice", "--headless", "--convert-to", "xlsx", "--outdir", str(tmp_path / "calc"), str(out)],
        check=True, capture_output=True, timeout=120,
    )
    wb = load_workbook(tmp_path / "calc" / "report.xlsx", data_only=True)

    expected_revenue = round(sum(r["Quantity"] * r["Unit Price"] for r in result.rows if r["Status"] != "Cancelled"), 2)
    summary = wb["Summary"]
    assert round(summary["B6"].value, 2) == expected_revenue
    assert summary["B7"].value == sum(r["Status"] == "Completed" for r in result.rows)
    assert summary["B9"].value == sum(r["Status"] == "Cancelled" for r in result.rows)

    category = wb["By Category"]
    assert round(category["D9"].value, 2) == expected_revenue

    monthly = wb["Monthly Trends"]
    month_total = sum(monthly.cell(row=r, column=4).value for r in range(4, 15))
    assert round(month_total, 2) == expected_revenue

    clean = wb["Clean Data"]
    assert clean["J2"].value == clean["G2"].value * clean["H2"].value
