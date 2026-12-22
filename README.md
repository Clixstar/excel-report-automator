# Excel Report Automator

A command-line tool that takes a messy sales or orders CSV export and turns it into a clean, formatted Excel workbook with summary figures, breakdowns and charts.

It's the kind of monthly reporting job that usually means an hour of copying, fixing and reformatting by hand. Run one command and you get a workbook you can send straight to a client or manager.

## What it does

**Cleans the data**

- Trims extra spaces and fixes inconsistent capitalisation (\`BAKERY\`, \` bakery \` and \`Bakery\` all become \`Bakery\`)
- Reads dates written in different formats (\`2026-01-25\`, \`01/25/2026\`, \`25-Jan-2026\`, \`Jan 25, 2026\`, \`2026/01/25\`)
- Reads prices with currency symbols, thousands separators or a \`CAD\`/\`USD\` prefix
- Removes blank rows and duplicate rows (duplicates are compared after cleaning)
- Skips rows that can't be used (missing order ID, unreadable date, invalid quantity or price) and lists them with the source line number and reason
- Matches column headers regardless of case, underscores or column order

**Builds the workbook**

| Sheet | Contents |
| --- | --- |
| \`Summary\` | Key figures (total revenue, completed/pending/cancelled orders, average order value, units sold), a revenue-by-region table with a bar chart, and a log of what was cleaned |
| \`By Category\` | Orders, units, revenue, average order and share of revenue per category, with a column chart |
| \`Monthly Trends\` | Orders, revenue, average order, cancelled orders and month-over-month change, with a line chart |
| \`Clean Data\` | Every cleaned row sorted by date, with formula columns for revenue and month, a frozen header row and filters turned on |

The summary and breakdown numbers are real Excel formulas (\`SUMIF\`, \`COUNTIF\`, \`SUMIFS\`, \`COUNTIFS\`, \`SUM\`, and \`IF\` for safe division) that point at the \`Clean Data\` sheet. If you correct a row there, the totals and charts update. Cancelled orders are kept in the data but left out of revenue.

## Setup

Requires Python 3.10 or newer.

```bash
git clone https://github.com/Clixstar/excel-report-automator.git
cd excel-report-automator
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

## Usage

```bash
python report_builder.py sample_data/raw_sales.csv -o output/sales_report.xlsx
```

Output from the included sample file:

```
Read 262 row(s) from sample_data/raw_sales.csv
  blank rows removed:     5
  duplicate rows removed: 12
  invalid rows skipped:   5
    line 58: missing order ID
    line 90: invalid quantity '0'
    line 117: unreadable date 'sometime in June'
    line 120: invalid quantity 'two'
    line 195: invalid unit price 'n/a'
  rows in report:         240
Revenue (excl. cancelled): $45,767.30
Status counts: Cancelled 28, Completed 195, Pending 17
Saved output/sales_report.xlsx
```

To also save the skipped rows to a CSV:

```bash
python report_builder.py exports/january_orders.csv -o reports/january.xlsx --rejected reports/january_skipped.csv
```

Options:

```
input                 raw sales CSV file
-o, --output PATH     where to save the workbook (default: output/sales_report.xlsx)
--rejected CSV        also write skipped rows' line numbers and reasons to this CSV
```

## Input format

The CSV needs these columns (header names are matched loosely):

```csv
Order ID,Order Date,Customer,Region,Category,Product,Quantity,Unit Price,Status
ORD-1180,"Nov 11, 2026",North End Grocer,Quebec,BAKERY,Butter Croissant 4pk,19,8.25,Completed
ORD-1024,10/10/2026,Maple Street Deli,British Columbia,Gift Boxes,Holiday Gift Crate,4,$49.00,Completed
```

\`sample_data/raw_sales.csv\` is a made-up export from a small food supplier, with the usual problems mixed in: duplicate rows, blank lines, mixed date formats, stray spaces, upper/lower case differences and a few broken values.

## Using it from Python

```python
from report_builder import build_report

result = build_report("sample_data/raw_sales.csv", "output/sales_report.xlsx")
print(len(result.rows), "rows in report")
print(result.rejected)
```

## Tests

```bash
pip install -r requirements-dev.txt
python -m pytest -v
```

The tests cover date and price parsing, cleaning and deduplication, header matching, error handling, the sheet layout, formulas, charts and the command line. One test recalculates the workbook in LibreOffice (if it's installed) and checks that the formula results match totals calculated in Python.

## Notes

- Dates with slashes like \`03/04/2026\` are read as month/day/year. If your exports use day/month/year, change the order in \`DATE_FORMATS\` in \`report_builder.py\`.
- The workbook is set to recalculate when opened, so Excel, LibreOffice and Google Sheets all show the formula results.

## License

MIT. See [LICENSE](LICENSE).
