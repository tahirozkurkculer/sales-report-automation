# Sales Report Automation

A Python tool that combines messy order files, cleans them and creates a formatted Excel sales report. It never drops a row silently: everything it leaves out is listed with the reason.

![Sales report](docs/report.png)

Open the full example: [`sample_output/sales_report.xlsx`](sample_output/sales_report.xlsx). It was created from the two files in [`sample_data/`](sample_data). **All sample data is invented.**

## What the report contains

| Sheet | Content |
|---|---|
| Summary | Key figures, data quality and two charts |
| Monthly | Orders, sales, returns and net sales per month |
| Products | Units sold, units returned and net sales |
| Customers | Orders, net sales and last activity |
| Review | Rows left out or counted with a doubt, with file, row number and reason |
| Sales lines | The cleaned rows behind all totals |

## Cleaning rules

| Situation | What happens |
|---|---|
| Row identical to an earlier one, also in another file | Counted once, the copy goes to Review |
| Same order and product, but another detail differs | Counted, and listed in Review |
| Same customer name, different e-mail | Two customers. Names are never used to match people |
| E-mail missing or not valid | Counted in sales, not assigned to a customer, listed in Review |
| Negative quantity | Treated as a return and subtracted |
| Order number, date, product, quantity or price missing or not readable | Left out and listed in Review |
| `05/12/2026` | Read by the `--dates` setting, not guessed. If no other date in the file confirms the setting, the Summary sheet shows a warning |
| `24,90` when the decimal mark is a point | Not guessed, listed in Review |
| Product names that differ only in upper and lower case | One product |

"Identical" compares values, so `03.12.2026` and `2026-12-03` are the same date.

## Quick start

Tested with Python 3.13.

```bash
pip install -r requirements.txt
python sales_report.py sample_data/web_orders.csv sample_data/shop_orders.xlsx
```

The report is saved as `reports/sales_report.xlsx`. Input files are not changed.

For files with month-first dates, or with decimal commas and euros:

```bash
python sales_report.py orders.csv --dates mdy
python sales_report.py orders.csv --decimal , --currency €
```

Input files need these columns, in any order: `order_id`, `date`, `customer`, `email`, `product`, `quantity`, `unit_price`. For `.xlsx` files the first sheet is read. All files in one run must use the same currency.

## Tests

```bash
python run_tests.py
```

20 tests cover the cleaning rules, date and price formats, file reading and whether the totals agree on all sheets.

## Files

| File | Purpose |
|---|---|
| `cleaning.py` | Reads the files and applies the cleaning rules |
| `sales_report.py` | Calculates the totals and writes the Excel report |
| `make_sample_data.py` | Creates the invented sample files |

## Notes

Personal project, built with AI-assisted coding.
