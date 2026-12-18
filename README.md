# Excel Report Automation: Messy Export to Audited Report

![CI](https://github.com/japazac3/03-excel-report-automation/actions/workflows/ci.yml/badge.svg)
![Python](https://img.shields.io/badge/python-3.10%2B-blue)

Turns a raw CSV or Excel export (duplicates, mixed date formats, typos, currency symbols, blank cells) into a **client-ready Excel report**. Every figure is a **live Excel formula**, and every data fix is **logged in an audit sheet**. It ships as a CLI and as a drag-and-drop **web app**.

![Report summary](docs/summary.png)

## What the client gets
| Sheet | Contents |
|---|---|
| **Summary** | KPI cards (sales, orders, units, average order value, best region), a region × month matrix with a heatmap, month-over-month growth, totals, and native Excel charts |
| **By Seller / By Product** | Ranking with share %, rank, data bars, filters and a pie chart |
| **Data Quality** | Rows received, duplicates removed, invalid rows dropped, % retained, plus **one line per problem** with its source row, column, original value and the action taken |
| **Data** | The clean data as an Excel Table with a formula-driven `Total` column |

Every sheet is print-ready: landscape, fit to page width.

## Why it's robust
- **Any column names.** They're mapped in `config.yaml`, or auto-detected (it recognizes English and Spanish headers).
- Reads CSV with any delimiter or encoding (handles Excel's BOM) and `.xlsx`
- Handles mixed date formats, `$ 1,200.50`-style prices, extra spaces and inconsistent casing
- Invalid rows are **never silently dropped**. Each one is reported with its spreadsheet row number.
- Currency and title can be configured (`S/`, `$`, `€`, …)

## Run it
```bash
pip install -e ".[web,dev]"
python examples/make_sample_data.py                      # messy demo file
excel-report examples/ventas_raw.csv -c config.yaml -o Reporte.xlsx
streamlit run app.py                                     # web UI: upload, map columns, download
```
Docker (web app on http://localhost:8501):
```bash
docker build -t excel-reporter . && docker run -p 8501:8501 excel-reporter
```

## Tests
```bash
pytest -v
```
- Cleaning rules: duplicates, bad dates, negative or non-numeric values, the audit trail, Spanish header auto-mapping
- Workbook structure and live formulas
- **Formula correctness.** The report is recalculated in LibreOffice and every headline KPI is checked against pandas. The test also confirms there are zero `#REF!`/`#VALUE!` errors. It is skipped automatically if LibreOffice isn't installed.

## Tech
Python · pandas · openpyxl · pydantic · Streamlit · pytest · GitHub Actions · Docker
