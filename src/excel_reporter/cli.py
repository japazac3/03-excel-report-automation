"""excel-report sales.csv -c config.yaml -o Report.xlsx"""
from __future__ import annotations

import argparse
from pathlib import Path

from .config import ReportConfig
from .ingest import clean, guess_mapping, read_any
from .report import ReportBuilder


def generate(input_path: str | Path, output: str | Path, config: ReportConfig) -> tuple[Path, object]:
    raw = read_any(input_path)
    mapping = config.columns or guess_mapping(list(raw.columns))
    df, quality = clean(raw, mapping, config.date_format)
    path = ReportBuilder(df, quality, config.title, config.currency_format).build(output)
    return path, quality


def main(argv=None):
    ap = argparse.ArgumentParser(description="Turn a raw sales export into a formatted Excel report")
    ap.add_argument("input", help="CSV or Excel file")
    ap.add_argument("-c", "--config", default="config.yaml")
    ap.add_argument("-o", "--output", default="Sales_Report.xlsx")
    args = ap.parse_args(argv)
    path, q = generate(args.input, args.output, ReportConfig.load(args.config))
    print(f"Report: {path}")
    print(f"Rows in: {q.rows_in} | duplicates removed: {q.duplicates_removed} | "
          f"invalid dropped: {q.rows_dropped} | clean: {q.rows_out} | issues logged: {len(q.issues)}")


if __name__ == "__main__":
    main()
