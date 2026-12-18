"""Build the formatted Excel report. Every figure is a live formula pointing at the Data sheet."""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from .ingest import QualityReport

NAVY, LIGHT, GREY = "1F3864", "D9E1F2", "808080"
HEAD_FONT, HEAD_FILL = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=NAVY)
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
DATA_COLS = ["Order ID", "Date", "Region", "Seller", "Product", "Units", "Unit Price", "Month", "Total"]


class ReportBuilder:
    def __init__(self, df: pd.DataFrame, quality: QualityReport, title: str = "Sales Report",
                 currency_format: str = '"$"#,##0.00'):
        self.df, self.q, self.title, self.money = df, quality, title, currency_format
        self.wb = Workbook()
        self.last = len(df) + 1  # last data row on the Data sheet

    # ---- helpers -------------------------------------------------------
    def rng(self, col: str) -> str:
        letter = get_column_letter(DATA_COLS.index(col) + 1)
        return f"Data!${letter}$2:${letter}${self.last}"

    @staticmethod
    def header(ws, row: int, values: list[str], col0: int = 1) -> None:
        for i, v in enumerate(values):
            c = ws.cell(row=row, column=col0 + i, value=v)
            c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BOX
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    @staticmethod
    def widths(ws, values: dict[str, float]) -> None:
        for col, w in values.items():
            ws.column_dimensions[col].width = w

    def boxed(self, ws, row, col, value, fmt=None, bold=False):
        c = ws.cell(row=row, column=col, value=value)
        c.border = BOX
        if fmt:
            c.number_format = fmt
        if bold:
            c.font = Font(bold=True)
        return c

    # ---- sheets --------------------------------------------------------
    def summary(self) -> None:
        ws = self.wb.active
        ws.title = "Summary"
        ws.sheet_view.showGridLines = False
        ws["A1"] = self.title
        ws["A1"].font = Font(size=20, bold=True, color=NAVY)
        period = f"{self.df['date'].min():%d %b %Y} – {self.df['date'].max():%d %b %Y}" if len(self.df) else "—"
        ws["A2"] = f"Period: {period}   ·   Generated {datetime.now():%Y-%m-%d %H:%M}   ·   All figures are live formulas"
        ws["A2"].font = Font(italic=True, color=GREY)

        kpis = [("Total Sales", f"=SUM({self.rng('Total')})", self.money),
                ("Orders", f"=COUNTA({self.rng('Order ID')})", "#,##0"),
                ("Units Sold", f"=SUM({self.rng('Units')})", "#,##0"),
                ("Avg Order Value", "=IFERROR(B5/D5,0)", self.money),
                ("Best Region", None, None)]  # formula set after the matrix exists
        for i, (label, formula, fmt) in enumerate(kpis):
            col = 2 + i * 2
            top, val = ws.cell(row=4, column=col, value=label), ws.cell(row=5, column=col, value=formula)
            top.font, top.fill = HEAD_FONT, HEAD_FILL
            val.font, val.fill = Font(size=14, bold=True, color=NAVY), PatternFill("solid", fgColor=LIGHT)
            if fmt:
                val.number_format = fmt
            for c in (top, val):
                c.alignment, c.border = Alignment(horizontal="center", vertical="center"), BOX
        ws.row_dimensions[5].height = 28

        regions = sorted(self.df["region"].unique())[:8] if len(self.df) else []
        start, n = 9, len(regions)
        self.header(ws, start, ["Month", *regions, "Total", "MoM %"])
        tot_col, mom_col = n + 2, n + 3
        for m in range(1, 13):
            r = start + m
            self.boxed(ws, r, 1, MONTHS[m - 1])
            for j, reg in enumerate(regions, start=2):
                self.boxed(ws, r, j, f'=SUMIFS({self.rng("Total")},{self.rng("Region")},"{reg}",{self.rng("Month")},{m})',
                           self.money)
            first, lastc = get_column_letter(2), get_column_letter(n + 1)
            self.boxed(ws, r, tot_col, f"=SUM({first}{r}:{lastc}{r})", self.money, bold=True)
            tl = get_column_letter(tot_col)
            mom = "" if m == 1 else f"=IFERROR({tl}{r}/{tl}{r-1}-1,\"\")"
            self.boxed(ws, r, mom_col, mom, "+0.0%;-0.0%;0.0%")
        end = start + 12
        totals_row = end + 1
        self.boxed(ws, totals_row, 1, "Total", bold=True)
        for j in range(2, tot_col + 1):
            cl = get_column_letter(j)
            self.boxed(ws, totals_row, j, f"=SUM({cl}{start+1}:{cl}{end})", self.money, bold=True)

        if n:
            ws.conditional_formatting.add(
                f"B{start+1}:{get_column_letter(n+1)}{end}",
                ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile", mid_value=50,
                               mid_color="FFEB84", end_type="max", end_color="63BE7B"))
        ml = get_column_letter(mom_col)
        ws.conditional_formatting.add(f"{ml}{start+1}:{ml}{end}",
                                      CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000")))
        ws.conditional_formatting.add(f"{ml}{start+1}:{ml}{end}",
                                      CellIsRule(operator="greaterThan", formula=["0"], font=Font(color="00B050")))
        self.widths(ws, {get_column_letter(c): 16 for c in range(1, mom_col + 1)})
        for col in "BDFHJ":  # KPI cards hold big 14pt numbers
            ws.column_dimensions[col].width = 22
        # Best Region KPI points at the region header + totals rows actually used
        ws["J5"] = (f"=INDEX(B{start}:{get_column_letter(n+1)}{start},"
                    f"MATCH(MAX(B{totals_row}:{get_column_letter(n+1)}{totals_row}),"
                    f"B{totals_row}:{get_column_letter(n+1)}{totals_row},0))") if n else "—"

        if n:
            bar = BarChart()
            bar.type, bar.grouping, bar.overlap = "col", "stacked", 100
            bar.title, bar.y_axis.title = "Monthly Sales by Region", "Sales"
            bar.add_data(Reference(ws, min_col=2, max_col=n + 1, min_row=start, max_row=end), titles_from_data=True)
            bar.set_categories(Reference(ws, min_col=1, min_row=start + 1, max_row=end))
            bar.height, bar.width = 8, 16
            ws.add_chart(bar, f"A{totals_row + 3}")

            line = LineChart()
            line.title = "Total Monthly Sales"
            line.add_data(Reference(ws, min_col=tot_col, min_row=start, max_row=end), titles_from_data=True)
            line.set_categories(Reference(ws, min_col=1, min_row=start + 1, max_row=end))
            line.series[0].smooth = False
            line.height, line.width = 8, 16
            ws.add_chart(line, f"{get_column_letter(n + 4)}{totals_row + 3}")

    def ranking_sheet(self, name: str, key: str, data_col: str, with_pie: bool = False) -> None:
        ws = self.wb.create_sheet(name)
        ws.sheet_view.showGridLines = False
        self.header(ws, 1, [key, "Orders", "Units", "Sales", "Share", "Rank"])
        items = (self.df.groupby(data_col)["units"].count().index.tolist()) if len(self.df) else []
        n = len(items)
        for i, item in enumerate(items, start=2):
            crit = f'{self.rng(key)},A{i}'
            self.boxed(ws, i, 1, item)
            self.boxed(ws, i, 2, f"=COUNTIFS({crit})", "#,##0")
            self.boxed(ws, i, 3, f"=SUMIFS({self.rng('Units')},{crit})", "#,##0")
            self.boxed(ws, i, 4, f"=SUMIFS({self.rng('Total')},{crit})", self.money)
            self.boxed(ws, i, 5, f"=IFERROR(D{i}/SUM($D$2:$D${n+1}),0)", "0.0%")
            self.boxed(ws, i, 6, f"=RANK(D{i},$D$2:$D${n+1})", "0")
        if n:
            ws.conditional_formatting.add(f"D2:D{n+1}", DataBarRule(start_type="min", end_type="max", color="5B9BD5"))
            ws.auto_filter.ref = f"A1:F{n+1}"
        self.widths(ws, {"A": 22, "B": 10, "C": 10, "D": 16, "E": 10, "F": 8})
        ws.freeze_panes = "A2"
        if with_pie and n:
            pie = PieChart()
            pie.title = f"Sales share by {key.lower()}"
            pie.add_data(Reference(ws, min_col=4, min_row=1, max_row=n + 1), titles_from_data=True)
            pie.set_categories(Reference(ws, min_col=1, min_row=2, max_row=n + 1))
            pie.height, pie.width = 8, 12
            ws.add_chart(pie, "H2")

    def quality_sheet(self) -> None:
        ws = self.wb.create_sheet("Data Quality")
        ws.sheet_view.showGridLines = False
        ws["A1"] = "Data Quality Report"
        ws["A1"].font = Font(size=16, bold=True, color=NAVY)
        stats = [("Rows received", self.q.rows_in), ("Duplicates removed", self.q.duplicates_removed),
                 ("Invalid rows dropped", self.q.rows_dropped), ("Clean rows in report", self.q.rows_out),
                 ("Data retained", self.q.rows_out / self.q.rows_in if self.q.rows_in else 0)]
        for i, (label, value) in enumerate(stats, start=3):
            self.boxed(ws, i, 1, label, bold=True).fill = PatternFill("solid", fgColor=LIGHT)
            self.boxed(ws, i, 2, value, "0.0%" if label == "Data retained" else "#,##0")
        start = 10
        cols = ["Source row", "Column", "Problem", "Original value", "Action"]
        self.header(ws, start, cols)
        for r, issue in enumerate(self.q.issues, start=start + 1):
            for c, key in enumerate(["source_row", "column", "problem", "value", "action"], start=1):
                self.boxed(ws, r, c, issue[key])
        if self.q.issues:
            ws.auto_filter.ref = f"A{start}:E{start + len(self.q.issues)}"
        else:
            ws.cell(row=start + 1, column=1, value="No issues found ✔")
        self.widths(ws, {"A": 22, "B": 14, "C": 30, "D": 22, "E": 14})

    def data_sheet(self) -> None:
        ws = self.wb.create_sheet("Data")
        ws.append(DATA_COLS)
        cols = ["order_id", "date", "region", "seller", "product", "units", "unit_price", "month"]
        for r in self.df[cols].itertuples(index=False):
            ws.append([r.order_id, r.date.to_pydatetime(), r.region, r.seller, r.product, int(r.units),
                       float(r.unit_price), int(r.month)])
        for row in range(2, self.last + 1):
            ws[f"I{row}"] = f"=F{row}*G{row}"
            ws[f"B{row}"].number_format = "yyyy-mm-dd"
            ws[f"G{row}"].number_format = ws[f"I{row}"].number_format = self.money
        if len(self.df):
            t = Table(displayName="SalesData", ref=f"A1:I{self.last}")
            t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
            ws.add_table(t)
        ws.freeze_panes = "A2"
        self.widths(ws, dict(zip("ABCDEFGHI", [12, 12, 10, 18, 14, 8, 12, 8, 14], strict=True)))

    @staticmethod
    def print_setup(ws) -> None:
        """Landscape, fit all columns on one page width: prints/PDFs cleanly."""
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    def build(self, path: str | Path) -> Path:
        self.summary()
        self.ranking_sheet("By Seller", "Seller", "seller")
        self.ranking_sheet("By Product", "Product", "product", with_pie=True)
        self.quality_sheet()
        self.data_sheet()
        for ws in self.wb.worksheets:
            self.print_setup(ws)
        self.wb.properties.title = self.title
        self.wb.properties.creator = "excel-reporter"
        path = Path(path)
        self.wb.save(path)
        return path
