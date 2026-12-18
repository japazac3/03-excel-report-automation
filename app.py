"""Web UI: upload a raw export, map columns, review data quality, download the Excel report.

Run:  streamlit run app.py
"""
import tempfile
from pathlib import Path

import streamlit as st

from excel_reporter.config import ReportConfig
from excel_reporter.ingest import CANONICAL, clean, guess_mapping, read_any
from excel_reporter.report import ReportBuilder

st.set_page_config(page_title="Excel Report Generator", page_icon="📊", layout="wide")
st.title("📊 Excel Report Generator")
st.caption("Upload a raw sales export (CSV or Excel). Get a cleaned, formatted report with live formulas and charts.")

upload = st.file_uploader("Raw data file", type=["csv", "xlsx"])
if not upload:
    st.info("Upload a file to start. Try `examples/ventas_raw.csv` from the repo.")
    st.stop()

with tempfile.TemporaryDirectory() as tmp:
    src = Path(tmp) / upload.name
    src.write_bytes(upload.getvalue())
    raw = read_any(src)

    st.subheader("1 · Map your columns")
    guess = guess_mapping(list(raw.columns))
    cols = st.columns(len(CANONICAL))
    mapping = {}
    for c, field in zip(cols, CANONICAL, strict=True):
        options = list(raw.columns)
        default = options.index(guess[field]) if field in guess else 0
        mapping[field] = c.selectbox(field.replace("_", " ").title(), options, index=default)

    with st.expander("Report options"):
        title = st.text_input("Report title", "Sales Report")
        currency = st.selectbox("Currency format", ['"$"#,##0.00', '"S/ "#,##0.00', '"€"#,##0.00', "#,##0.00"])

    try:
        df, q = clean(raw, mapping)
    except Exception as exc:
        st.error(f"Could not process the file with this mapping: {exc}")
        st.stop()

    st.subheader("2 · Data quality")
    m = st.columns(4)
    m[0].metric("Rows received", f"{q.rows_in:,}")
    m[1].metric("Duplicates removed", q.duplicates_removed)
    m[2].metric("Invalid rows dropped", q.rows_dropped)
    m[3].metric("Clean rows", f"{q.rows_out:,}", f"{q.rows_out / max(q.rows_in, 1):.1%} retained")
    if q.issues:
        st.dataframe(q.issues, width="stretch", height=220)

    st.subheader("3 · Preview")
    k = st.columns(3)
    total = float((df["units"] * df["unit_price"]).sum())
    k[0].metric("Total sales", f"{total:,.2f}")
    k[1].metric("Orders", f"{len(df):,}")
    k[2].metric("Units", f"{int(df['units'].sum()):,}")
    monthly = df.assign(total=df["units"] * df["unit_price"]).pivot_table(
        index="month", columns="region", values="total", aggfunc="sum").fillna(0)
    st.bar_chart(monthly)

    out = Path(tmp) / "report.xlsx"
    ReportBuilder(df, q, title, currency).build(out)
    st.download_button("⬇️ Download Excel report", out.read_bytes(),
                       file_name=f"{title.replace(' ', '_')}.xlsx", type="primary",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

st.sidebar.markdown("**Config file equivalent**")
st.sidebar.code("columns:\n" + "\n".join(f"  {k}: \"{v}\"" for k, v in mapping.items()), language="yaml")
_ = ReportConfig  # same options are available from the CLI via config.yaml
