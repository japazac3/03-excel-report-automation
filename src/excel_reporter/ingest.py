"""Load, map, clean and validate raw sales data, keeping an audit trail of every fix."""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

CANONICAL = ["order_id", "date", "region", "seller", "product", "units", "unit_price"]


@dataclass
class QualityReport:
    rows_in: int = 0
    rows_out: int = 0
    duplicates_removed: int = 0
    issues: list[dict] = field(default_factory=list)   # row-level problems

    def add(self, row, column: str, problem: str, value, action: str) -> None:
        self.issues.append({"source_row": row, "column": column, "problem": problem,
                            "value": None if pd.isna(value) else str(value), "action": action})

    @property
    def rows_dropped(self) -> int:
        return self.rows_in - self.duplicates_removed - self.rows_out


def read_any(path: str | Path) -> pd.DataFrame:
    path = Path(path)
    if path.suffix.lower() in {".xlsx", ".xls"}:
        df = pd.read_excel(path, dtype=str)
    else:  # utf-8-sig strips the BOM Excel adds; sep=None sniffs , ; or tab
        df = pd.read_csv(path, dtype=str, encoding="utf-8-sig", encoding_errors="replace", sep=None, engine="python")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def guess_mapping(columns: list[str]) -> dict[str, str]:
    """Best-effort auto mapping from client column names to canonical names."""
    hints = {"order_id": ["order", "id", "invoice"], "date": ["date", "fecha"],
             "region": ["region", "zona", "zone"], "seller": ["seller", "vendedor", "rep", "agent"],
             "product": ["product", "producto", "item", "sku"], "units": ["units", "qty", "quantity", "cantidad"],
             "unit_price": ["price", "precio", "unit"]}
    mapping, used = {}, set()
    for canon, words in hints.items():
        for col in columns:
            low = col.lower()
            if col not in used and any(w in low for w in words):
                mapping[canon] = col
                used.add(col)
                break
    return mapping


def clean(raw: pd.DataFrame, mapping: dict[str, str], date_format: str | None = None) -> tuple[pd.DataFrame, QualityReport]:
    missing = [c for c in CANONICAL if c not in mapping]
    if missing:
        raise ValueError(f"Missing column mapping for: {', '.join(missing)}")
    q = QualityReport(rows_in=len(raw))
    df = raw.rename(columns={v: k for k, v in mapping.items()})[CANONICAL].copy()
    df.index = df.index + 2  # spreadsheet row numbers (header = row 1) for the audit trail

    for col in ["order_id", "region", "seller", "product"]:
        df[col] = df[col].astype("string").str.strip().str.replace(r"\s+", " ", regex=True)
    df["seller"] = df["seller"].str.title()
    df["region"] = df["region"].str.title()

    dup = df.duplicated(subset=["order_id"], keep="first")
    q.duplicates_removed = int(dup.sum())
    for idx in df.index[dup]:
        q.add(idx, "order_id", "duplicate order", df.at[idx, "order_id"], "removed")
    df = df[~dup]

    # Only strings shaped like a date are parsed ("-3" or "abc" must not become year -3),
    # and results outside a sane range are rejected.
    raw_dates = df["date"].astype("string").str.strip()
    looks_like_date = raw_dates.str.fullmatch(r"\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}(?:[ T].*)?", na=False)
    candidates = raw_dates.where(looks_like_date)
    parsed = pd.to_datetime(candidates, format=date_format, errors="coerce") if date_format \
        else pd.to_datetime(candidates, errors="coerce", format="mixed", dayfirst=False)
    parsed = parsed.where(parsed.dt.year.between(1900, 2100))
    for col, conv in [("units", lambda s: pd.to_numeric(s, errors="coerce")),
                      ("unit_price", lambda s: pd.to_numeric(s.str.replace(r"[^\d.\-]", "", regex=True), errors="coerce"))]:
        converted = conv(df[col].astype("string"))
        bad = converted.isna() | (converted <= 0)
        for idx in df.index[bad]:
            q.add(idx, col, "missing, non-numeric or <= 0", df.at[idx, col], "row dropped")
        df[col] = converted
    for idx in df.index[parsed.isna()]:
        q.add(idx, "date", "unparseable date", df.at[idx, "date"], "row dropped")
    df["date"] = parsed
    for col in ["region", "seller", "product"]:
        for idx in df.index[df[col].isna() | (df[col] == "")]:
            q.add(idx, col, "missing value", None, "row dropped")

    valid = (df["date"].notna() & (df["units"] > 0) & (df["unit_price"] > 0)
             & df[["region", "seller", "product"]].notna().all(axis=1)
             & (df[["region", "seller", "product"]] != "").all(axis=1))
    df = df[valid].copy()
    df["units"] = df["units"].astype(int)
    df["month"] = df["date"].dt.month
    df = df.sort_values("date").reset_index(drop=True)
    q.rows_out = len(df)
    return df, q
