import pandas as pd
import pytest

from excel_reporter.ingest import clean, guess_mapping

MAP = {c: c for c in ["order_id", "date", "region", "seller", "product", "units", "unit_price"]}


def frame(rows):
    return pd.DataFrame(rows, columns=list(MAP)).astype(str)


def test_cleans_and_logs_every_fix():
    raw = frame([
        ["A1", "2026-01-05", " north ", "ANA TORRES", "Mouse", "2", "$ 25.00"],
        ["A1", "2026-01-05", "north", "Ana Torres", "Mouse", "2", "25"],     # duplicate
        ["A2", "01/07/2026", "South", "luis  quispe", "Laptop", "1", "1,200.50"],  # other date format
        ["A3", "not a date", "South", "Luis", "Laptop", "1", "900"],          # bad date
        ["A4", "2026-02-01", "East", "Rosa", "Mouse", "-3", "25"],            # negative units
        ["A5", "2026-02-02", "East", "Rosa", "Mouse", "abc", "25"],           # non-numeric
    ])
    df, q = clean(raw, MAP)
    assert q.rows_in == 6 and q.duplicates_removed == 1 and q.rows_out == 2 and q.rows_dropped == 3
    assert list(df["order_id"]) == ["A1", "A2"]
    assert df.loc[0, "region"] == "North" and df.loc[0, "seller"] == "Ana Torres"
    assert df.loc[1, "seller"] == "Luis Quispe"          # collapsed double space + title case
    assert df.loc[1, "unit_price"] == 1200.50           # thousands separator handled
    problems = {(i["column"], i["action"]) for i in q.issues}
    assert ("order_id", "removed") in problems and ("date", "row dropped") in problems
    assert ("units", "row dropped") in problems
    assert all(i["source_row"] >= 2 for i in q.issues)   # spreadsheet row numbers


def test_missing_mapping_is_explicit():
    with pytest.raises(ValueError, match="unit_price"):
        clean(frame([]), {k: v for k, v in MAP.items() if k != "unit_price"})


def test_guess_mapping_spanish_headers():
    cols = ["N° Pedido", "Fecha", "Zona", "Vendedor", "Producto", "Cantidad", "Precio Unit."]
    assert guess_mapping(cols) == dict(zip(MAP, cols, strict=True))


def test_garbage_dates_never_become_valid():
    raw = frame([[f"A{i}", d, "North", "Ana", "Mouse", "1", "10"] for i, d in
                 enumerate(["-3", "abc", "N/A", "", "12", "3026-01-01", "2026-03-04"])])
    df, q = clean(raw, MAP)
    assert list(df["order_id"]) == ["A6"]
    assert sum(i["column"] == "date" for i in q.issues) == 6
