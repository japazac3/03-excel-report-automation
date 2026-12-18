import shutil
import subprocess
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from excel_reporter.cli import generate
from excel_reporter.config import ReportConfig

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    tmp = tmp_path_factory.mktemp("rep")
    cfg = ReportConfig.load(ROOT / "config.yaml")
    path, q = generate(ROOT / "examples" / "ventas_raw.csv", tmp / "r.xlsx", cfg)
    return path, q, tmp


def test_workbook_structure(built):
    path, q, _ = built
    wb = openpyxl.load_workbook(path)
    assert wb.sheetnames == ["Summary", "By Seller", "By Product", "Data Quality", "Data"]
    data = wb["Data"]
    assert data.max_row == q.rows_out + 1
    assert data["I2"].value == "=F2*G2"                    # live formulas, not pasted values
    assert wb["Summary"]["B5"].value.startswith("=SUM(")
    assert len(wb["Summary"]._charts) == 2


@pytest.mark.skipif(not shutil.which("libreoffice"), reason="LibreOffice not installed")
def test_formulas_recalculate_to_pandas_totals(built):
    """Recalculate in LibreOffice and compare every headline figure with pandas."""
    path, q, tmp = built
    subprocess.run(["libreoffice", "--headless", "--convert-to", "xlsx", "--outdir", str(tmp / "calc"), str(path)],
                   check=True, capture_output=True, timeout=180)
    wb = openpyxl.load_workbook(tmp / "calc" / path.name, data_only=True)
    raw = pd.read_excel(path, sheet_name="Data")
    expected = (raw["Units"] * raw["Unit Price"]).sum()
    s = wb["Summary"]
    assert s["B5"].value == pytest.approx(expected, rel=1e-9)
    assert s["D5"].value == q.rows_out
    errors = [c.coordinate for ws in wb for row in ws.iter_rows() for c in row
              if isinstance(c.value, str) and c.value.startswith(("#", "Err:"))]
    assert errors == []
