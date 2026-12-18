"""Report configuration loaded from YAML."""
from __future__ import annotations

from pathlib import Path

import yaml
from pydantic import BaseModel


class ReportConfig(BaseModel):
    title: str = "Sales Report"
    currency_format: str = '"$"#,##0.00'
    date_format: str | None = None          # e.g. "%d/%m/%Y"; None = auto-detect
    columns: dict[str, str] = {}             # canonical name -> column name in the client's file

    @classmethod
    def load(cls, path: str | Path | None) -> ReportConfig:
        if path and Path(path).exists():
            return cls(**(yaml.safe_load(Path(path).read_text(encoding="utf-8")) or {}))
        return cls()
