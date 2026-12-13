from pathlib import Path

import pandas as pd
import pytest

from consolidator.config import load_template

ROOT = Path(__file__).resolve().parent.parent


@pytest.fixture
def template():
    return load_template(ROOT / "config" / "template.toml")


@pytest.fixture
def roster():
    return pd.DataFrame({
        "employee_id": ["E1001", "E1002", "E2001"],
        "employee_name": ["Ana Reyes", "Ben Okafor", "Carla Silva"],
        "department": ["Finance", "Finance", "Sales"],
        "cost_center": ["CC-110", "CC-110", "CC-200"],
    })


def write_xlsx(path: Path, rows: list[list], sheets_before: dict[str, list[list]] | None = None) -> Path:
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    for name, lines in (sheets_before or {}).items():
        ws = wb.create_sheet(name)
        for line in lines:
            ws.append(line)
    ws = wb.create_sheet("Data")
    for line in rows:
        ws.append(line)
    wb.save(path)
    return path
