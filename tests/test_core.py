from pathlib import Path

import pandas as pd
import pytest

from universal_excel_automation import detect_column_types, generate_report
from universal_excel_automation.cli import main

DATA = Path(__file__).resolve().parent.parent / "data"
SAMPLES = sorted(DATA.glob("*.xlsx"))


def test_detect_column_types_basic():
    df = pd.DataFrame({
        "amount": [1, 2, 3, 4, 5, 6],
        "when": pd.date_range("2024-01-01", periods=6).astype(str),
        "city": ["a", "b", "a", "b", "a", "b"],
    })
    types = detect_column_types(df)
    assert types["amount"] == "numeric"
    assert types["when"] == "date"
    assert types["city"] == "categorical"


def test_generate_report_synthetic(tmp_path):
    src = tmp_path / "in.xlsx"
    pd.DataFrame({
        "Date": pd.date_range("2024-01-01", periods=40, freq="7D"),
        "Region": ["N", "S"] * 20,
        "Amount": list(range(39)) + [10_000],
    }).to_excel(src, index=False)
    out = generate_report(src, tmp_path / "out.xlsx")
    sheets = pd.ExcelFile(out).sheet_names
    for expected in ("RawData", "NumericSummary", "MissingValues", "Outliers", "ID_Candidates"):
        assert expected in sheets
    assert "Region_Top" in sheets
    assert "Date_Monthly" in sheets
    outliers = pd.read_excel(out, sheet_name="Outliers")
    assert outliers.loc[outliers["Column"] == "Amount", "Outliers"].iloc[0] >= 1


@pytest.mark.skipif(not SAMPLES, reason="no sample data")
@pytest.mark.parametrize("sample", SAMPLES, ids=lambda p: p.name)
def test_generate_report_samples(sample, tmp_path):
    out = generate_report(sample, tmp_path / "r.xlsx")
    assert out.exists()
    assert "RawData" in pd.ExcelFile(out).sheet_names


def test_cli_single_file(tmp_path, capsys):
    src = tmp_path / "x.xlsx"
    pd.DataFrame({"a": [1, 2, 3], "b": ["x", "y", "x"]}).to_excel(src, index=False)
    assert main(["-i", str(src), "--output-dir", str(tmp_path / "out")]) == 0
    assert (tmp_path / "out" / "x_report.xlsx").exists()
