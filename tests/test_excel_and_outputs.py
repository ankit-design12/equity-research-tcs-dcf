"""Tests validating generated Excel workbook formulas, charts, and PDF output."""
from pathlib import Path
import openpyxl

from src.excel_validator import audit_openpyxl_structure

BASE_DIR = Path(__file__).resolve().parents[1]
XLSX_PATH = BASE_DIR / "outputs" / "TCS_Equity_Research_DCF_Model.xlsx"
PDF_PATH = BASE_DIR / "outputs" / "TCS_Equity_Research_DCF_Report.pdf"
CHARTS_DIR = BASE_DIR / "outputs" / "charts"


def test_excel_workbook_layer1_audit():
    assert XLSX_PATH.exists(), f"Missing workbook at {XLSX_PATH}"
    l1 = audit_openpyxl_structure(XLSX_PATH)
    assert l1["status"] == "PASS"
    assert l1["formula_count"] >= 400
    assert l1["defined_names_count"] == 0
    assert l1["syntax_issues"] == []

    wb = openpyxl.load_workbook(XLSX_PATH, data_only=False)
    required_tabs = {"Cover", "Dashboard", "Drivers", "Inputs", "Model", "Comps_Precedents", "Transaction_DCF", "Sources"}
    assert required_tabs.issubset(set(wb.sheetnames))


def test_pdf_and_charts_exist_and_nonempty():
    assert PDF_PATH.exists()
    assert PDF_PATH.stat().st_size > 20_000
    expected_charts = [
        "historical_revenue_margins.png",
        "segment_and_geo_mix.png",
        "football_field.png",
        "sensitivity_heatmap.png",
        "tornado_sensitivity.png",
        "monte_carlo_distribution.png",
    ]
    for fn in expected_charts:
        p = CHARTS_DIR / fn
        assert p.exists(), f"Missing chart {p}"
        assert p.stat().st_size > 5_000
