"""Tests for historical financial analysis, CAGR edge cases, ratios, and balance sheet checks."""
import math
import pytest

from src.data_loader import load_project1_data
from src.financial_analysis import compute_cagr, compute_historical_analysis


def test_cagr_standard_and_edge_cases():
    assert math.isclose(compute_cagr(100.0, 146.41, 4), 0.10, rel_tol=1e-6)
    assert str(compute_cagr(0.0, 100.0, 4)).startswith("N/A")
    assert str(compute_cagr(-50.0, 100.0, 4)).startswith("N/A")
    assert str(compute_cagr(100.0, 0.0, 4)).startswith("N/A")
    assert str(compute_cagr(100.0, -20.0, 4)).startswith("N/A")
    assert str(compute_cagr(100.0, 120.0, 0)).startswith("N/A")


def test_historical_consolidated_integrity():
    ds = load_project1_data()
    hist = compute_historical_analysis(ds)
    max_imb = float(hist["bs_checks"].loc["bs_imbalance_inr_cr"].abs().max())
    assert max_imb <= 1e-6
    max_cash_diff = float(hist["bs_checks"].loc["bs_cash_vs_cfs_diff"].abs().max())
    assert max_cash_diff <= 1e-6
    assert float(ds.income_stmt.loc["revenue_from_operations", "FY2026"]) == pytest.approx(267021.0, abs=1.0)
    assert float(ds.income_stmt.loc["pat_total", "FY2026"]) == pytest.approx(49454.0, abs=1.0)
    ratios = hist["ratios"]
    for yr in ["FY2023", "FY2024", "FY2025", "FY2026"]:
        dupont = ratios.loc["DuPont_Net_Margin", yr] * ratios.loc["DuPont_Asset_Turnover", yr] * ratios.loc["DuPont_Equity_Multiplier", yr]
        assert float(dupont) == pytest.approx(float(ratios.loc["ROE", yr]), rel=1e-4)
