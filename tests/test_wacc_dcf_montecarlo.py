"""Tests for WACC, FCFF DCF, Reverse DCF, Monte Carlo copula correlations, and Transaction DCF."""
import pytest

from src.cost_of_capital import compute_wacc
from src.data_loader import load_project1_data
from src.dcf_valuation import (
    compute_operating_dcf,
    compute_reverse_dcf,
    compute_transaction_dcf,
    run_correlated_monte_carlo,
)
from src.three_statement_model import run_three_statement_model


def test_wacc_and_fcff_golden_checks():
    ds = load_project1_data()
    wacc_res = compute_wacc(ds)
    assert 0.10 < wacc_res.cost_of_equity < 0.16
    assert 0.05 < wacc_res.wacc < 0.15
    assert wacc_res.tcs_relevered_beta > 0.5

    m_base = run_three_statement_model(ds, scenario="Base")
    dcf = compute_operating_dcf(ds, m_base, wacc=wacc_res.wacc)

    ebit27 = float(m_base.income_statement.loc["EBIT", "FY2027E"])
    nopat27 = ebit27 * (1.0 - 0.2517)
    da27 = float(m_base.income_statement.loc["Depreciation_and_Amortisation", "FY2027E"])
    capex27 = -float(m_base.cash_flow_statement.loc["Less_CapEx", "FY2027E"])
    dnwc27 = -float(m_base.cash_flow_statement.loc["Less_Change_in_NWC", "FY2027E"])
    expected_fcff27 = nopat27 + da27 - capex27 - dnwc27
    assert float(dcf.cash_flow_table.loc["FCFF", "FY2027E"]) == pytest.approx(expected_fcff27, rel=1e-6)

    expected_eq = dcf.enterprise_value_gordon - dcf.total_debt_incl_leases + dcf.cash_and_liquid_inv - dcf.minority_interest
    assert dcf.equity_value_gordon == pytest.approx(expected_eq, rel=1e-6)
    assert dcf.intrinsic_price_gordon == pytest.approx(expected_eq / dcf.diluted_shares_crore, rel=1e-6)


def test_reverse_dcf_reproduces_market_price():
    ds = load_project1_data()
    wacc_res = compute_wacc(ds)
    rev = compute_reverse_dcf(ds, wacc_res.wacc)
    mkt_px = float(ds.market_snapshot["tickers"]["TCS"]["currentPrice"])
    assert rev["implied_intrinsic_price_check"] == pytest.approx(mkt_px, abs=1.0)
    assert 0.02 < rev["implied_5yr_revenue_cagr"] < 0.20


def test_monte_carlo_determinism_and_correlations():
    ds = load_project1_data()
    wacc_res = compute_wacc(ds)
    mc1 = run_correlated_monte_carlo(ds, wacc_res.wacc, n_valid_draws=1000, seed=42)
    mc2 = run_correlated_monte_carlo(ds, wacc_res.wacc, n_valid_draws=1000, seed=42)
    assert mc1["summary"]["p50_median"] == pytest.approx(mc2["summary"]["p50_median"], rel=1e-9)
    sp = mc1["realised_spearman_corr"]
    assert 0.20 < float(sp.loc["rev_growth_shift", "ebit_margin_shift"]) < 0.60
    assert 0.05 < float(sp.loc["wacc", "terminal_g"]) < 0.45
    assert 0.0 <= mc1["rejection_rate_pct"] < 20.0


def test_transaction_dcf_irregular_xnpv_and_xirr():
    ds = load_project1_data()
    wacc_res = compute_wacc(ds)
    m_base = run_three_statement_model(ds, scenario="Base")
    tx = compute_transaction_dcf(ds, m_base, wacc_res.wacc)
    assert 0.20 < tx["stub_year_fraction"] < 0.45
    assert tx["intrinsic_ev_xnpv"] > 0
    assert 0.05 < tx["implied_xirr"] < 0.30
