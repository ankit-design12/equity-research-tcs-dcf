"""Cost of Capital (WACC) & Peer Beta Regression Engine for Project 1."""
from dataclasses import dataclass
from typing import Dict
import numpy as np
import pandas as pd
from scipy import stats

from .data_loader import Project1Dataset


@dataclass
class WaccResult:
    peer_betas: pd.DataFrame
    tcs_raw_beta_2y_weekly: float
    tcs_raw_beta_5y_monthly: float
    peer_median_unlevered_beta: float
    tcs_relevered_beta: float
    tcs_blume_beta: float
    selected_beta_for_capm: float
    risk_free_rate: float
    equity_risk_premium: float
    cost_of_equity: float
    pre_tax_cost_of_debt: float
    tax_rate: float
    after_tax_cost_of_debt: float
    market_equity_inr_cr: float
    total_debt_incl_leases_inr_cr: float
    equity_weight: float
    debt_weight: float
    wacc: float


def compute_ols_beta(stock_returns: pd.Series, mkt_returns: pd.Series) -> Dict[str, float]:
    """Run OLS regression of stock returns on market returns."""
    aligned = pd.concat([stock_returns, mkt_returns], axis=1).dropna()
    x = aligned.iloc[:, 1].values
    y = aligned.iloc[:, 0].values
    reg = stats.linregress(x, y)
    return {
        "n_obs": int(len(aligned)),
        "beta": float(reg.slope),
        "alpha": float(reg.intercept),
        "r_squared": float(reg.rvalue ** 2),
        "std_err": float(reg.stderr),
        "p_value": float(reg.pvalue),
    }


def compute_wacc(ds: Project1Dataset, tax_rate: float = 0.2517) -> WaccResult:
    """Compute peer unlevered betas, Hamada relevered TCS beta, CAPM Ke, Kd, and WACC."""
    px = ds.daily_prices.copy()
    end_dt = px.index.max()

    weekly_ret = px.resample("W-FRI").last().pct_change().dropna()
    w2y = weekly_ret[weekly_ret.index >= end_dt - pd.DateOffset(years=2)]

    monthly_ret = px.resample("ME").last().pct_change().dropna()
    m5y = monthly_ret[monthly_ret.index >= end_dt - pd.DateOffset(years=5)]

    snap = ds.market_snapshot["tickers"]
    peers_bs = ds.peers_fy26

    # TCS debt & market cap (INR crore)
    tcs_mkt_cap_cr = float(snap["TCS"]["marketCap"]) / 1e7
    tcs_debt_cr = float(
        ds.balance_sheet.loc["current_lease_and_debt", "FY2026"]
        + ds.balance_sheet.loc["non_current_lease_and_debt", "FY2026"]
    )

    rows = []
    # TCS + 4 peers
    ticker_map = {
        "TCS": ("TCS.NS", tcs_mkt_cap_cr, tcs_debt_cr),
        "INFY": ("INFY.NS", float(snap["INFY"]["marketCap"]) / 1e7, float(peers_bs.loc["INFY", "total_debt_incl_leases"])),
        "HCLTECH": ("HCLTECH.NS", float(snap["HCLTECH"]["marketCap"]) / 1e7, float(peers_bs.loc["HCLTECH", "total_debt_incl_leases"])),
        "WIPRO": ("WIPRO.NS", float(snap["WIPRO"]["marketCap"]) / 1e7, float(peers_bs.loc["WIPRO", "total_debt_incl_leases"])),
        "TECHM": ("TECHM.NS", float(snap["TECHM"]["marketCap"]) / 1e7, float(peers_bs.loc["TECHM", "total_debt_incl_leases"])),
    }

    for code, (sym, mcap_cr, debt_cr) in ticker_map.items():
        rw = compute_ols_beta(w2y[sym], w2y["^NSEI"])
        rm = compute_ols_beta(m5y[sym], m5y["^NSEI"])
        d_to_e = debt_cr / mcap_cr
        unlev_w = rw["beta"] / (1.0 + (1.0 - tax_rate) * d_to_e)
        unlev_m = rm["beta"] / (1.0 + (1.0 - tax_rate) * d_to_e)
        rows.append({
            "company": code,
            "ticker": sym,
            "market_cap_inr_cr": round(mcap_cr, 2),
            "total_debt_incl_leases_inr_cr": round(debt_cr, 2),
            "debt_to_equity": round(d_to_e, 4),
            "beta_2y_weekly": round(rw["beta"], 4),
            "r2_2y_weekly": round(rw["r_squared"], 4),
            "se_2y_weekly": round(rw["std_err"], 4),
            "n_2y_weekly": rw["n_obs"],
            "beta_5y_monthly": round(rm["beta"], 4),
            "r2_5y_monthly": round(rm["r_squared"], 4),
            "se_5y_monthly": round(rm["std_err"], 4),
            "n_5y_monthly": rm["n_obs"],
            "unlevered_beta_2y_w": round(unlev_w, 4),
            "unlevered_beta_5y_m": round(unlev_m, 4),
        })

    beta_df = pd.DataFrame(rows).set_index("company")
    peer_only = beta_df.loc[["INFY", "HCLTECH", "WIPRO", "TECHM"]]
    peer_median_unlev = float(peer_only["unlevered_beta_2y_w"].median())

    tcs_raw_w = float(beta_df.loc["TCS", "beta_2y_weekly"])
    tcs_raw_m = float(beta_df.loc["TCS", "beta_5y_monthly"])
    tcs_de = tcs_debt_cr / tcs_mkt_cap_cr

    # Hamada relevering of peer median unlevered beta to TCS capital structure
    tcs_relev = peer_median_unlev * (1.0 + (1.0 - tax_rate) * tcs_de)
    # Also compute Blume-adjusted TCS 2Y weekly beta and blend 50/50 with peer-relevered for stability
    tcs_blume = 0.67 * tcs_raw_w + 0.33 * 1.0
    # Use TCS raw 2Y weekly beta directly (0.804) or peer-relevered? Use 50/50 blend of TCS 2Y weekly & peer-relevered, or TCS raw 2Y weekly:
    # Let's anchor selected beta cleanly to TCS 2Y weekly beta (0.804) cross-checked by peer-relevered (0.764) & Blume (0.869):
    # Using average of TCS 2Y weekly and Peer-relevered beta is transparent & standard; even cleaner: use TCS 2Y weekly (or 50/50 TCS 2Y-W + 5Y-M).
    # Let's use 50% TCS 2Y weekly + 50% Peer-Median Relevered Beta (documented clearly in Cost of Capital tab).
    selected_beta = 0.5 * tcs_raw_w + 0.5 * tcs_relev

    rf = float(ds.wacc_benchmarks["risk_free_rate_10y_gsec"])
    erp = float(ds.wacc_benchmarks["india_erp_damodaran"])
    ke = rf + selected_beta * erp

    # Cost of debt: implied FY26 finance cost / avg lease debt vs G-Sec + AAA spread
    avg_tcs_debt = 0.5 * (
        float(ds.balance_sheet.loc["current_lease_and_debt", "FY2025"] + ds.balance_sheet.loc["non_current_lease_and_debt", "FY2025"])
        + tcs_debt_cr
    )
    implied_kd = float(ds.income_stmt.loc["finance_costs", "FY2026"]) / avg_tcs_debt
    benchmark_kd = rf + float(ds.wacc_benchmarks["aaa_corporate_spread_over_gsec"])
    # Lease incremental borrowing rate / AAA corporate cost of debt
    pre_tax_kd = benchmark_kd  # ~8.20% vs implied ~11.87% (finance cost includes lease & interest on tax/claims)
    after_tax_kd = pre_tax_kd * (1.0 - tax_rate)

    total_cap = tcs_mkt_cap_cr + tcs_debt_cr
    eq_w = tcs_mkt_cap_cr / total_cap
    debt_w = tcs_debt_cr / total_cap
    wacc = eq_w * ke + debt_w * after_tax_kd

    return WaccResult(
        peer_betas=beta_df,
        tcs_raw_beta_2y_weekly=tcs_raw_w,
        tcs_raw_beta_5y_monthly=tcs_raw_m,
        peer_median_unlevered_beta=peer_median_unlev,
        tcs_relevered_beta=tcs_relev,
        tcs_blume_beta=tcs_blume,
        selected_beta_for_capm=selected_beta,
        risk_free_rate=rf,
        equity_risk_premium=erp,
        cost_of_equity=ke,
        pre_tax_cost_of_debt=pre_tax_kd,
        tax_rate=tax_rate,
        after_tax_cost_of_debt=after_tax_kd,
        market_equity_inr_cr=tcs_mkt_cap_cr,
        total_debt_incl_leases_inr_cr=tcs_debt_cr,
        equity_weight=eq_w,
        debt_weight=debt_w,
        wacc=wacc,
    )
