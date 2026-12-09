"""Operating DCF, Sensitivity Matrices, Reverse DCF, Tornado, Correlated Monte Carlo, and Transaction DCF."""
from dataclasses import dataclass
from datetime import date
from typing import Dict, List, Tuple
import numpy as np
import pandas as pd
from scipy import optimize, stats

from .data_loader import Project1Dataset
from .three_statement_model import FORECAST_YEARS, SCENARIO_ASSUMPTIONS, ThreeStatementOutput, run_three_statement_model


@dataclass
class DcfValuationResult:
    scenario: str
    wacc: float
    terminal_growth: float
    exit_ev_ebitda: float
    pv_fcff_5yr: float
    terminal_value_gordon: float
    pv_tv_gordon: float
    enterprise_value_gordon: float
    tv_pct_of_ev_gordon: float
    implied_terminal_reinvestment_rate: float
    terminal_value_exit_mult: float
    pv_tv_exit_mult: float
    enterprise_value_exit_mult: float
    enterprise_value_blended: float
    cash_and_liquid_inv: float
    total_debt_incl_leases: float
    minority_interest: float
    equity_value_gordon: float
    equity_value_exit_mult: float
    equity_value_blended: float
    diluted_shares_crore: float
    intrinsic_price_gordon: float
    intrinsic_price_exit_mult: float
    intrinsic_price_blended: float
    current_market_price: float
    upside_gordon_pct: float
    upside_blended_pct: float
    cash_flow_table: pd.DataFrame


def yearfrac_act_365(d1: date, d2: date) -> float:
    """Exact day-count year fraction compatible with Excel YEARFRAC actual/365 basis."""
    return (d2 - d1).days / 365.0


def xnpv(rate: float, cash_flows: List[float], dates: List[date]) -> float:
    """Excel-compatible XNPV calculation."""
    t0 = dates[0]
    return float(sum(cf / ((1.0 + rate) ** ((d - t0).days / 365.0)) for cf, d in zip(cash_flows, dates)))


def xirr(cash_flows: List[float], dates: List[date]) -> float:
    """Excel-compatible XIRR solver using Brent's method."""
    if not (any(c < 0 for c in cash_flows) and any(c > 0 for c in cash_flows)):
        raise ValueError("XIRR requires at least one negative and one positive cash flow.")
    return float(optimize.brentq(lambda r: xnpv(r, cash_flows, dates), -0.95, 5.0, maxiter=500))


def compute_operating_dcf(
    ds: Project1Dataset,
    model_out: ThreeStatementOutput,
    wacc: float,
    terminal_growth: float | None = None,
    exit_ev_ebitda: float | None = None,
    assumed_ronic: float = 0.25,
) -> DcfValuationResult:
    """Compute intrinsic Operating FCFF DCF (Gordon Growth, Exit EV/EBITDA, and Blended)."""
    cfg = SCENARIO_ASSUMPTIONS[model_out.scenario]
    g = float(cfg["terminal_growth"] if terminal_growth is None else terminal_growth)
    mult = float(cfg["exit_ev_ebitda"] if exit_ev_ebitda is None else exit_ev_ebitda)
    if g >= wacc:
        raise ValueError(f"Terminal growth ({g:.4f}) must be strictly less than WACC ({wacc:.4f}).")

    fcff_df = model_out.fcff_schedule.copy()
    fcffs = [float(fcff_df.loc["FCFF", yr]) for yr in FORECAST_YEARS]
    ebitda_5 = float(fcff_df.loc["EBITDA", FORECAST_YEARS[-1]])
    fcff_5 = fcffs[-1]

    disc_factors = [1.0 / ((1.0 + wacc) ** t) for t in range(1, 6)]
    pvs = [f * d for f, d in zip(fcffs, disc_factors)]
    pv_fcff = float(sum(pvs))

    tv_gordon = (fcff_5 * (1.0 + g)) / (wacc - g)
    pv_tv_gordon = tv_gordon * disc_factors[-1]
    ev_gordon = pv_fcff + pv_tv_gordon
    tv_pct = pv_tv_gordon / ev_gordon if ev_gordon > 0 else np.nan
    implied_reinv = g / assumed_ronic if assumed_ronic > 0 else np.nan

    tv_mult = ebitda_5 * mult
    pv_tv_mult = tv_mult * disc_factors[-1]
    ev_mult = pv_fcff + pv_tv_mult
    ev_blended = 0.5 * (ev_gordon + ev_mult)

    bs26 = ds.balance_sheet["FY2026"]
    cash_liq = float(bs26["cash_and_cash_equivalents"] + bs26["current_investments_and_bank_deposits"])
    total_debt = float(bs26["current_lease_and_debt"] + bs26["non_current_lease_and_debt"])
    nci = float(bs26["non_controlling_interest"])
    shares_cr = float(ds.shares_crore["FY2026"])
    mkt_price = float(ds.market_snapshot["tickers"]["TCS"]["currentPrice"])

    eq_gordon = ev_gordon + cash_liq - total_debt - nci
    eq_mult = ev_mult + cash_liq - total_debt - nci
    eq_blended = ev_blended + cash_liq - total_debt - nci

    px_gordon = eq_gordon / shares_cr
    px_mult = eq_mult / shares_cr
    px_blended = eq_blended / shares_cr

    cf_tbl = fcff_df.loc[["EBITDA", "EBIT", "Less_Cash_Taxes_on_EBIT", "NOPAT", "Plus_DA", "Less_CapEx", "Less_Change_in_NWC", "FCFF"]].copy()
    cf_tbl.loc["Discount_Factor"] = disc_factors
    cf_tbl.loc["PV_of_FCFF"] = pvs

    return DcfValuationResult(
        scenario=model_out.scenario,
        wacc=wacc,
        terminal_growth=g,
        exit_ev_ebitda=mult,
        pv_fcff_5yr=pv_fcff,
        terminal_value_gordon=tv_gordon,
        pv_tv_gordon=pv_tv_gordon,
        enterprise_value_gordon=ev_gordon,
        tv_pct_of_ev_gordon=tv_pct,
        implied_terminal_reinvestment_rate=implied_reinv,
        terminal_value_exit_mult=tv_mult,
        pv_tv_exit_mult=pv_tv_mult,
        enterprise_value_exit_mult=ev_mult,
        enterprise_value_blended=ev_blended,
        cash_and_liquid_inv=cash_liq,
        total_debt_incl_leases=total_debt,
        minority_interest=nci,
        equity_value_gordon=eq_gordon,
        equity_value_exit_mult=eq_mult,
        equity_value_blended=eq_blended,
        diluted_shares_crore=shares_cr,
        intrinsic_price_gordon=px_gordon,
        intrinsic_price_exit_mult=px_mult,
        intrinsic_price_blended=px_blended,
        current_market_price=mkt_price,
        upside_gordon_pct=px_gordon / mkt_price - 1.0,
        upside_blended_pct=px_blended / mkt_price - 1.0,
        cash_flow_table=cf_tbl,
    )


def build_sensitivity_tables(ds: Project1Dataset, base_wacc: float) -> Dict[str, pd.DataFrame]:
    """Generate 2-way and 1-way DCF sensitivity tables for Base Case intrinsic value per share."""
    base_model = run_three_statement_model(ds, scenario="Base")

    wacc_grid = [round(base_wacc + d, 4) for d in [-0.015, -0.0075, 0.0, 0.0075, 0.015]]
    g_grid = [0.040, 0.045, 0.050, 0.055, 0.060]
    mult_grid = [11.0, 12.0, 13.0, 14.0, 15.0]

    wacc_vs_g = pd.DataFrame(index=[f"{w:.2%}" for w in wacc_grid], columns=[f"{g:.2%}" for g in g_grid], dtype=float)
    wacc_vs_mult = pd.DataFrame(index=[f"{w:.2%}" for w in wacc_grid], columns=[f"{m:.1f}x" for m in mult_grid], dtype=float)

    for w in wacc_grid:
        for g in g_grid:
            res = compute_operating_dcf(ds, base_model, wacc=w, terminal_growth=g)
            wacc_vs_g.loc[f"{w:.2%}", f"{g:.2%}"] = round(res.intrinsic_price_gordon, 2)
        for m in mult_grid:
            res = compute_operating_dcf(ds, base_model, wacc=w, exit_ev_ebitda=m)
            wacc_vs_mult.loc[f"{w:.2%}", f"{m:.1f}x"] = round(res.intrinsic_price_exit_mult, 2)

    # Revenue growth shift vs EBIT margin (via cash_cor_pct shift) sensitivity
    rev_shifts = [-0.025, -0.0125, 0.0, 0.0125, 0.025]
    margin_shifts = [-0.020, -0.010, 0.0, 0.010, 0.020]
    base_cfg = SCENARIO_ASSUMPTIONS["Base"]

    rev_vs_margin = pd.DataFrame(
        index=[f"{s:+.2%}" for s in rev_shifts],
        columns=[f"{m:+.1%}" for m in margin_shifts],
        dtype=float,
    )
    for rs in rev_shifts:
        for ms in margin_shifts:
            ov = {
                "rev_growth": [g + rs for g in base_cfg["rev_growth"]],
                "cash_cor_pct": [c - ms for c in base_cfg["cash_cor_pct"]],
            }
            m_out = run_three_statement_model(ds, "Base", custom_overrides=ov)
            d_res = compute_operating_dcf(ds, m_out, wacc=base_wacc)
            rev_vs_margin.loc[f"{rs:+.2%}", f"{ms:+.1%}"] = round(d_res.intrinsic_price_gordon, 2)

    # CapEx & Working Capital sensitivities
    capex_shifts = [-0.005, 0.0, 0.005, 0.010]
    capex_sens = []
    for cs in capex_shifts:
        m_out = run_three_statement_model(ds, "Base", custom_overrides={"capex_pct_rev": [c + cs for c in base_cfg["capex_pct_rev"]]})
        d_res = compute_operating_dcf(ds, m_out, wacc=base_wacc)
        capex_sens.append({"CapEx_pct_Rev_Shift": f"{cs:+.1%}", "Intrinsic_Price_Gordon": round(d_res.intrinsic_price_gordon, 2)})

    ar_shifts = [-10.0, -5.0, 0.0, 5.0, 10.0]
    nwc_sens = []
    for ars in ar_shifts:
        m_out = run_three_statement_model(ds, "Base", custom_overrides={"ar_days": [a + ars for a in base_cfg["ar_days"]]})
        d_res = compute_operating_dcf(ds, m_out, wacc=base_wacc)
        nwc_sens.append({"AR_Days_Shift": f"{ars:+.0f}d", "Intrinsic_Price_Gordon": round(d_res.intrinsic_price_gordon, 2)})

    return {
        "wacc_vs_g": wacc_vs_g,
        "wacc_vs_exit_mult": wacc_vs_mult,
        "rev_growth_vs_ebit_margin": rev_vs_margin,
        "capex_sensitivity": pd.DataFrame(capex_sens),
        "nwc_sensitivity": pd.DataFrame(nwc_sens),
    }


def compute_reverse_dcf(ds: Project1Dataset, base_wacc: float) -> Dict[str, float]:
    """Solve for the constant 5-year revenue CAGR that equates Gordon Growth DCF intrinsic price to market price."""
    mkt_price = float(ds.market_snapshot["tickers"]["TCS"]["currentPrice"])

    def price_gap(const_g: float) -> float:
        ov = {"rev_growth": [const_g] * 5}
        m_out = run_three_statement_model(ds, "Base", custom_overrides=ov)
        d_res = compute_operating_dcf(ds, m_out, wacc=base_wacc)
        return d_res.intrinsic_price_gordon - mkt_price

    implied_rev_cagr = float(optimize.brentq(price_gap, -0.05, 0.25, maxiter=200))
    m_imp = run_three_statement_model(ds, "Base", custom_overrides={"rev_growth": [implied_rev_cagr] * 5})
    d_imp = compute_operating_dcf(ds, m_imp, wacc=base_wacc)
    fcff_start = float(ds.cash_flow["FY2026"]["operating_cash_flow"] - ds.cash_flow["FY2026"]["capex_ppe_and_intangibles"])
    fcff_end = float(m_imp.fcff_schedule.loc["FCFF", "FY2031E"])
    implied_fcff_cagr = (fcff_end / fcff_start) ** (1.0 / 5.0) - 1.0
    base_fcff_cagr = (
        float(run_three_statement_model(ds, "Base").fcff_schedule.loc["FCFF", "FY2031E"]) / fcff_start
    ) ** (1.0 / 5.0) - 1.0

    return {
        "current_market_price": mkt_price,
        "base_wacc": base_wacc,
        "base_terminal_growth": float(SCENARIO_ASSUMPTIONS["Base"]["terminal_growth"]),
        "implied_5yr_revenue_cagr": implied_rev_cagr,
        "implied_5yr_fcff_cagr": implied_fcff_cagr,
        "base_case_5yr_fcff_cagr": base_fcff_cagr,
        "implied_intrinsic_price_check": d_imp.intrinsic_price_gordon,
    }


def compute_tornado_analysis(ds: Project1Dataset, base_wacc: float) -> pd.DataFrame:
    """One-at-a-time Bear-to-Bull sensitivity swing on Gordon Growth intrinsic value per share."""
    base_model = run_three_statement_model(ds, "Base")
    base_px = compute_operating_dcf(ds, base_model, wacc=base_wacc).intrinsic_price_gordon
    bear = SCENARIO_ASSUMPTIONS["Bear"]
    bull = SCENARIO_ASSUMPTIONS["Bull"]

    tests = [
        ("WACC (+/- 1.50%)", lambda: compute_operating_dcf(ds, base_model, wacc=base_wacc + 0.015).intrinsic_price_gordon,
         lambda: compute_operating_dcf(ds, base_model, wacc=base_wacc - 0.015).intrinsic_price_gordon),
        ("Revenue Growth (Bear vs Bull)", lambda: compute_operating_dcf(ds, run_three_statement_model(ds, "Base", custom_overrides={"rev_growth": bear["rev_growth"]}), wacc=base_wacc).intrinsic_price_gordon,
         lambda: compute_operating_dcf(ds, run_three_statement_model(ds, "Base", custom_overrides={"rev_growth": bull["rev_growth"]}), wacc=base_wacc).intrinsic_price_gordon),
        ("Operating Margin (Bear vs Bull)", lambda: compute_operating_dcf(ds, run_three_statement_model(ds, "Base", custom_overrides={"cash_cor_pct": bear["cash_cor_pct"], "cash_sga_pct": bear["cash_sga_pct"]}), wacc=base_wacc).intrinsic_price_gordon,
         lambda: compute_operating_dcf(ds, run_three_statement_model(ds, "Base", custom_overrides={"cash_cor_pct": bull["cash_cor_pct"], "cash_sga_pct": bull["cash_sga_pct"]}), wacc=base_wacc).intrinsic_price_gordon),
        ("Terminal Growth (4.0% vs 5.5%)", lambda: compute_operating_dcf(ds, base_model, wacc=base_wacc, terminal_growth=0.040).intrinsic_price_gordon,
         lambda: compute_operating_dcf(ds, base_model, wacc=base_wacc, terminal_growth=0.055).intrinsic_price_gordon),
        ("Receivables Days (Bear vs Bull)", lambda: compute_operating_dcf(ds, run_three_statement_model(ds, "Base", custom_overrides={"ar_days": bear["ar_days"]}), wacc=base_wacc).intrinsic_price_gordon,
         lambda: compute_operating_dcf(ds, run_three_statement_model(ds, "Base", custom_overrides={"ar_days": bull["ar_days"]}), wacc=base_wacc).intrinsic_price_gordon),
        ("CapEx % Revenue (Bear vs Bull)", lambda: compute_operating_dcf(ds, run_three_statement_model(ds, "Base", custom_overrides={"capex_pct_rev": bear["capex_pct_rev"]}), wacc=base_wacc).intrinsic_price_gordon,
         lambda: compute_operating_dcf(ds, run_three_statement_model(ds, "Base", custom_overrides={"capex_pct_rev": bull["capex_pct_rev"]}), wacc=base_wacc).intrinsic_price_gordon),
    ]

    rows = []
    for label, low_fn, high_fn in tests:
        low_v = float(low_fn())
        high_v = float(high_fn())
        lo, hi = min(low_v, high_v), max(low_v, high_v)
        rows.append({
            "driver": label,
            "low_price": round(lo, 2),
            "base_price": round(base_px, 2),
            "high_price": round(hi, 2),
            "spread": round(hi - lo, 2),
        })
    return pd.DataFrame(rows).sort_values("spread", ascending=False).reset_index(drop=True)


def run_correlated_monte_carlo(
    ds: Project1Dataset,
    base_wacc: float,
    n_valid_draws: int = 10000,
    seed: int = 42,
) -> Dict[str, object]:
    """Correlated Gaussian Copula Monte Carlo with rejection sampling for WACC - g >= 1.50%."""
    rng = np.random.default_rng(seed)

    # Order: [rev_growth_shift, ebit_margin_shift, wacc, terminal_g]
    latent_corr = np.array([
        [1.00, 0.40, 0.00, 0.00],
        [0.40, 1.00, 0.00, 0.00],
        [0.00, 0.00, 1.00, 0.25],
        [0.00, 0.00, 0.25, 1.00],
    ])
    chol = np.linalg.cholesky(latent_corr)

    # Marginal parameters
    # rev_growth_shift around Base (Bear ~ -2.8%, Base = 0, Bull ~ +2.3%)
    tri_rev = (-0.028, 0.0, 0.023)
    # ebit_margin_shift around Base (Bear ~ -2.2%, Base = 0, Bull ~ +1.6%)
    tri_mgn = (-0.022, 0.0, 0.016)
    # WACC truncated normal (mu=base_wacc, sigma=0.0085, bounds=base_wacc +/- 0.025)
    wacc_sigma = 0.0085
    wacc_low, wacc_high = base_wacc - 0.025, base_wacc + 0.025
    a_trunc = (wacc_low - base_wacc) / wacc_sigma
    b_trunc = (wacc_high - base_wacc) / wacc_sigma
    # Terminal growth Triangular(4.0%, 5.0%, 5.5%)
    tri_g = (0.040, 0.050, 0.055)

    def inv_triangular(u: np.ndarray, left: float, mode: float, right: float) -> np.ndarray:
        c = (mode - left) / (right - left)
        return stats.triang.ppf(u, c, loc=left, scale=right - left)

    # Vectorized closed-form inverse CDF for truncated normal (orders of magnitude faster than truncnorm.ppf)
    phi_a = float(stats.norm.cdf(a_trunc))
    phi_b = float(stats.norm.cdf(b_trunc))

    valid_rev, valid_mgn, valid_wacc, valid_g = [], [], [], []
    total_attempted = 0
    rejected_count = 0

    while sum(len(x) for x in valid_rev) < n_valid_draws:
        rem = n_valid_draws - sum(len(x) for x in valid_rev)
        batch = max(2000, int(rem * 1.15))
        z = rng.standard_normal((batch, 4)) @ chol.T
        u = stats.norm.cdf(z)

        rev_s = inv_triangular(u[:, 0], *tri_rev)
        mgn_s = inv_triangular(u[:, 1], *tri_mgn)
        wacc_s = base_wacc + wacc_sigma * stats.norm.ppf(phi_a + u[:, 2] * (phi_b - phi_a))
        g_s = inv_triangular(u[:, 3], *tri_g)

        mask = (wacc_s - g_s) >= 0.015
        total_attempted += batch
        rejected_count += int((~mask).sum())

        valid_rev.append(rev_s[mask])
        valid_mgn.append(mgn_s[mask])
        valid_wacc.append(wacc_s[mask])
        valid_g.append(g_s[mask])

    rev_arr = np.concatenate(valid_rev)[:n_valid_draws]
    mgn_arr = np.concatenate(valid_mgn)[:n_valid_draws]
    wacc_arr = np.concatenate(valid_wacc)[:n_valid_draws]
    g_arr = np.concatenate(valid_g)[:n_valid_draws]

    # Fast vectorized DCF evaluator matching Base 3-statement cash-flow structure
    base_model = run_three_statement_model(ds, "Base")
    base_cfg = SCENARIO_ASSUMPTIONS["Base"]
    rev26 = float(ds.income_stmt.loc["revenue_from_operations", "FY2026"])
    bs26 = ds.balance_sheet["FY2026"]
    prev_nwc = float(bs26["trade_receivables"] + bs26["other_current_operating_assets"] - bs26["trade_payables"] - bs26["other_current_liabilities"])
    cash_liq = float(bs26["cash_and_cash_equivalents"] + bs26["current_investments_and_bank_deposits"])
    total_debt = float(bs26["current_lease_and_debt"] + bs26["non_current_lease_and_debt"])
    nci = float(bs26["non_controlling_interest"])
    shares_cr = float(ds.shares_crore["FY2026"])
    mkt_price = float(ds.market_snapshot["tickers"]["TCS"]["currentPrice"])
    tax_rate = 0.2517

    # Compute Base D&A schedule (from base_model) and scale marginal D&A slightly with CapEx
    base_da = np.array([float(base_model.fcff_schedule.loc["Plus_DA", y]) for y in FORECAST_YEARS])
    base_rev_g = np.array(base_cfg["rev_growth"])
    base_cor = np.array(base_cfg["cash_cor_pct"])
    base_sga = np.array(base_cfg["cash_sga_pct"])
    base_ar_d = np.array(base_cfg["ar_days"])
    base_oca = np.array(base_cfg["other_ca_pct"])
    base_ap_d = np.array(base_cfg["ap_days"])
    base_ocl = np.array(base_cfg["other_cl_pct"])
    base_capex_p = np.array(base_cfg["capex_pct_rev"])

    prices = np.zeros(n_valid_draws, dtype=float)
    rev_prev = np.full(n_valid_draws, rev26, dtype=float)
    nwc_prev = np.full(n_valid_draws, prev_nwc, dtype=float)
    pv_fcff = np.zeros(n_valid_draws, dtype=float)

    for t in range(5):
        rev_t = rev_prev * (1.0 + base_rev_g[t] + rev_arr)
        # Margin shift lowers/raises cash_cor_pct while keeping cash_sga_pct at Base
        cash_opex_t = rev_t * (base_cor[t] - mgn_arr + base_sga[t])
        ebitda_t = rev_t - cash_opex_t
        ebit_t = ebitda_t - base_da[t]
        capex_t = rev_t * base_capex_p[t]
        nwc_t = (rev_t * (base_ar_d[t] / 365.0) + rev_t * base_oca[t]) - (
            cash_opex_t * (base_ap_d[t] / 365.0) + rev_t * base_ocl[t]
        )
        dnwc_t = nwc_t - nwc_prev
        fcff_t = ebit_t * (1.0 - tax_rate) + base_da[t] - capex_t - dnwc_t
        pv_fcff += fcff_t / ((1.0 + wacc_arr) ** (t + 1))
        rev_prev = rev_t
        nwc_prev = nwc_t
        if t == 4:
            fcff_5 = fcff_t

    tv_arr = (fcff_5 * (1.0 + g_arr)) / (wacc_arr - g_arr)
    ev_arr = pv_fcff + tv_arr / ((1.0 + wacc_arr) ** 5)
    eq_arr = ev_arr + cash_liq - total_debt - nci
    prices = eq_arr / shares_cr

    draws_df = pd.DataFrame({
        "rev_growth_shift": rev_arr,
        "ebit_margin_shift": mgn_arr,
        "wacc": wacc_arr,
        "terminal_g": g_arr,
        "intrinsic_price": prices,
    })

    return {
        "n_valid": n_valid_draws,
        "total_attempted": total_attempted,
        "rejected_count": rejected_count,
        "rejection_rate_pct": (rejected_count / total_attempted) * 100.0,
        "seed": seed,
        "latent_corr_matrix": pd.DataFrame(
            latent_corr,
            index=["rev_growth_shift", "ebit_margin_shift", "wacc", "terminal_g"],
            columns=["rev_growth_shift", "ebit_margin_shift", "wacc", "terminal_g"],
        ),
        "realised_pearson_corr": draws_df[["rev_growth_shift", "ebit_margin_shift", "wacc", "terminal_g"]].corr(method="pearson"),
        "realised_spearman_corr": draws_df[["rev_growth_shift", "ebit_margin_shift", "wacc", "terminal_g"]].corr(method="spearman"),
        "summary": {
            "mean": float(np.mean(prices)),
            "std": float(np.std(prices, ddof=1)),
            "p05": float(np.percentile(prices, 5)),
            "p10": float(np.percentile(prices, 10)),
            "p25": float(np.percentile(prices, 25)),
            "p50_median": float(np.percentile(prices, 50)),
            "p75": float(np.percentile(prices, 75)),
            "p90": float(np.percentile(prices, 90)),
            "p95": float(np.percentile(prices, 95)),
            "prob_above_market_price": float(np.mean(prices > mkt_price)),
            "market_price": mkt_price,
        },
        "simulated_prices": prices,
    }


def compute_transaction_dcf(
    ds: Project1Dataset,
    model_out: ThreeStatementOutput,
    wacc: float,
    entry_date: date = date(2026, 12, 8),
    fy1_end: date = date(2027, 3, 31),
    exit_ev_ebitda: float = 13.0,
    terminal_growth: float = 0.050,
) -> Dict[str, object]:
    """Separate Entry/Exit Transaction DCF module mirroring CFI template conventions (stub YEARFRAC, XNPV, XIRR)."""
    bs26 = ds.balance_sheet["FY2026"]
    cash_liq = float(bs26["cash_and_cash_equivalents"] + bs26["current_investments_and_bank_deposits"])
    total_debt = float(bs26["current_lease_and_debt"] + bs26["non_current_lease_and_debt"])
    shares_cr = float(ds.shares_crore["FY2026"])
    mkt_price = float(ds.market_snapshot["tickers"]["TCS"]["currentPrice"])
    mkt_cap = shares_cr * mkt_price
    entry_ev = mkt_cap + total_debt - cash_liq

    dates = [
        entry_date,
        fy1_end,
        date(2028, 3, 31),
        date(2029, 3, 31),
        date(2030, 3, 31),
        date(2031, 3, 31),
        date(2031, 3, 31),  # Exit
    ]
    year_fracs = [None] + [yearfrac_act_365(dates[i - 1], dates[i]) for i in range(1, 6)] + [None]

    fcff_df = model_out.fcff_schedule
    ufcfs = [float(fcff_df.loc["FCFF", y]) for y in FORECAST_YEARS]
    ebitda_5 = float(fcff_df.loc["EBITDA", FORECAST_YEARS[-1]])

    tv_perp = (ufcfs[-1] * (1.0 + terminal_growth)) / (wacc - terminal_growth)
    tv_mult = ebitda_5 * exit_ev_ebitda
    tv_avg = 0.5 * (tv_perp + tv_mult)

    # Transaction CF for XNPV (Entry=0, Stub-adjusted UFCFs, Exit=TV Avg)
    xnpv_cfs = [0.0] + [u * yf for u, yf in zip(ufcfs, year_fracs[1:6])] + [tv_avg]
    # Transaction CF for XIRR (Entry=-Entry EV)
    xirr_cfs = [-entry_ev] + [u * yf for u, yf in zip(ufcfs, year_fracs[1:6])] + [tv_avg]

    intrinsic_ev = xnpv(wacc, xnpv_cfs, dates)
    intrinsic_eq = intrinsic_ev + cash_liq - total_debt
    intrinsic_px = intrinsic_eq / shares_cr
    implied_irr = xirr(xirr_cfs, dates)

    schedule = pd.DataFrame({
        "Period": ["Entry", "FY2027E (Stub)", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Exit"],
        "Date": [str(d) for d in dates],
        "Year_Fraction": [round(yf, 4) if yf is not None else np.nan for yf in year_fracs],
        "Full_Year_UFCF": [0.0] + ufcfs + [0.0],
        "Entry_Exit": [-entry_ev, 0.0, 0.0, 0.0, 0.0, 0.0, tv_avg],
        "Transaction_CF_XNPV": xnpv_cfs,
        "Transaction_CF_XIRR": xirr_cfs,
    })

    return {
        "entry_date": str(entry_date),
        "fy1_end": str(fy1_end),
        "stub_year_fraction": year_fracs[1],
        "wacc": wacc,
        "terminal_growth": terminal_growth,
        "exit_ev_ebitda": exit_ev_ebitda,
        "tv_perpetual": tv_perp,
        "tv_exit_mult": tv_mult,
        "tv_average": tv_avg,
        "market_cap": mkt_cap,
        "market_ev": entry_ev,
        "intrinsic_ev_xnpv": intrinsic_ev,
        "intrinsic_equity_value": intrinsic_eq,
        "intrinsic_price_per_share": intrinsic_px,
        "current_price_per_share": mkt_price,
        "target_price_upside_pct": intrinsic_px / mkt_price - 1.0,
        "implied_xirr": implied_irr,
        "schedule": schedule,
    }
