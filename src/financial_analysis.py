"""Historical financial statement analysis, common-size, ratios, DuPont, and cash conversion."""
from typing import Dict, Optional, Tuple, Union
import numpy as np
import pandas as pd

from .data_loader import Project1Dataset


def safe_div(num: float, den: float) -> Optional[float]:
    """Return num / den or None if denominator is zero or NaN."""
    if den is None or num is None or np.isnan(den) or np.isnan(num) or abs(den) < 1e-12:
        return None
    return float(num) / float(den)


def compute_cagr(
    start_val: float, end_val: float, periods: int
) -> Union[float, str]:
    """Compute CAGR only when start_val > 0 and end_val > 0; otherwise return N/A label."""
    if periods <= 0:
        return "N/A (Invalid period count)"
    if start_val is None or end_val is None or np.isnan(start_val) or np.isnan(end_val):
        return "N/A (Missing input)"
    if start_val <= 0 or end_val <= 0:
        return "N/A (Non-positive base/end)"
    return float((end_val / start_val) ** (1.0 / periods) - 1.0)


def compute_historical_analysis(ds: Project1Dataset) -> Dict[str, pd.DataFrame]:
    """Compute horizontal growth, CAGR, common-size statements, ratios, DuPont, and BS check."""
    inc = ds.income_stmt.copy()
    bs = ds.balance_sheet.copy()
    cf = ds.cash_flow.copy()

    is_years = list(inc.columns)  # FY2022..FY2026
    bs_years = list(bs.columns)   # FY2022..FY2026
    cf_years = list(cf.columns)   # FY2023..FY2026

    # 1. Common-size Income Statement (% of Revenue from Operations)
    common_is = inc.div(inc.loc["revenue_from_operations"], axis=1) * 100.0

    # 2. Common-size Balance Sheet (% of Total Assets)
    common_bs = bs.div(bs.loc["total_assets"], axis=1) * 100.0

    # 3. Horizontal YoY growth (IS) & 4-yr CAGR (FY22->FY26)
    yoy_is = pd.DataFrame(index=inc.index, columns=is_years[1:], dtype=float)
    for i in range(1, len(is_years)):
        prev_c, curr_c = is_years[i - 1], is_years[i]
        for row in inc.index:
            v0, v1 = inc.loc[row, prev_c], inc.loc[row, curr_c]
            yoy_is.loc[row, curr_c] = (v1 / v0 - 1.0) if v0 > 0 else np.nan

    cagr_summary = {}
    for row in ["revenue_from_operations", "ebit", "pbt", "pat_total"]:
        v0 = inc.loc[row, is_years[0]]
        v1 = inc.loc[row, is_years[-1]]
        cagr_summary[row] = {
            "start_fy22": float(v0),
            "end_fy26": float(v1),
            "abs_change": float(v1 - v0),
            "cagr_4yr": compute_cagr(v0, v1, len(is_years) - 1),
        }
    cagr_df = pd.DataFrame(cagr_summary).T

    # 4. Balance-Sheet Integrity & Cash Tie Checks
    bs_checks = pd.DataFrame(index=["bs_imbalance_inr_cr", "bs_balanced", "bs_cash_vs_cfs_diff"], columns=bs_years)
    for yr in bs_years:
        imbalance = bs.loc["total_assets", yr] - bs.loc["total_liabilities", yr] - bs.loc["total_equity", yr]
        bs_checks.loc["bs_imbalance_inr_cr", yr] = round(float(imbalance), 4)
        bs_checks.loc["bs_balanced", yr] = bool(abs(imbalance) <= 0.01)
        if yr in cf_years:
            diff_cash = bs.loc["cash_and_cash_equivalents", yr] - cf.loc["ending_cash", yr]
            bs_checks.loc["bs_cash_vs_cfs_diff", yr] = round(float(diff_cash), 4)
        else:
            bs_checks.loc["bs_cash_vs_cfs_diff", yr] = 0.0

    # 5. Financial Ratios, DuPont, ROIC, Working Capital & Cash Conversion (FY2023..FY2026)
    ratio_years = cf_years
    ratios = pd.DataFrame(index=[
        "EBITDA_Margin", "EBIT_Margin", "PBT_Margin", "Net_Margin", "Effective_Tax_Rate",
        "ROE", "ROA", "ROCE", "ROIC",
        "DuPont_Net_Margin", "DuPont_Asset_Turnover", "DuPont_Equity_Multiplier", "DuPont_ROE_Check",
        "Current_Ratio", "Quick_Ratio", "Cash_Ratio",
        "Debt_to_Equity", "Debt_to_EBITDA", "Interest_Coverage",
        "AR_Days", "AP_Days", "NWC_INR_Cr", "NWC_Pct_Revenue", "Asset_Turnover", "NWC_Turnover",
        "CFO_to_EBITDA", "CFO_to_PAT", "FCF_INR_Cr", "FCF_to_PAT",
    ], columns=ratio_years, dtype=float)

    for i, yr in enumerate(ratio_years):
        prev_yr = bs_years[bs_years.index(yr) - 1]
        rev = inc.loc["revenue_from_operations", yr]
        da = inc.loc["depreciation_and_amortisation", yr]
        ebit = inc.loc["ebit", yr]
        ebitda = ebit + da
        pbt = inc.loc["pbt", yr]
        tax = inc.loc["tax_expense", yr]
        pat = inc.loc["pat_total", yr]
        fin = inc.loc["finance_costs", yr]
        eff_tax = safe_div(tax, pbt) or 0.2517

        avg_eq = 0.5 * (bs.loc["total_equity", prev_yr] + bs.loc["total_equity", yr])
        avg_assets = 0.5 * (bs.loc["total_assets", prev_yr] + bs.loc["total_assets", yr])

        debt_curr = bs.loc["current_lease_and_debt", yr] + bs.loc["non_current_lease_and_debt", yr]
        debt_prev = bs.loc["current_lease_and_debt", prev_yr] + bs.loc["non_current_lease_and_debt", prev_yr]
        cap_emp_curr = debt_curr + bs.loc["total_equity", yr]
        cap_emp_prev = debt_prev + bs.loc["total_equity", prev_yr]
        avg_cap_emp = 0.5 * (cap_emp_prev + cap_emp_curr)

        cash_inv_curr = bs.loc["cash_and_cash_equivalents", yr] + bs.loc["current_investments_and_bank_deposits", yr]
        cash_inv_prev = bs.loc["cash_and_cash_equivalents", prev_yr] + bs.loc["current_investments_and_bank_deposits", prev_yr]
        ic_curr = cap_emp_curr - cash_inv_curr
        ic_prev = cap_emp_prev - cash_inv_prev
        avg_ic = 0.5 * (ic_prev + ic_curr)
        nopat = ebit * (1.0 - eff_tax)

        ca = bs.loc["total_current_assets", yr]
        cl = bs.loc["total_current_liabilities", yr]
        ar = bs.loc["trade_receivables", yr]
        ap = bs.loc["trade_payables", yr]
        cash_eq = bs.loc["cash_and_cash_equivalents", yr]
        nwc = (ca - cash_eq - bs.loc["current_investments_and_bank_deposits", yr]) - (cl - bs.loc["current_lease_and_debt", yr])

        cfo = cf.loc["operating_cash_flow", yr]
        capex = cf.loc["capex_ppe_and_intangibles", yr]
        fcf = cfo - capex

        ratios.loc["EBITDA_Margin", yr] = ebitda / rev
        ratios.loc["EBIT_Margin", yr] = ebit / rev
        ratios.loc["PBT_Margin", yr] = pbt / rev
        ratios.loc["Net_Margin", yr] = pat / rev
        ratios.loc["Effective_Tax_Rate", yr] = eff_tax

        ratios.loc["ROE", yr] = pat / avg_eq
        ratios.loc["ROA", yr] = pat / avg_assets
        ratios.loc["ROCE", yr] = ebit / avg_cap_emp
        ratios.loc["ROIC", yr] = nopat / avg_ic if avg_ic > 0 else np.nan

        dp_nm = pat / rev
        dp_at = rev / avg_assets
        dp_em = avg_assets / avg_eq
        ratios.loc["DuPont_Net_Margin", yr] = dp_nm
        ratios.loc["DuPont_Asset_Turnover", yr] = dp_at
        ratios.loc["DuPont_Equity_Multiplier", yr] = dp_em
        ratios.loc["DuPont_ROE_Check", yr] = dp_nm * dp_at * dp_em

        ratios.loc["Current_Ratio", yr] = ca / cl
        ratios.loc["Quick_Ratio", yr] = (ca - bs.loc["other_current_operating_assets", yr] * 0.5) / cl
        ratios.loc["Cash_Ratio", yr] = cash_inv_curr / cl

        ratios.loc["Debt_to_Equity", yr] = debt_curr / bs.loc["total_equity", yr]
        ratios.loc["Debt_to_EBITDA", yr] = debt_curr / ebitda
        ratios.loc["Interest_Coverage", yr] = ebit / fin

        ratios.loc["AR_Days", yr] = (ar / rev) * 365.0
        # Proxy direct cash cost of revenue for AP days: Employee + Equipment/SW + Other OpEx
        cash_opex = (
            inc.loc["employee_benefit_expenses", yr]
            + inc.loc["cost_of_equipment_and_software", yr]
            + inc.loc["other_operating_expenses", yr]
        )
        ratios.loc["AP_Days", yr] = (ap / cash_opex) * 365.0
        ratios.loc["NWC_INR_Cr", yr] = nwc
        ratios.loc["NWC_Pct_Revenue", yr] = nwc / rev
        ratios.loc["Asset_Turnover", yr] = rev / avg_assets
        ratios.loc["NWC_Turnover", yr] = rev / nwc if nwc > 0 else np.nan

        ratios.loc["CFO_to_EBITDA", yr] = cfo / ebitda
        ratios.loc["CFO_to_PAT", yr] = cfo / pat
        ratios.loc["FCF_INR_Cr", yr] = fcf
        ratios.loc["FCF_to_PAT", yr] = fcf / pat

    return {
        "common_size_is": common_is,
        "common_size_bs": common_bs,
        "yoy_growth_is": yoy_is,
        "cagr_summary": cagr_df,
        "bs_checks": bs_checks,
        "ratios": ratios,
    }
