"""Integrated 5-Year Three-Statement Financial Model (FY27E-FY31E) for TCS."""
from dataclasses import dataclass
from typing import Dict, List
import numpy as np
import pandas as pd

from .data_loader import Project1Dataset

FORECAST_YEARS: List[str] = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

# Explicit scenario assumptions (Bear / Base / Bull) anchored to TCS historical FY23-FY26 trends
SCENARIO_ASSUMPTIONS: Dict[str, Dict[str, List[float] | float]] = {
    "Bear": {
        "rev_growth": [0.025, 0.030, 0.035, 0.035, 0.035],
        "cash_cor_pct": [0.568, 0.568, 0.566, 0.566, 0.565],
        "cash_sga_pct": [0.138, 0.138, 0.137, 0.137, 0.136],
        "ar_days": [96.0, 96.0, 95.0, 95.0, 95.0],
        "other_ca_pct": [0.079, 0.079, 0.079, 0.079, 0.079],
        "ap_days": [15.0, 15.0, 15.0, 15.0, 15.0],
        "other_cl_pct": [0.192, 0.192, 0.192, 0.192, 0.192],
        "capex_pct_rev": [0.017, 0.017, 0.016, 0.016, 0.016],
        "terminal_growth": 0.040,
        "exit_ev_ebitda": 11.5,
        "dividend_payout": 0.80,
    },
    "Base": {
        "rev_growth": [0.055, 0.065, 0.070, 0.065, 0.060],
        "cash_cor_pct": [0.556, 0.553, 0.550, 0.548, 0.546],
        "cash_sga_pct": [0.130, 0.129, 0.128, 0.127, 0.126],
        "ar_days": [92.0, 90.0, 89.0, 88.0, 88.0],
        "other_ca_pct": [0.079, 0.078, 0.078, 0.078, 0.078],
        "ap_days": [15.5, 16.0, 16.0, 16.0, 16.0],
        "other_cl_pct": [0.192, 0.192, 0.192, 0.192, 0.192],
        "capex_pct_rev": [0.016, 0.016, 0.015, 0.015, 0.015],
        "terminal_growth": 0.050,
        "exit_ev_ebitda": 13.0,
        "dividend_payout": 0.80,
    },
    "Bull": {
        "rev_growth": [0.080, 0.090, 0.095, 0.085, 0.080],
        "cash_cor_pct": [0.546, 0.542, 0.538, 0.535, 0.533],
        "cash_sga_pct": [0.125, 0.124, 0.123, 0.122, 0.121],
        "ar_days": [88.0, 86.0, 85.0, 84.0, 84.0],
        "other_ca_pct": [0.078, 0.077, 0.077, 0.077, 0.077],
        "ap_days": [16.5, 17.0, 17.0, 17.0, 17.0],
        "other_cl_pct": [0.192, 0.192, 0.192, 0.192, 0.192],
        "capex_pct_rev": [0.015, 0.015, 0.015, 0.014, 0.014],
        "terminal_growth": 0.055,
        "exit_ev_ebitda": 14.5,
        "dividend_payout": 0.80,
    },
}


@dataclass
class ThreeStatementOutput:
    scenario: str
    income_statement: pd.DataFrame
    balance_sheet: pd.DataFrame
    cash_flow_statement: pd.DataFrame
    working_capital_schedule: pd.DataFrame
    ppe_and_depreciation_schedule: pd.DataFrame
    depreciation_waterfall: pd.DataFrame
    debt_and_interest_schedule: pd.DataFrame
    cash_buffer_schedule: pd.DataFrame
    model_checks: pd.DataFrame
    fcff_schedule: pd.DataFrame


def run_three_statement_model(
    ds: Project1Dataset,
    scenario: str = "Base",
    min_cash_buffer_months: float = 1.0,
    tax_rate: float = 0.2517,
    cash_yield: float = 0.065,
    debt_rate: float = 0.0820,
    existing_ppe_life_yrs: float = 5.0,
    new_capex_life_yrs: float = 6.0,
    custom_overrides: Dict[str, List[float] | float] | None = None,
    bs_tolerance_cr: float = 0.01,
) -> ThreeStatementOutput:
    """Build fully linked 5-year 3-statement forecast with zero balancing plugs."""
    if scenario not in SCENARIO_ASSUMPTIONS:
        raise ValueError(f"Invalid scenario '{scenario}'; expected Bear, Base, or Bull.")
    if min_cash_buffer_months < 0:
        raise ValueError("min_cash_buffer_months cannot be negative.")

    cfg = {k: (list(v) if isinstance(v, list) else v) for k, v in SCENARIO_ASSUMPTIONS[scenario].items()}
    if custom_overrides:
        for k, v in custom_overrides.items():
            cfg[k] = list(v) if isinstance(v, list) else v

    bs_hist = ds.balance_sheet["FY2026"]
    is_hist = ds.income_stmt["FY2026"]

    # Base FY2026 closing balances (INR crore)
    prev_rev = float(is_hist["revenue_from_operations"])
    prev_cash = float(bs_hist["cash_and_cash_equivalents"])
    prev_liq_inv = float(bs_hist["current_investments_and_bank_deposits"])
    prev_ar = float(bs_hist["trade_receivables"])
    prev_other_ca = float(bs_hist["other_current_operating_assets"])
    prev_ppe = float(bs_hist["net_ppe_and_rou"])
    goodwill_intang = float(bs_hist["goodwill_and_intangibles"])
    other_nca = float(bs_hist["other_non_current_assets"])
    prev_ap = float(bs_hist["trade_payables"])
    prev_other_cl = float(bs_hist["other_current_liabilities"])
    prev_debt = float(bs_hist["current_lease_and_debt"] + bs_hist["non_current_lease_and_debt"])
    other_ncl = float(bs_hist["other_non_current_liabilities"])
    prev_equity = float(bs_hist["total_equity"])
    prev_nwc = (prev_ar + prev_other_ca) - (prev_ap + prev_other_cl)

    # Depreciation Waterfall matrix (5 forecast cohorts x 5 forecast years)
    waterfall = pd.DataFrame(0.0, index=FORECAST_YEARS, columns=FORECAST_YEARS)
    capex_list = []

    is_cols, bs_cols, cf_cols, wc_cols, ppe_cols, debt_cols, buf_cols, fcff_cols, chk_cols = (
        {}, {}, {}, {}, {}, {}, {}, {}, {}
    )

    rem_existing_ppe = prev_ppe
    annual_existing_depr = prev_ppe / existing_ppe_life_yrs

    for idx, yr in enumerate(FORECAST_YEARS):
        g = float(cfg["rev_growth"][idx])
        rev = prev_rev * (1.0 + g)

        # Cash Operating Expenses = Cash Cost of Revenue + Cash SG&A & Other Recurring Cash OpEx (excl. D&A)
        cash_cor = rev * float(cfg["cash_cor_pct"][idx])
        cash_sga = rev * float(cfg["cash_sga_pct"][idx])
        cash_opex = cash_cor + cash_sga
        ebitda = rev - cash_opex

        # CapEx & Depreciation Waterfall (50% first-year convention on new CapEx)
        capex = rev * float(cfg["capex_pct_rev"][idx])
        capex_list.append(capex)
        existing_depr = min(rem_existing_ppe, annual_existing_depr)
        rem_existing_ppe -= existing_depr

        # New CapEx cohort annual straight-line depreciation
        for j in range(idx, len(FORECAST_YEARS)):
            yr_j = FORECAST_YEARS[j]
            first_yr_factor = 0.5 if j == idx else 1.0
            waterfall.loc[yr, yr_j] = (capex / new_capex_life_yrs) * first_yr_factor

        new_asset_depr = float(waterfall[yr].sum())
        total_depr = existing_depr + new_asset_depr
        ending_ppe = prev_ppe + capex - total_depr

        ebit = ebitda - total_depr

        # Debt & Lease Schedule (modest 3% lease growth with scale, explicit additions)
        net_debt_add = prev_debt * 0.03
        ending_debt = prev_debt + net_debt_add
        curr_debt = round(ending_debt * 0.162, 4)
        non_curr_debt = ending_debt - curr_debt

        # Non-circular beginning-balance interest income & interest expense
        interest_income = (prev_cash + prev_liq_inv) * cash_yield
        finance_cost = prev_debt * debt_rate

        pbt = ebit + interest_income - finance_cost
        tax_exp = max(0.0, pbt * tax_rate)
        pat = pbt - tax_exp

        payout = float(cfg["dividend_payout"])
        dividends = max(0.0, pat * payout)
        ending_equity = prev_equity + pat - dividends

        # Working Capital Schedule (Days-based AR/AP + % Rev Other CA/CL; zero cash/debt)
        ar = rev * (float(cfg["ar_days"][idx]) / 365.0)
        other_ca = rev * float(cfg["other_ca_pct"][idx])
        ap = cash_opex * (float(cfg["ap_days"][idx]) / 365.0)
        other_cl = rev * float(cfg["other_cl_pct"][idx])
        nwc = (ar + other_ca) - (ap + other_cl)
        delta_nwc = nwc - prev_nwc

        # Cash Flow Statement (Strictly drives Balance Sheet Ending Cash)
        cfo = pat + total_depr - delta_nwc
        cfi = -capex
        cff = net_debt_add - dividends
        net_cash_change = cfo + cfi + cff
        ending_cash = prev_cash + net_cash_change

        # Minimum Operating Cash Buffer (Annual forecast period -> Cash OpEx / 12 * Buffer Months)
        min_buffer = (cash_opex / 12.0) * min_cash_buffer_months
        buffer_shortfall = max(0.0, min_buffer - ending_cash)
        buffer_flag = "YES" if ending_cash < min_buffer else "NO"
        neg_cash_flag = "YES" if ending_cash < 0.0 else "NO"

        # Balance Sheet Totals (Zero balancing plugs)
        total_ca = ending_cash + prev_liq_inv + ar + other_ca
        total_nca = ending_ppe + goodwill_intang + other_nca
        total_assets = total_ca + total_nca

        total_cl = ap + curr_debt + other_cl
        total_ncl = non_curr_debt + other_ncl
        total_liabilities = total_cl + total_ncl
        bs_imbalance = total_assets - total_liabilities - ending_equity
        bs_balanced_flag = "YES" if abs(bs_imbalance) <= bs_tolerance_cr else "NO"

        # Operating FCFF = EBIT*(1-t) + D&A - CapEx - dNWC
        nopat = ebit * (1.0 - tax_rate)
        fcff = nopat + total_depr - capex - delta_nwc

        is_cols[yr] = {
            "Revenue_from_Operations": rev,
            "Cash_Cost_of_Revenue": cash_cor,
            "Cash_SGA_and_Other_OpEx": cash_sga,
            "Total_Cash_Operating_Expenses": cash_opex,
            "EBITDA": ebitda,
            "Depreciation_and_Amortisation": total_depr,
            "EBIT": ebit,
            "Interest_Income": interest_income,
            "Finance_Costs": finance_cost,
            "PBT": pbt,
            "Tax_Expense": tax_exp,
            "PAT": pat,
            "Dividends_Paid": dividends,
            "Retained_Earnings_Addition": pat - dividends,
        }
        wc_cols[yr] = {
            "Trade_Receivables": ar,
            "Other_Current_Operating_Assets": other_ca,
            "Trade_Payables": ap,
            "Other_Current_Liabilities": other_cl,
            "Net_Working_Capital": nwc,
            "Change_in_NWC": delta_nwc,
        }
        ppe_cols[yr] = {
            "Beginning_Net_PPE_RoU": prev_ppe,
            "CapEx": capex,
            "Existing_Asset_Depreciation": existing_depr,
            "New_CapEx_Waterfall_Depreciation": new_asset_depr,
            "Total_Depreciation": total_depr,
            "Ending_Net_PPE_RoU": ending_ppe,
        }
        debt_cols[yr] = {
            "Beginning_Total_Debt_and_Leases": prev_debt,
            "Net_Additions": net_debt_add,
            "Ending_Total_Debt_and_Leases": ending_debt,
            "Current_Lease_and_Debt": curr_debt,
            "Non_Current_Lease_and_Debt": non_curr_debt,
            "Finance_Cost": finance_cost,
        }
        cf_cols[yr] = {
            "PAT": pat,
            "Plus_Depreciation_and_Amortisation": total_depr,
            "Less_Change_in_NWC": -delta_nwc,
            "Cash_Flow_from_Operations_CFO": cfo,
            "Less_CapEx": -capex,
            "Cash_Flow_from_Investing_CFI": cfi,
            "Net_Debt_Additions": net_debt_add,
            "Less_Dividends_Paid": -dividends,
            "Cash_Flow_from_Financing_CFF": cff,
            "Net_Change_in_Cash": net_cash_change,
            "Beginning_Cash": prev_cash,
            "Ending_Cash": ending_cash,
        }
        bs_cols[yr] = {
            "Cash_and_Cash_Equivalents": ending_cash,
            "Current_Investments_and_Bank_Deposits": prev_liq_inv,
            "Trade_Receivables": ar,
            "Other_Current_Operating_Assets": other_ca,
            "Total_Current_Assets": total_ca,
            "Net_PPE_and_RoU": ending_ppe,
            "Goodwill_and_Intangibles": goodwill_intang,
            "Other_Non_Current_Assets": other_nca,
            "Total_Non_Current_Assets": total_nca,
            "Total_Assets": total_assets,
            "Trade_Payables": ap,
            "Current_Lease_and_Debt": curr_debt,
            "Other_Current_Liabilities": other_cl,
            "Total_Current_Liabilities": total_cl,
            "Non_Current_Lease_and_Debt": non_curr_debt,
            "Other_Non_Current_Liabilities": other_ncl,
            "Total_Non_Current_Liabilities": total_ncl,
            "Total_Liabilities": total_liabilities,
            "Total_Equity": ending_equity,
            "Total_Liabilities_and_Equity": total_liabilities + ending_equity,
        }
        buf_cols[yr] = {
            "Cash_Cost_of_Revenue": cash_cor,
            "Cash_SGA_and_Other_OpEx": cash_sga,
            "Total_Cash_OpEx_excl_DA": cash_opex,
            "Min_Cash_Buffer_Months": min_cash_buffer_months,
            "Minimum_Operating_Cash_Buffer": min_buffer,
            "CFS_Ending_Cash": ending_cash,
            "Buffer_Shortfall_INR_Cr": buffer_shortfall,
            "Buffer_Shortfall_Flag": buffer_flag,
            "Negative_Cash_Flag": neg_cash_flag,
        }
        fcff_cols[yr] = {
            "EBIT": ebit,
            "Less_Cash_Taxes_on_EBIT": ebit * tax_rate,
            "NOPAT": nopat,
            "Plus_DA": total_depr,
            "Less_CapEx": capex,
            "Less_Change_in_NWC": delta_nwc,
            "FCFF": fcff,
            "EBITDA": ebitda,
        }
        chk_cols[yr] = {
            "BS_Check_Assets_Minus_L_Minus_E": round(bs_imbalance, 6),
            "BS_Balanced": bs_balanced_flag,
            "Cash_Ties_To_CFS": "YES" if abs(ending_cash - cfo - cfi - cff - prev_cash) <= bs_tolerance_cr else "NO",
            "Buffer_Shortfall_Flag": buffer_flag,
            "Negative_Cash_Flag": neg_cash_flag,
        }

        # Roll forward balances
        prev_rev = rev
        prev_cash = ending_cash
        prev_ar, prev_other_ca, prev_ap, prev_other_cl = ar, other_ca, ap, other_cl
        prev_nwc = nwc
        prev_ppe = ending_ppe
        prev_debt = ending_debt
        prev_equity = ending_equity

    return ThreeStatementOutput(
        scenario=scenario,
        income_statement=pd.DataFrame(is_cols),
        balance_sheet=pd.DataFrame(bs_cols),
        cash_flow_statement=pd.DataFrame(cf_cols),
        working_capital_schedule=pd.DataFrame(wc_cols),
        ppe_and_depreciation_schedule=pd.DataFrame(ppe_cols),
        depreciation_waterfall=waterfall,
        debt_and_interest_schedule=pd.DataFrame(debt_cols),
        cash_buffer_schedule=pd.DataFrame(buf_cols),
        model_checks=pd.DataFrame(chk_cols),
        fcff_schedule=pd.DataFrame(fcff_cols),
    )
