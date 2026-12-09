"""Comparable Companies Analysis, Precedent Transactions, and Football Field Summary."""
from typing import Dict
import numpy as np
import pandas as pd

from .data_loader import Project1Dataset
from .dcf_valuation import DcfValuationResult


def compute_comps_table(ds: Project1Dataset) -> pd.DataFrame:
    """Build trading comps across TCS and 4 NSE IT services peers (all in INR crore)."""
    snap = ds.market_snapshot["tickers"]
    peers = ds.peers_fy26

    # Add TCS FY26 metrics into same comparable structure
    tcs_is = ds.income_stmt["FY2026"]
    tcs_bs = ds.balance_sheet["FY2026"]
    tcs_row = {
        "name": "Tata Consultancy Services",
        "revenue": float(tcs_is["revenue_from_operations"]),
        "ebit": float(tcs_is["ebit"]),
        "da": float(tcs_is["depreciation_and_amortisation"]),
        "ebitda": float(tcs_is["ebit"] + tcs_is["depreciation_and_amortisation"]),
        "pat": float(tcs_is["pat_total"]),
        "total_debt_incl_leases": float(tcs_bs["current_lease_and_debt"] + tcs_bs["non_current_lease_and_debt"]),
        "cash_and_current_inv": float(bs_cash := (tcs_bs["cash_and_cash_equivalents"] + tcs_bs["current_investments_and_bank_deposits"])),
        "total_equity": float(tcs_bs["total_equity"]),
    }

    records = []
    all_cos = {"TCS": tcs_row, **peers.to_dict(orient="index")}
    for code, data in all_cos.items():
        mcap_cr = float(snap[code]["marketCap"]) / 1e7
        price = float(snap[code]["currentPrice"])
        shares_cr = float(snap[code]["sharesOutstanding"]) / 1e7
        debt_cr = float(data["total_debt_incl_leases"])
        cash_cr = float(data["cash_and_current_inv"])
        ev_cr = mcap_cr + debt_cr - cash_cr
        rev = float(data["revenue"])
        ebitda = float(data["ebitda"])
        ebit = float(data["ebit"])
        pat = float(data["pat"])
        eq = float(data["total_equity"])
        ic = debt_cr + eq - cash_cr

        records.append({
            "Ticker": code,
            "Company": data["name"],
            "Price_INR": round(price, 2),
            "Shares_Cr": round(shares_cr, 2),
            "Market_Cap_Cr": round(mcap_cr, 1),
            "Total_Debt_Cr": round(debt_cr, 1),
            "Cash_and_Liquid_Cr": round(cash_cr, 1),
            "Enterprise_Value_Cr": round(ev_cr, 1),
            "FY26_Revenue_Cr": round(rev, 1),
            "FY26_EBITDA_Cr": round(ebitda, 1),
            "FY26_EBIT_Cr": round(ebit, 1),
            "FY26_PAT_Cr": round(pat, 1),
            "EBITDA_Margin": ebitda / rev,
            "EBIT_Margin": ebit / rev,
            "PAT_Margin": pat / rev,
            "ROE": pat / eq,
            "ROIC": (ebit * (1 - 0.2517)) / ic if ic > 0 else np.nan,
            "P_E": mcap_cr / pat,
            "EV_EBITDA": ev_cr / ebitda,
            "EV_EBIT": ev_cr / ebit,
            "EV_Revenue": ev_cr / rev,
        })

    return pd.DataFrame(records).set_index("Ticker")


def compute_football_field(
    ds: Project1Dataset,
    comps_df: pd.DataFrame,
    dcf_bear: DcfValuationResult,
    dcf_base: DcfValuationResult,
    dcf_bull: DcfValuationResult,
    sens_tables: Dict[str, pd.DataFrame],
    mc_summary: Dict[str, float],
) -> pd.DataFrame:
    """Compute valuation Football Field ranges (INR/share) across methodologies."""
    peers_only = comps_df.loc[["INFY", "HCLTECH", "WIPRO", "TECHM"]]
    tcs_rev = float(comps_df.loc["TCS", "FY26_Revenue_Cr"])
    tcs_ebitda = float(comps_df.loc["TCS", "FY26_EBITDA_Cr"])
    tcs_ebit = float(comps_df.loc["TCS", "FY26_EBIT_Cr"])
    tcs_pat = float(comps_df.loc["TCS", "FY26_PAT_Cr"])
    cash_liq = dcf_base.cash_and_liquid_inv
    debt = dcf_base.total_debt_incl_leases
    nci = dcf_base.minority_interest
    shares = dcf_base.diluted_shares_crore

    def ev_mult_to_px(mult: float, metric: float) -> float:
        return (mult * metric + cash_liq - debt - nci) / shares

    # 52-week price range from daily NSE prices
    px_1y = ds.daily_prices["TCS.NS"].dropna().last("365D") if hasattr(ds.daily_prices["TCS.NS"].dropna(), "last") else ds.daily_prices["TCS.NS"].dropna()
    end_dt = ds.daily_prices.index.max()
    px_52w = ds.daily_prices["TCS.NS"].loc[ds.daily_prices.index >= end_dt - pd.DateOffset(years=1)].dropna()

    # Precedent transactions (only verified deals with EV/EBITDA: Mindtree 15.0x, iGATE 16.15x)
    prec_valid = ds.precedents[ds.precedents["ev_ebitda"] != "NOT FOUND"]["ev_ebitda"].astype(float)

    rows = [
        {
            "Methodology": "52-Week Trading Range (NSE)",
            "Low": round(float(px_52w.min()), 2),
            "Mid": round(float(px_52w.median()), 2),
            "High": round(float(px_52w.max()), 2),
        },
        {
            "Methodology": "Peer Comps: P/E (25th-75th Pct)",
            "Low": round(float(peers_only["P_E"].quantile(0.25) * tcs_pat / shares), 2),
            "Mid": round(float(peers_only["P_E"].median() * tcs_pat / shares), 2),
            "High": round(float(peers_only["P_E"].quantile(0.75) * tcs_pat / shares), 2),
        },
        {
            "Methodology": "Peer Comps: EV/EBITDA (25th-75th Pct)",
            "Low": round(ev_mult_to_px(float(peers_only["EV_EBITDA"].quantile(0.25)), tcs_ebitda), 2),
            "Mid": round(ev_mult_to_px(float(peers_only["EV_EBITDA"].median()), tcs_ebitda), 2),
            "High": round(ev_mult_to_px(float(peers_only["EV_EBITDA"].quantile(0.75)), tcs_ebitda), 2),
        },
        {
            "Methodology": "Peer Comps: EV/EBIT (25th-75th Pct)",
            "Low": round(ev_mult_to_px(float(peers_only["EV_EBIT"].quantile(0.25)), tcs_ebit), 2),
            "Mid": round(ev_mult_to_px(float(peers_only["EV_EBIT"].median()), tcs_ebit), 2),
            "High": round(ev_mult_to_px(float(peers_only["EV_EBIT"].quantile(0.75)), tcs_ebit), 2),
        },
        {
            "Methodology": "DCF: Scenarios (Bear / Base / Bull, GGM)",
            "Low": round(dcf_bear.intrinsic_price_gordon, 2),
            "Mid": round(dcf_base.intrinsic_price_gordon, 2),
            "High": round(dcf_bull.intrinsic_price_gordon, 2),
        },
        {
            "Methodology": "DCF: WACC vs Terminal Growth Sensitivity",
            "Low": round(float(sens_tables["wacc_vs_g"].min().min()), 2),
            "Mid": round(dcf_base.intrinsic_price_gordon, 2),
            "High": round(float(sens_tables["wacc_vs_g"].max().max()), 2),
        },
        {
            "Methodology": "DCF: Monte Carlo (P10 / P50 / P90)",
            "Low": round(mc_summary["p10"], 2),
            "Mid": round(mc_summary["p50_median"], 2),
            "High": round(mc_summary["p90"], 2),
        },
    ]

    if len(prec_valid) >= 2:
        rows.append({
            "Methodology": "Precedent M&A: EV/EBITDA (Mindtree & iGATE)*",
            "Low": round(ev_mult_to_px(float(prec_valid.min()), tcs_ebitda), 2),
            "Mid": round(ev_mult_to_px(float(prec_valid.median()), tcs_ebitda), 2),
            "High": round(ev_mult_to_px(float(prec_valid.max()), tcs_ebitda), 2),
        })

    return pd.DataFrame(rows)
