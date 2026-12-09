"""Data loading and validation utilities for Project 1 (TCS Equity Research & DCF)."""
from dataclasses import dataclass
import json
from pathlib import Path
from typing import Any, Dict, Tuple
import pandas as pd

BASE_DIR = Path(__file__).resolve().parents[1]
RAW_DIR = BASE_DIR / "data" / "raw"
PROCESSED_DIR = BASE_DIR / "data" / "processed"


@dataclass(frozen=True)
class Project1Dataset:
    raw_meta: Dict[str, Any]
    market_snapshot: Dict[str, Any]
    income_stmt: pd.DataFrame
    balance_sheet: pd.DataFrame
    cash_flow: pd.DataFrame
    segment_revenue: pd.DataFrame
    geographic_mix: Dict[str, float]
    shares_crore: pd.Series
    wacc_benchmarks: Dict[str, float]
    peers_fy26: pd.DataFrame
    precedents: pd.DataFrame
    daily_prices: pd.DataFrame


def load_project1_data(raw_dir: Path = RAW_DIR) -> Project1Dataset:
    """Load verified TCS historical statements, market snapshot, peer data, and price series."""
    hist_path = raw_dir / "tcs_verified_historical_and_segments.json"
    snap_path = raw_dir / "market_snapshot_meta.json"
    px_path = raw_dir / "nse_daily_adj_close_6y.csv"

    with open(hist_path, "r", encoding="utf-8") as f:
        hist = json.load(f)
    with open(snap_path, "r", encoding="utf-8") as f:
        snap = json.load(f)

    daily_prices = pd.read_csv(px_path, index_col=0, parse_dates=True).sort_index()

    inc = pd.DataFrame(hist["historical_income_statement"])
    bs = pd.DataFrame(hist["historical_balance_sheet"])
    cf = pd.DataFrame(hist["historical_cash_flow"])
    seg = pd.DataFrame(hist["segment_revenue_inr_cr"])
    shares = pd.Series(hist["shares_crore"], dtype=float)
    peers = pd.DataFrame(hist["peers_fy26_inr_cr"]).T
    precedents = pd.DataFrame(hist["precedent_transactions"])

    # Validate zero missing numeric values in core TCS historical statements
    for name, df in [("income_stmt", inc), ("balance_sheet", bs), ("cash_flow", cf)]:
        if df.isna().any().any():
            raise ValueError(f"Unexpected NaN found in core TCS {name}")

    return Project1Dataset(
        raw_meta=hist["metadata"],
        market_snapshot=snap,
        income_stmt=inc,
        balance_sheet=bs,
        cash_flow=cf,
        segment_revenue=seg,
        geographic_mix=hist["geographic_mix_pct_fy26"],
        shares_crore=shares,
        wacc_benchmarks=hist["wacc_market_benchmarks"],
        peers_fy26=peers,
        precedents=precedents,
        daily_prices=daily_prices,
    )
