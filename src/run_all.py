"""End-to-end orchestration runner for Project 1: TCS Equity Research & DCF Valuation."""
import json
from pathlib import Path

from .charts import generate_all_charts
from .comps_and_precedents import compute_comps_table, compute_football_field
from .cost_of_capital import compute_wacc
from .data_loader import load_project1_data
from .dcf_valuation import (
    build_sensitivity_tables,
    compute_operating_dcf,
    compute_reverse_dcf,
    compute_tornado_analysis,
    compute_transaction_dcf,
    run_correlated_monte_carlo,
)
from .excel_builder import build_project1_workbook
from .excel_validator import run_three_layer_validation
from .financial_analysis import compute_historical_analysis
from .report_pdf import build_project1_pdf_report
from .three_statement_model import run_three_statement_model

BASE_DIR = Path(__file__).resolve().parents[1]
OUTPUT_DIR = BASE_DIR / "outputs"
PROCESSED_DIR = BASE_DIR / "data" / "processed"


def run_pipeline() -> dict:
    """Execute complete TCS model pipeline, generate deliverables, and validate Excel."""
    print("[1/7] Loading dataset & computing WACC/scenarios...", flush=True)
    ds = load_project1_data()
    hist_res = compute_historical_analysis(ds)
    wacc_res = compute_wacc(ds)

    model_bear = run_three_statement_model(ds, scenario="Bear")
    model_base = run_three_statement_model(ds, scenario="Base")
    model_bull = run_three_statement_model(ds, scenario="Bull")

    dcf_bear = compute_operating_dcf(ds, model_bear, wacc=wacc_res.wacc)
    dcf_base = compute_operating_dcf(ds, model_base, wacc=wacc_res.wacc)
    dcf_bull = compute_operating_dcf(ds, model_bull, wacc=wacc_res.wacc)

    print("[2/7] Running sensitivities, Reverse DCF, Tornado, Monte Carlo, Tx DCF...", flush=True)
    sens_tables = build_sensitivity_tables(ds, wacc_res.wacc)
    rev_dcf = compute_reverse_dcf(ds, wacc_res.wacc)
    tornado_df = compute_tornado_analysis(ds, wacc_res.wacc)
    mc_out = run_correlated_monte_carlo(ds, wacc_res.wacc, n_valid_draws=10000, seed=42)
    tx_dcf = compute_transaction_dcf(ds, model_base, wacc_res.wacc)

    comps_df = compute_comps_table(ds)
    football_df = compute_football_field(ds, comps_df, dcf_bear, dcf_base, dcf_bull, sens_tables, mc_out["summary"])

    mkt_px = float(ds.market_snapshot["tickers"]["TCS"]["currentPrice"])
    charts_dir = OUTPUT_DIR / "charts"
    print("[3/7] Generating charts...", flush=True)
    chart_paths = generate_all_charts(
        charts_dir,
        ds,
        hist_res["ratios"],
        football_df,
        sens_tables["wacc_vs_g"],
        tornado_df,
        mc_out,
        mkt_px,
    )

    print("[4/7] Building Excel workbook...", flush=True)
    xlsx_path = OUTPUT_DIR / "TCS_Equity_Research_DCF_Model.xlsx"
    parity_targets = build_project1_workbook(
        xlsx_path,
        ds,
        wacc_res,
        dcf_bear,
        dcf_base,
        dcf_bull,
        sens_tables,
        comps_df,
        football_df,
        tx_dcf,
        mc_out,
        rev_dcf,
        base_model=model_base,
    )

    print("[5/7] Running 3-layer Excel validation...", flush=True)
    val_report = run_three_layer_validation(xlsx_path, parity_targets=parity_targets)

    print("[6/7] Building PDF report...", flush=True)
    pdf_path = OUTPUT_DIR / "TCS_Equity_Research_DCF_Report.pdf"
    build_project1_pdf_report(
        pdf_path,
        ds,
        hist_res,
        wacc_res,
        model_base,
        dcf_bear,
        dcf_base,
        dcf_bull,
        comps_df,
        football_df,
        tx_dcf,
        mc_out,
        rev_dcf,
        chart_paths,
    )

    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    sp = mc_out["realised_spearman_corr"]
    summary = {
        "as_of_date": ds.market_snapshot.get("as_of_date", "2026-12-08"),
        "market_price": mkt_px,
        "wacc": wacc_res.wacc,
        "cost_of_equity": wacc_res.cost_of_equity,
        "selected_beta": wacc_res.selected_beta_for_capm,
        "relevered_beta": wacc_res.tcs_relevered_beta,
        "base_intrinsic_gordon": dcf_base.intrinsic_price_gordon,
        "base_intrinsic_exit_mult": dcf_base.intrinsic_price_exit_mult,
        "base_intrinsic_blended": dcf_base.intrinsic_price_blended,
        "bear_intrinsic_gordon": dcf_bear.intrinsic_price_gordon,
        "bull_intrinsic_gordon": dcf_bull.intrinsic_price_gordon,
        "base_tv_pct_of_ev_gordon": dcf_base.tv_pct_of_ev_gordon,
        "reverse_dcf_implied_cagr": rev_dcf["implied_5yr_revenue_cagr"],
        "monte_carlo": mc_out["summary"],
        "monte_carlo_realised_spearman": {
            "rev_growth_vs_ebit_margin": float(sp.loc["rev_growth_shift", "ebit_margin_shift"]),
            "wacc_vs_terminal_g": float(sp.loc["wacc", "terminal_g"]),
        },
        "monte_carlo_rejection_rate_pct": mc_out["rejection_rate_pct"],
        "tx_dcf": {
            "stub_year_fraction": tx_dcf["stub_year_fraction"],
            "intrinsic_ev_xnpv": tx_dcf["intrinsic_ev_xnpv"],
            "intrinsic_price_xnpv": tx_dcf["intrinsic_price_per_share"],
            "implied_xirr": tx_dcf["implied_xirr"],
        },
        "excel_validation": val_report.to_dict(),
        "charts": {k: str(v) for k, v in chart_paths.items()},
        "excel_path": str(xlsx_path),
        "pdf_path": str(pdf_path),
    }
    (PROCESSED_DIR / "project1_summary_outputs.json").write_text(json.dumps(summary, indent=2), encoding="utf-8")
    return summary


if __name__ == "__main__":
    res = run_pipeline()
    print("PROJECT 1 PIPELINE COMPLETE", flush=True)
    print("Layer 1:", res["excel_validation"]["layer1_status"], "formulas:", res["excel_validation"]["formula_cells_count"], flush=True)
    print("Layer 2 COM:", res["excel_validation"]["layer2_com_status"], flush=True)
    print("Layer 3 Parity:", res["excel_validation"]["layer3_parity_status"], flush=True)
