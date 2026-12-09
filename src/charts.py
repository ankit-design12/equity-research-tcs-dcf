"""Publication-grade Matplotlib visualizations for Project 1 (TCS Equity Research & DCF)."""
from pathlib import Path
from typing import Dict
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

from .data_loader import Project1Dataset

NAVY = "#1B365D"
SLATE = "#4A6572"
TEAL = "#2E8B57"
AMBER = "#D97706"
CRIMSON = "#B91C1C"
LIGHT_BG = "#F8FAFC"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.size": 9.5,
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
})


def generate_all_charts(
    out_dir: Path,
    ds: Project1Dataset,
    hist_ratios: pd.DataFrame,
    football_df: pd.DataFrame,
    wacc_vs_g: pd.DataFrame,
    tornado_df: pd.DataFrame,
    mc_out: Dict[str, object],
    current_price: float,
) -> Dict[str, Path]:
    """Generate and save all 6 charts for the PDF report and README."""
    out_dir.mkdir(parents=True, exist_ok=True)
    paths: Dict[str, Path] = {}

    # 1. Historical Revenue & Margins (FY22-FY26)
    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    yrs = list(ds.income_stmt.columns)
    revs = [float(ds.income_stmt.loc["revenue_from_operations", y]) / 1000.0 for y in yrs]  # INR '000 Cr
    ebit_m = [float(ds.income_stmt.loc["ebit", y]) / float(ds.income_stmt.loc["revenue_from_operations", y]) * 100 for y in yrs]
    pat_m = [float(ds.income_stmt.loc["pat_total", y]) / float(ds.income_stmt.loc["revenue_from_operations", y]) * 100 for y in yrs]

    bars = ax1.bar(yrs, revs, width=0.52, color=NAVY, alpha=0.88, label="Revenue (INR '000 Cr)")
    ax1.set_ylabel("Revenue (INR '000 Crore)", color=NAVY, fontweight="bold")
    ax1.set_ylim(0, max(revs) * 1.25)
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, v + 4, f"{v:,.1f}k", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)

    ax2 = ax1.twinx()
    ax2.plot(yrs, ebit_m, marker="o", lw=2.2, color=TEAL, label="EBIT Margin (%)")
    ax2.plot(yrs, pat_m, marker="s", lw=2.0, color=AMBER, label="PAT Margin (%)")
    ax2.set_ylabel("Margin (%)", color=SLATE, fontweight="bold")
    ax2.set_ylim(10, 32)
    for x, yv in zip(yrs, ebit_m):
        ax2.annotate(f"{yv:.1f}%", (x, yv), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8, color=TEAL, fontweight="bold")
    for x, yv in zip(yrs, pat_m):
        ax2.annotate(f"{yv:.1f}%", (x, yv), textcoords="offset points", xytext=(0, -13), ha="center", fontsize=8, color=AMBER, fontweight="bold")

    ax1.set_title("TCS Consolidated Revenue & Profitability Margins (FY2022–FY2026)", fontweight="bold", pad=12)
    ax1.grid(axis="y", linestyle="--", alpha=0.35)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8)
    fig.tight_layout()
    p1 = out_dir / "historical_revenue_margins.png"
    fig.savefig(p1, dpi=220)
    plt.close(fig)
    paths["historical_revenue_margins"] = p1

    # 2. Segment Revenue & Geographic Mix (FY26)
    fig, (ax_l, ax_r) = plt.subplots(1, 2, figsize=(9.2, 4.2))
    seg26 = ds.segment_revenue["FY2026"].sort_values()
    ax_l.barh(seg26.index, seg26.values / 1000.0, color=NAVY, alpha=0.88)
    ax_l.set_xlabel("FY2026 Revenue (INR '000 Crore)")
    ax_l.set_title("FY2026 Revenue by Industry Vertical", fontweight="bold")
    for i, val in enumerate(seg26.values):
        ax_l.text(val / 1000.0 + 1.5, i, f"₹{val:,.0f} Cr", va="center", fontsize=8)
    ax_l.set_xlim(0, max(seg26.values / 1000.0) * 1.28)
    ax_l.grid(axis="x", linestyle="--", alpha=0.35)

    geo_k = list(ds.geographic_mix.keys())
    geo_v = list(ds.geographic_mix.values())
    colors_g = [NAVY, "#2B5B84", "#5A8BB0", TEAL]
    ax_r.barh(geo_k[::-1], geo_v[::-1], color=colors_g[::-1], alpha=0.9)
    ax_r.set_xlabel("Share of FY2026 Revenue (%)")
    ax_r.set_title("FY2026 Geographic Revenue Mix (%)", fontweight="bold")
    for i, val in enumerate(geo_v[::-1]):
        ax_r.text(val + 0.8, i, f"{val:.1f}%", va="center", fontsize=8.5, fontweight="bold")
    ax_r.set_xlim(0, 60)
    ax_r.grid(axis="x", linestyle="--", alpha=0.35)
    fig.tight_layout()
    p2 = out_dir / "segment_and_geo_mix.png"
    fig.savefig(p2, dpi=220)
    plt.close(fig)
    paths["segment_and_geo_mix"] = p2

    # 3. Football Field Valuation Chart
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ff = football_df.iloc[::-1].reset_index(drop=True)
    y_pos = np.arange(len(ff))
    for i, row in ff.iterrows():
        ax.barh(i, row["High"] - row["Low"], left=row["Low"], height=0.48, color="#93C5FD", edgecolor=NAVY, linewidth=1.0)
        ax.plot(row["Mid"], i, marker="D", color=NAVY, markersize=6)
        ax.text(row["Low"] - 25, i, f"₹{row['Low']:,.0f}", va="center", ha="right", fontsize=8, color=SLATE)
        ax.text(row["High"] + 25, i, f"₹{row['High']:,.0f}", va="center", ha="left", fontsize=8, color=SLATE)

    ax.axvline(current_price, color=CRIMSON, linestyle="--", linewidth=1.8, label=f"Current Price (₹{current_price:,.2f})")
    ax.set_yticks(y_pos)
    ax.set_yticklabels(ff["Methodology"], fontsize=8.5)
    ax.set_xlabel("Implied Equity Value per Share (INR)", fontweight="bold")
    ax.set_title("TCS Valuation Football Field (INR / Share)", fontweight="bold", pad=12)
    ax.set_xlim(max(0, ff["Low"].min() - 450), ff["High"].max() + 450)
    ax.grid(axis="x", linestyle="--", alpha=0.35)
    ax.legend(loc="lower right", frameon=True)
    fig.tight_layout()
    p3 = out_dir / "football_field.png"
    fig.savefig(p3, dpi=220)
    plt.close(fig)
    paths["football_field"] = p3

    # 4. WACC vs Terminal Growth Sensitivity Heatmap
    fig, ax = plt.subplots(figsize=(7.4, 4.5))
    mat = wacc_vs_g.astype(float).values
    im = ax.imshow(mat, cmap="YlGnBu", aspect="auto")
    ax.set_xticks(np.arange(len(wacc_vs_g.columns)))
    ax.set_xticklabels(wacc_vs_g.columns)
    ax.set_yticks(np.arange(len(wacc_vs_g.index)))
    ax.set_yticklabels(wacc_vs_g.index)
    ax.set_xlabel("Terminal Growth Rate (g)", fontweight="bold")
    ax.set_ylabel("WACC", fontweight="bold")
    ax.set_title("Gordon Growth Intrinsic Price Sensitivity: WACC vs. Terminal g (INR/sh)", fontweight="bold", pad=10)
    mid_val = np.median(mat)
    for r in range(mat.shape[0]):
        for c in range(mat.shape[1]):
            clr = "white" if mat[r, c] > mid_val else "black"
            ax.text(c, r, f"₹{mat[r, c]:,.0f}", ha="center", va="center", color=clr, fontsize=8.5, fontweight="bold")
    fig.colorbar(im, ax=ax, label="INR / Share")
    fig.tight_layout()
    p4 = out_dir / "sensitivity_heatmap.png"
    fig.savefig(p4, dpi=220)
    plt.close(fig)
    paths["sensitivity_heatmap"] = p4

    # 5. Tornado Sensitivity Chart
    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    td = tornado_df.iloc[::-1].reset_index(drop=True)
    base_px = float(td["base_price"].iloc[0])
    y_t = np.arange(len(td))
    for i, row in td.iterrows():
        ax.barh(i, base_px - row["low_price"], left=row["low_price"], height=0.5, color=CRIMSON, alpha=0.80, label="Downside" if i == 0 else "")
        ax.barh(i, row["high_price"] - base_px, left=base_px, height=0.5, color=TEAL, alpha=0.85, label="Upside" if i == 0 else "")
        ax.text(row["low_price"] - 20, i, f"₹{row['low_price']:,.0f}", va="center", ha="right", fontsize=8)
        ax.text(row["high_price"] + 20, i, f"₹{row['high_price']:,.0f}", va="center", ha="left", fontsize=8)
    ax.axvline(base_px, color=NAVY, linewidth=1.6, label=f"Base Case (₹{base_px:,.0f})")
    ax.set_yticks(y_t)
    ax.set_yticklabels(td["driver"], fontsize=8.5)
    ax.set_xlabel("Intrinsic Value per Share (INR)", fontweight="bold")
    ax.set_title("Tornado Sensitivity Analysis — Base Case DCF Drivers", fontweight="bold", pad=10)
    ax.set_xlim(td["low_price"].min() - 350, td["high_price"].max() + 350)
    ax.grid(axis="x", linestyle="--", alpha=0.35)
    ax.legend(loc="lower right", frameon=True)
    fig.tight_layout()
    p5 = out_dir / "tornado_sensitivity.png"
    fig.savefig(p5, dpi=220)
    plt.close(fig)
    paths["tornado_sensitivity"] = p5

    # 6. Monte Carlo Distribution Chart
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    sim_px = mc_out["simulated_prices"]
    s = mc_out["summary"]
    ax.hist(sim_px, bins=55, color="#60A5FA", edgecolor=NAVY, alpha=0.78, density=True)
    ax.axvline(s["p10"], color=AMBER, linestyle=":", lw=1.8, label=f"P10: ₹{s['p10']:,.0f}")
    ax.axvline(s["p50_median"], color=NAVY, linestyle="-", lw=2.0, label=f"P50 Median: ₹{s['p50_median']:,.0f}")
    ax.axvline(s["p90"], color=TEAL, linestyle=":", lw=1.8, label=f"P90: ₹{s['p90']:,.0f}")
    ax.axvline(current_price, color=CRIMSON, linestyle="--", lw=1.8, label=f"Market: ₹{current_price:,.0f} (P>Mkt={s['prob_above_market_price']:.1%})")
    ax.set_xlabel("Simulated Intrinsic Equity Value per Share (INR)", fontweight="bold")
    ax.set_ylabel("Probability Density", fontweight="bold")
    ax.set_title(
        f"Correlated Monte Carlo Valuation (N={mc_out['n_valid']:,}, Seed={mc_out['seed']}, Rejected={mc_out['rejection_rate_pct']:.2f}%)",
        fontweight="bold", pad=10,
    )
    ax.legend(loc="upper right", frameon=True, fontsize=8)
    ax.grid(axis="y", linestyle="--", alpha=0.35)
    fig.tight_layout()
    p6 = out_dir / "monte_carlo_distribution.png"
    fig.savefig(p6, dpi=220)
    plt.close(fig)
    paths["monte_carlo_distribution"] = p6

    return paths
