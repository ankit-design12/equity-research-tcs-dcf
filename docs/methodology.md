# Methodology & Financial Modelling Standards — Project 1 (TCS Equity Research & DCF)

## 1. Accounting Basis & Unit Convention
- **Basis**: Strictly **Consolidated Ind AS** financial statements for Tata Consultancy Services Limited (TCS) across FY2022–FY2026 (fiscal years ending 31 March). Standalone figures are never mixed with consolidated figures.
- **Units**: `INR Crore` (`1 Crore = 10 Million`) for all statement items; `INR / Share` for per-share valuation outputs and market comparisons.
- **Excel Formatting Convention (CFI / Macabacus)**:
  - **Blue font (`#0000FF`)**: Hardcoded historical inputs, assumptions, and editable drivers (all editable inputs unlocked on protected sheets).
  - **Black font (`#000000`)**: Same-sheet dynamic Excel formulas.
  - **Green font (`#008000`)**: Cross-sheet formula links.

## 2. Integrated Three-Statement Model & Minimum Cash Buffer
- **Cash Accumulation (Zero Balancing Plug Rule)**: Ending Cash is computed strictly from the Cash Flow Statement (`Beginning Cash + CFO + CFI + CFF`). Balance Sheet Total Assets must equal `Total Liabilities + Total Equity` (`Imbalance <= 0.01 Cr`). Any imbalance flags `NO` rather than being masked by a plug.
- **Minimum Operating Cash Buffer**: Default editable assumption = `1.0 month` of forecast cash operating expenses (`(Revenue - EBITDA) / 12`, excluding D&A and non-cash charges).
  - `Shortfall = MAX(0, Minimum Buffer - Ending Cash)` triggers a liquidity shortfall alert without fabricating debt.
  - `Negative Cash Flag` triggers separately if `Ending Cash < 0`.
- **Supporting Schedules**: Separate Working Capital (DSO/DPO), PP&E & RoU 6-year cohort Depreciation Waterfall (50% Year-1 convention on forecast CapEx), Ind AS 116 Lease/Debt corkscrew, Effective Tax Rate (`25.17%`), and Equity/Retained Earnings roll-forward.

## 3. Cost of Capital (WACC)
- **Risk-Free Rate (`Rf`)**: `7.35%` (RBI 10-Year G-Sec benchmark).
- **India Equity Risk Premium (`ERP`)**: `7.08%` (Aswath Damodaran India ERP = `4.23%` mature-market ERP + `2.85%` India country risk premium).
- **Peer Unlevered & Relevered Beta**: OLS regression of weekly log returns (2Y weekly vs `^NSEI`, `N=105`) across TCS, Infosys, HCL Technologies, Wipro, and Tech Mahindra. Each peer's levered beta is unlevered via Hamada `Beta_U = Beta_L / (1 + (1 - T) * D/E)` using market-cap weights; the peer median unlevered beta is relevered to TCS's lease-adjusted D/E ratio.
- **Cost of Equity (`Ke`)**: `Rf + Beta_Relevered * ERP`.
- **After-Tax Cost of Debt (`Kd * (1 - T)`)**: `Finance Costs / Average Total Debt & Leases * (1 - 25.17%)`.
- **WACC**: `We * Ke + Wd * Kd * (1 - T)` using market value of equity and carrying book value of debt + lease liabilities.

## 4. Operating FCFF DCF vs. Transaction DCF
- **Operating DCF**: Discounts 5-year explicit Unlevered Free Cash Flows (`FCFF = EBIT*(1-T) + D&A - CapEx - Change in NWC`) at WACC under mid-year/year-end conventions, paired with two Terminal Value methods:
  1. **Gordon Growth Method (GGM)**: `TV = FCFF_FY31E * (1 + g) / (WACC - g)`.
  2. **Exit Multiple Method**: `TV = EBITDA_FY31E * Exit_EV_EBITDA` (`16.5x` Base).
- **Enterprise-to-Equity Bridge**: `Equity Value = EV - Total Debt & Leases + Cash & Cash Equivalents`. Divided by diluted shares (`361.81 Cr`) for Intrinsic Value per Share.
- **Separate Transaction DCF Module (CFI Style)**: Evaluates an entry date (`2026-12-09`) to exit date (`2031-03-31`) with exact `YEARFRAC` stub period (`0.3096`), `XNPV` at WACC, and implied transaction `XIRR`. Strictly separated from intrinsic operating valuation.

## 5. Advanced Valuation Modules & Limitations
- **Reverse DCF**: Solves numerically for the 5-year Revenue CAGR implied by current NSE market price holding Base Case margins, CapEx, NWC, and WACC constant.
- **Correlated Monte Carlo (`N=10,000`, `seed=42`)**: Gaussian Copula with correlated Normal latent draws across Revenue Growth, EBITDA Margin (`target rho = +0.40`), WACC, and Terminal Growth (`target rho = +0.25`). Draws violating `WACC - g <= 0.5%` are rejected and the rejection rate plus realised Spearman rank correlations are reported transparently.
- **Limitations**: Gordon Growth TV exceeds 70% of Base EV (high sensitivity to WACC and `g`). Peer `yfinance` financial feeds may report USD for ADR-listed peers (Infosys); all peer figures were cross-verified in INR crore. Precedent M&A multiples lacking public EBITDA disclosures (e.g., private PE buyouts) are marked `NOT FOUND` rather than interpolated.
