# Validation & Excel Verification Report — Project 1 (TCS DCF)

## 1. Automated Test Suite (`pytest`)
Executed via isolated Python 3.14.2 virtual environment (`.\.venv\Scripts\python.exe -m pytest -v tests/`):
- **Total Tests**: 12 passed, 0 failed (`5.20s`).
- **Coverage**:
  - `test_cagr_standard_and_edge_cases`: Verifies CAGR calculation and clean `N/A` handling for zero, negative, or invalid periods.
  - `test_historical_consolidated_integrity`: Confirms `BS_Imbalance == 0.0` across FY22–FY26, Cash Flow ending cash exact match, FY26 Revenue `267,021 Cr` / PAT `49,454 Cr`, and DuPont ROE identity.
  - `test_three_statement_balances_without_plugs[Bear/Base/Bull]`: Confirms zero Balance Sheet imbalance (`< 1e-4 Cr`) and `Cash_Ties_To_CFS == YES` across all three scenarios.
  - `test_minimum_cash_buffer_formula_and_shortfall_trigger`: Verifies `((Revenue - EBITDA) / 12) * Buffer_Months` formula and confirms stress dividend payout triggers `Buffer_Shortfall_Flag = YES` and `Negative_Cash_Flag = YES` without inserting a balancing plug.
  - `test_wacc_and_fcff_golden_checks`: Independent hand-calculation parity check on FY27E FCFF and EV-to-Equity bridge.
  - `test_reverse_dcf_reproduces_market_price`: Confirms Brent solver reproduces NSE market price (`INR 2,693.00`) at `8.44%` implied 5-year revenue CAGR.
  - `test_monte_carlo_determinism_and_correlations`: Confirms identical median under `seed=42` and positive realised Spearman correlations (`+0.388` rev growth vs EBIT margin; `+0.235` WACC vs terminal `g`).
  - `test_transaction_dcf_irregular_xnpv_and_xirr`: Verifies stub `YEARFRAC = 0.3096`, `XNPV`, and `XIRR = 15.49%`.
  - `test_excel_workbook_layer1_audit` & `test_pdf_and_charts_exist_and_nonempty`: Verifies workbook tabs, `891` formulas, `6` high-resolution PNG charts, and PDF report output.

## 2. Three-Layer Excel Verification (`TCS_Equity_Research_DCF_Model.xlsx`)
1. **Layer 1 (`openpyxl` Formula & Structure Audit)**: **PASS**
   - Total dynamic formulas: `891` across 8 tabs (`Cover`, `Dashboard`, `Drivers`, `Inputs`, `Model`, `Comps_Precedents`, `Transaction_DCF`, `Sources`).
   - Static defined names: `0`.
   - Syntax issues & hardcoded error literals: `0`.
   - Partial-input scanner notes only benign algebraic constants (`-1` in YoY growth/upside, `*1` year-2+ depreciation factor, and `0.03` lease growth scalar).
2. **Layer 2 (Microsoft Excel 16.0 COM Live Recalculation)**: **PASS**
   - Opened workbook in desktop Microsoft Excel 16.0 via `win32com.client`, forced full recalculation, and scanned all formula cells across every worksheet.
   - Excel error cells (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#NUM!`, `#N/A`, `#NULL!`): **0 errors**.
3. **Layer 3 (Numerical Parity — Excel COM Cached Values vs. Python Engine)**: **10 / 10 PASS**

| Parity Target Metric | Excel Cell | Excel Calculated Value | Python Engine Value | Abs Difference | Tolerance | Status |
|---|---|---|---|---|---|---|
| WACC | `Inputs!D28` | `0.128064` | `0.128064` | `1.84e-9` | `1e-4` | PASS |
| Cost of Equity (`Ke`) | `Inputs!D24` | `0.128836` | `0.128836` | `7.95e-10` | `1e-4` | PASS |
| Base EV (Gordon Growth) | `Model!D130` | `869,576.41` | `869,576.43` | `0.0208` | `1.0` | PASS |
| Base Equity Value (Gordon) | `Model!D135` | `904,050.41` | `904,050.43` | `0.0208` | `1.0` | PASS |
| Base Intrinsic Price (Gordon) | `Model!D137` | `2,498.69` | `2,498.69` | `5.74e-5` | `0.05` | PASS |
| Base Intrinsic Price (Blended) | `Model!D138` | `2,816.53` | `2,816.53` | `3.99e-5` | `0.05` | PASS |
| FY31E Balance Sheet Check | `Model!M111` | `0.00` | `0.00` | `0.00` | `0.01` | PASS |
| FY31E Ending Cash | `Model!M85` | `87,945.59` | `87,945.59` | `0.00` | `1.5` | PASS |
| Tx DCF XNPV Enterprise Value | `Transaction_DCF!C25` | `1,028,779.12` | `1,028,779.14` | `0.0145` | `5.0` | PASS |
| Tx DCF Implied XIRR | `Transaction_DCF!C30` | `0.154895` | `0.154895` | `2.63e-9` | `1e-4` | PASS |
