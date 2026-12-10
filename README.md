# Project 1 — Integrated Equity Research, Financial Modelling & DCF Valuation (TCS)

[![pytest](https://img.shields.io/badge/pytest-12_passed-success.svg)](./tests/) ![Python 3.14](https://img.shields.io/badge/Python-3.14-blue.svg) ![Excel COM Verified](https://img.shields.io/badge/Excel_COM-891_Formulas_PASS-success.svg)

**Quick Links:** [PDF Equity Research Report](./outputs/TCS_Equity_Research_DCF_Report.pdf) · [Excel 3-Statement + DCF Model](./outputs/TCS_Equity_Research_DCF_Model.xlsx) · [Methodology](./docs/methodology.md) · [Interview Prep (22 Q&As)](./docs/interview_prep.md) · [Validation Report](./docs/validation_report.md)

> **Educational Disclaimer:** Strictly an educational financial modelling and equity-research portfolio project using Consolidated Ind AS disclosures. Does **not** constitute investment advice or a buy/sell/hold recommendation.

## Objective
Build an institutional-style Consolidated Ind AS 3-statement financial model, Cost of Capital (CAPM), FCFF Discounted Cash Flow valuation, Trading Comps, Reverse DCF, Correlated Monte Carlo simulation, and separate CFI-style Transaction DCF for **Tata Consultancy Services Limited (NSE: TCS)**.

## Key Analytical Results (As-Of `2026-12-08`)
- **NSE Closing Price**: `INR 2,693.00` | **FY26 Consolidated Revenue / PAT**: `INR 2,67,021 Cr / INR 49,454 Cr`
- **Cost of Capital (`WACC`)**: `12.81%` (`Rf = 7.35%`, `India ERP = 7.08%`, Peer-Unlevered/Blume `Beta = 0.782`, `Ke = 12.88%`)
- **Base Case Intrinsic Value (Gordon Growth, `g = 5.0%`)**: `INR 2,498.69/share` (`-7.2%` vs market)
- **Base Case Intrinsic Value (Exit `13.0x EV/EBITDA`)**: `INR 3,134.38/share` (Blended: `INR 2,816.53/share`)
- **Bear / Bull Gordon Range**: `INR 1,853.35` – `INR 3,041.31/share`
- **Reverse DCF Implied 5Y Revenue CAGR**: `8.44%`
- **Correlated Monte Carlo (`N = 10,000`, `seed = 42`)**: Median `INR 2,437.97/share`, `[P10–P90: INR 2,121.70 – INR 2,827.19]`
- **Separate Transaction DCF (`YEARFRAC` stub `0.3096`, `XNPV`, `XIRR`)**: Entry EV `INR 10,28,779 Cr`, Implied `XIRR = 15.49%`
- **Balance Sheet & Cash Integrity**: `0.00 Cr` BS imbalance across FY22–FY31E (`Assets - Liabilities - Equity`), cash derived strictly via CFS with zero plugs, plus editable `1-month Cash OpEx` buffer test.

## Architecture & Repository Structure
```text
Project-1-Equity-Research-DCF/
├── data/
│   ├── raw/                     # Consolidated TCS disclosures, NSE prices, peer snapshots
│   └── processed/               # project1_summary_outputs.json
├── docs/
│   ├── methodology.md           # Full Ind AS, WACC, DCF & Monte Carlo methodology
│   ├── data_dictionary.md       # Line-item definitions & units
│   ├── source_register.md       # Primary URLs, periods & manual cross-checks
│   ├── validation_report.md     # Pytest + 3-layer Excel COM validation results
│   └── interview_prep.md        # 60s pitch, worked example, 22 interview Q&As
├── outputs/
│   ├── TCS_Equity_Research_DCF_Model.xlsx   # 8-tab CFI workbook (891 formulas)
│   ├── TCS_Equity_Research_DCF_Report.pdf   # Multi-page PDF research report
│   └── charts/                              # 6 high-res PNG charts
├── src/
│   ├── fetch_market_data.py     # Reproducible Yahoo/NSE fetcher
│   ├── data_loader.py           # Dataset loader & validation guards
│   ├── financial_analysis.py    # Horizontal, common-size, ratios, DuPont, ROIC
│   ├── cost_of_capital.py       # Peer OLS regression & Hamada beta/WACC
│   ├── three_statement_model.py # Linked 3-statement + Cash Buffer + 6Y CapEx waterfall
│   ├── dcf_valuation.py         # Operating DCF, Sensitivity, Reverse DCF, Tornado, MC, Tx DCF
│   ├── comps_and_precedents.py  # Peer comps & Football Field summary
│   ├── charts.py                # 6 Matplotlib visualizations
│   ├── excel_builder.py         # CFI/Macabacus formatted Excel workbook generator
│   ├── excel_validator.py       # 3-layer validation (openpyxl + Excel COM + Python parity)
│   ├── report_pdf.py            # ReportLab PDF builder
│   └── run_all.py               # End-to-end execution entry point
├── tests/                       # 12 automated pytest checks
├── requirements.txt             # Pinned Python 3.14.2 dependencies
└── README.md
```

## How to Reproduce
```powershell
cd Project-1-Equity-Research-DCF
python -m venv .venv
.\.venv\Scripts\pip install -r requirements.txt
.\.venv\Scripts\python -m src.run_all
.\.venv\Scripts\python -m pytest -v tests/
```

## Deliverables & Validation Summary
- **Excel Workbook**: `outputs/TCS_Equity_Research_DCF_Model.xlsx` (`891` dynamic formulas; Layer 1 syntax **PASS**, Layer 2 Microsoft Excel 16.0 COM recalc **0 errors PASS**, Layer 3 **10/10 parity PASS**).
- **PDF Research Report**: `outputs/TCS_Equity_Research_DCF_Report.pdf`
- **Tests**: `12 passed in 5.20s` (`pytest -v tests/`).
- **Limitations**: Gordon Growth TV exceeds `70%` of Base EV; peer M&A transactions without public EBITDA disclosures are marked `NOT FOUND`; Monte Carlo outputs depend entirely on documented assumptions.


## Key Visualizations
| Valuation Football Field | Monte Carlo Distribution (`N = 10,000`) |
|---|---|
| ![Football Field Valuation](outputs/charts/football_field.png) | ![Monte Carlo Valuation](outputs/charts/monte_carlo_distribution.png) |

## Complete 5-Project Finance Portfolio
- [1. TCS Equity Research & DCF Valuation](https://github.com/ankit-design12/equity-research-tcs-dcf) *(Current Repo)*
- [2. Indian Mainboard IPO Listing Reality Checker](https://github.com/ankit-design12/ipo-listing-reality-checker)
- [3. Mutual Fund Risk, Return & Overlap Analytics](https://github.com/ankit-design12/mutual-fund-risk-overlap-analytics)
- [4. Forensic Accounting Red-Flag Screener](https://github.com/ankit-design12/forensic-accounting-red-flag-screener)
- [5. Apparel E-Commerce FP&A Model](https://github.com/ankit-design12/ecommerce-fpa-profitability-model)
