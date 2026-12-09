# Data Dictionary — Project 1 (TCS Equity Research & DCF)

| Variable / Field | Definition / Formula | Unit | Source / Sheet |
|---|---|---|---|
| `revenue_from_operations` | Consolidated revenue from IT & consulting services | INR Crore | TCS Annual Report / `Model` |
| `cost_of_revenue` | Employee benefit expenses & technical sub-contractor costs | INR Crore | TCS Annual Report / `Model` |
| `ebitda` | `EBIT + Depreciation & Amortisation` | INR Crore | Calculated / `Model` |
| `ebit` | Operating profit before other income & finance costs | INR Crore | Reported Ind AS / `Model` |
| `pat_total` | Profit after tax attributable to shareholders + NCI | INR Crore | TCS Annual Report / `Model` |
| `net_ppe_and_rou` | Net Property, Plant & Equipment + Right-of-Use Assets | INR Crore | TCS Balance Sheet / `Model` |
| `total_debt_and_leases` | Current + Non-Current Borrowings & Ind AS 116 Lease Liabilities | INR Crore | TCS Balance Sheet / `Model` |
| `cash_and_equivalents` | Cash, bank balances & short-term liquid treasury cash | INR Crore | CFS Roll-Forward / `Model` |
| `working_capital_nwc` | `(Trade Receivables + Other CA) - (Trade Payables + Other CL excl. Short-Term Debt)` | INR Crore | WC Schedule / `Model` |
| `dso_days` | `(Trade Receivables / Revenue) * 365` | Days | WC Schedule |
| `dpo_days` | `(Trade Payables / Cost of Revenue) * 365` | Days | WC Schedule |
| `roic` | `EBIT * (1 - Tax_Rate) / (Total Equity + Total Debt - Cash)` | % | Historical Ratios / `Model` |
| `minimum_cash_buffer` | `((Revenue - EBITDA) / 12) * Buffer_Months` | INR Crore | Cash Buffer Schedule / `Model` |
| `fcff` | `EBIT * (1 - Tax_Rate) + D&A - CapEx - Change_in_NWC` | INR Crore | DCF Engine / `Model` |
| `wacc` | `We * Ke + Wd * Kd * (1 - Tax_Rate)` | % | `Inputs` |
| `tv_gordon` | `FCFF_T * (1 + g) / (WACC - g)` | INR Crore | `Model` |
| `equity_value` | `Enterprise_Value - Total_Debt_and_Leases + Cash_and_Equivalents` | INR Crore | `Model` |
| `xnpv` / `xirr` | Discounted / solved return over irregular calendar dates (`YEARFRAC`) | INR Cr / % | `Transaction_DCF` |
