# Source Register & Data Lineage — Project 1

| Dataset / Item | Primary Source & Publisher | Exact Period / As-Of Date | Access Date | Classification | Cross-Check / Lineage Notes |
|---|---|---|---|---|---|
| TCS Consolidated IS, BS, CFS (FY22–FY26) | TCS Integrated Annual Reports (tcs.com) & BSE/NSE Ind AS Filings | FY2022–FY2026 (Ended 31 Mar) | 2026-12-09 | REPORTED | Cross-checked Revenue (FY26: INR 2,67,021 Cr), PAT (INR 49,454 Cr), Cash & Investments against annual disclosures; BS imbalance = 0.00 Cr. |
| TCS Industry Vertical & Geography Mix | TCS Q4 / Annual Investor Factsheet | FY2025–FY2026 | 2026-12-09 | REPORTED | BFSI ~38.7%; North America ~48.6%. |
| NSE Equity Prices & Peer Returns | Yahoo Finance / NSE (`TCS.NS`, `INFY.NS`, `HCLTECH.NS`, `WIPRO.NS`, `TECHM.NS`, `^NSEI`) | 6Y Daily Adj Close ending 2026-12-08 | 2026-12-09 | REPORTED | TCS close = INR 2,693.00; Nifty 50 = 25,963.35. 2Y weekly (N=105) & 5Y monthly (N=61) returns computed deterministically. |
| Peer Consolidated Financials (FY26) | Infosys, HCLTech, Wipro, Tech Mahindra FY26 Consolidated Results | FY2026 (Ended 31 Mar 2026) | 2026-12-09 | REPORTED | `yfinance` returns USD for Infosys; verified peer figures standardized to INR Crore in `tcs_verified_historical_and_segments.json`. |
| India 10Y Risk-Free Rate (`Rf`) | Reserve Bank of India (RBI) Handbook / G-Sec 10Y Yield Benchmark | 2026 Benchmark (`7.35%`) | 2026-12-09 | REPORTED / BENCHMARK | Used consistently in CAPM cost of equity. |
| India Equity Risk Premium (`ERP`) | Aswath Damodaran Country Default Spreads & Risk Premiums | 2026 Benchmark (`7.08%`) | 2026-12-09 | ESTIMATE / BENCHMARK | Decomposed as 4.23% US Mature Market ERP + 2.85% India CRP. |
| Precedent M&A Multiples | Public Open Offer / Exchange Announcements (L&T-Mindtree 2019; Capgemini-iGATE 2015) | 2015–2019 | 2026-12-09 | REPORTED / NOT FOUND | Private PE buyout deals without disclosed EBITDA multiples explicitly marked `NOT FOUND`. |
| Forecast Assumptions & Monte Carlo | Analyst-Documented Bear / Base / Bull Parameters | FY2027E–FY2031E | 2026-12-09 | ESTIMATE | Editable blue-font cells in `Drivers` / `Inputs`; Gaussian Copula seed=42. |
