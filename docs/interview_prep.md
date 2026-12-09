# Interview Preparation & Beginner's Guide — Project 1 (TCS DCF)

## 1. 60-Second Elevator Pitch
> "I built an end-to-end Consolidated Ind AS three-statement financial model and intrinsic DCF valuation of Tata Consultancy Services in Python and Excel. Rather than using static hardcoded outputs, I linked a five-year historical analysis to dynamic operating schedules—including a 6-year cohort CapEx depreciation waterfall, Ind AS 116 lease debt corkscrew, working capital schedule, and a 1-month cash operating expense buffer—ensuring cash flows strictly reconcile through the Cash Flow Statement with zero balancing plugs. I estimated WACC using peer-median unlevered betas from NSE weekly regressions, valued TCS across Bear/Base/Bull cases under both Gordon Growth and Exit EV/EBITDA methods, cross-checked against a Reverse DCF, Tornado chart, Peer Comps, a separate CFI-style XNPV/XIRR Transaction DCF, and a 10,000-trial correlated Monte Carlo simulation. Finally, I validated the Excel workbook via Excel COM recalculation to verify numerical parity down to rounding tolerances."

## 2. Worked Numerical Example (How FCFF Works)
Suppose a firm has EBIT = INR 1,000 Cr, Tax Rate = 25%, D&A = INR 100 Cr, CapEx = INR 120 Cr, and Net Working Capital increases by INR 50 Cr:
1. `NOPAT = EBIT * (1 - Tax) = 1,000 * 0.75 = INR 750 Cr`
2. Add back non-cash D&A: `750 + 100 = INR 850 Cr`
3. Subtract capital reinvestment CapEx: `850 - 120 = INR 730 Cr`
4. Subtract cash tied up in working capital increase: `730 - 50 = INR 680 Cr` (`FCFF`)

## 3. 22 Likely Interview Questions & Clear Answers

1. **Why use Unlevered Free Cash Flow (FCFF) instead of Net Income?**
   Net income includes non-cash charges like depreciation, excludes capital expenditure and working capital cash needs, and reflects financing choices (interest). FCFF measures true cash available to *all* capital providers (debt + equity) before financing.
2. **Walk me through the Enterprise Value to Equity Value bridge.**
   `Equity Value = Enterprise Value - Total Debt (incl. Lease Liabilities) + Cash & Cash Equivalents - Preferred/Minority Interest`. Divide by diluted share count to get intrinsic value per share.
3. **Why did you unlever peer betas and relever to TCS?**
   Capital structure (debt/leverage) amplifies equity beta. Unlevering removes financial risk so we capture pure *operating business risk* across Infosys, HCLTech, Wipro, and Tech Mahindra, then relevering adjusts for TCS's tiny lease-heavy capital structure.
4. **Why does WACC vs. Terminal Growth need `WACC > g`?**
   If perpetual growth `g >= WACC`, the Gordon Growth denominator `(WACC - g)` turns zero or negative, implying infinite value—a mathematical impossibility because no company can outgrow the economy forever.
5. **Why is your Gordon Growth Terminal Value ~71% of Base Enterprise Value?**
   TCS is a mature perpetual cash-generator, and IT services require low reinvestment. High TV share is normal in 5-year DCFs, which is why we also run an Exit EV/EBITDA terminal check, Tornado chart, and 2-way sensitivity table.
6. **What is the difference between your Operating DCF and Transaction DCF?**
   The Operating DCF estimates standalone *intrinsic equity value* across fiscal years. The Transaction DCF (`Transaction_DCF` tab) models a specific entry/exit deal date using `YEARFRAC` stub periods, irregular `XNPV`, and `XIRR` deal return on entry enterprise value.
7. **Why did you enforce "zero balancing plugs" on the Balance Sheet?**
   In poorly built models, people plug Cash or Retained Earnings to force `Assets = Liabilities + Equity`, hiding formula bugs. Here, Ending Cash comes strictly from `Beginning Cash + CFO + CFI + CFF`, so a 0.00 Cr imbalance mathematically proves every statement ties out.
8. **How does your Minimum Operating Cash Buffer work?**
   We define cash OpEx as `COGS + Cash SG&A` (Revenue minus EBITDA, excluding non-cash D&A) divided by 12, multiplied by 1.0 month. We test whether ending cash dips below that buffer (liquidity shortfall flag) or below zero (insolvency/overdraft flag) without masking it.
9. **What does Reverse DCF tell an analyst that standard DCF doesn't?**
   Instead of assuming growth to find price, Reverse DCF takes TCS's live NSE price (`INR 2,693`) and asks: *"What 5-year revenue CAGR is the market already pricing in?"* (`~8.44%`). That turns valuation into a testable business debate.
10. **Why use a Gaussian Copula in Monte Carlo instead of independent random draws?**
    In reality, faster revenue growth often coincides with operating leverage (higher margins), and higher inflation pushes up both WACC and nominal terminal growth. Positive latent correlations (`rho=0.40` and `rho=0.25`) prevent unrealistic combinations like boom growth paired with collapse margins.
11. **What are latent vs. realised correlations in your Monte Carlo?**
    Gaussian Copula specifies correlation on normal latent variables, while extreme draws (`WACC - g <= 0.5%`) get rejected. Therefore we inspect and report the *realised* Spearman correlations (`~0.39` and `~0.24`) and rejection rate (`0.0%`) on surviving samples.
12. **How did you handle Infosys reporting financials in USD on Yahoo Finance?**
    We caught the currency mismatch during validation rather than mixing USD Infosys with INR peers, and standardized all peer multiples to Consolidated INR Crore using verified filings.
13. **Why did TCS's ROIC exceed 50% historically?**
   IT services is human-capital-driven rather than fixed-asset-heavy: invested capital (`Equity + Debt - Cash`) is modest relative to post-tax operating profit (NOPAT).
14. **Break down TCS ROE using the 3-step DuPont identity.**
   `ROE = Net Profit Margin x Asset Turnover x Equity Multiplier`. TCS's high ROE (~45-50%+) stems primarily from ~18-20% net margins and strong asset turnover, NOT financial leverage (low equity multiplier ~1.5-1.6x).
15. **What is the 50% Year-1 convention in your CapEx Depreciation Waterfall?**
   Forecast CapEx occurs throughout the year rather than on Day 1, so each new annual cohort depreciates for half a year (`0.5 / Useful_Life`) in Year 1 and full years thereafter.
16. **Why include Ind AS 116 lease liabilities in Total Debt?**
   Under Ind AS 116, future office/data-center lease obligations sit on the balance sheet alongside debt, and lease depreciation/interest flow through EBITDA/Finance Costs—keeping EV and EV/EBITDA consistent.
17. **What makes a precedent transaction `NOT FOUND` in your workbook?**
   Many private PE acquisitions in Indian IT do not disclose target EBITDA or net debt publicly. Rather than guessing multiples, we display `NOT FOUND` transparently.
18. **What is the limitation of beta estimation using historical stock returns?**
   Beta measures historical co-movement over a chosen window (2Y weekly vs Nifty 50) and changes over time; backward-looking beta may not reflect AI-era structural shifts.
19. **Why separate Working Capital NWC from Cash?**
   Operating Working Capital excludes Cash and Short-Term Debt because Cash is a non-operating asset (added back in the EV bridge) and debt is financing. Including cash inside NWC would double-count cash.
20. **How did you validate Excel calculations without trusting openpyxl alone?**
   `openpyxl` only reads/writes formula strings and cannot compute numbers. We ran a 3-layer check: (1) openpyxl syntax audit, (2) live Microsoft Excel 16.0 COM recalculation checking zero `#REF!/#DIV/0!/#VALUE!` errors, and (3) numerical parity matching Excel cells against Python.
21. **Can you make a Buy/Sell call from your Base Case vs. Market Price?**
   No—this is strictly an educational valuation study. A gap between `INR 2,499` Gordon intrinsic price and `INR 2,693` market price highlights what growth expectations (~8.4% vs ~6.4% base) are embedded in the stock, not an investment recommendation.
22. **What is the #1 sensitivity driver in your Tornado chart?**
   Terminal WACC and Terminal Growth rate consistently dominate equity value sensitivity because over 70% of value lies beyond Year 5.
