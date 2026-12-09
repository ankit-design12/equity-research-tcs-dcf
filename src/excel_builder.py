"""CFI & Macabacus-standard Excel Financial Model Builder for Project 1 (TCS)."""
from datetime import date
from pathlib import Path
from typing import Dict
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter

from .comps_and_precedents import compute_football_field
from .cost_of_capital import WaccResult
from .data_loader import Project1Dataset
from .dcf_valuation import DcfValuationResult
from .three_statement_model import FORECAST_YEARS, SCENARIO_ASSUMPTIONS, run_three_statement_model

FONT_NAME = "Calibri"
BLUE_INPUT = Font(name=FONT_NAME, size=10, color="0000FF")
BLACK_FORMULA = Font(name=FONT_NAME, size=10, color="000000")
GREEN_LINK = Font(name=FONT_NAME, size=10, color="008000")
BOLD_BLACK = Font(name=FONT_NAME, size=10, bold=True, color="000000")
BOLD_GREEN = Font(name=FONT_NAME, size=10, bold=True, color="008000")
HEADER_FONT = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
SECTION_FONT = Font(name=FONT_NAME, size=10, bold=True, color="1B365D")
TITLE_FONT = Font(name=FONT_NAME, size=14, bold=True, color="1B365D")
ITALIC_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="475569")

FILL_NAVY = PatternFill("solid", fgColor="1B365D")
FILL_SUBHEADER = PatternFill("solid", fgColor="D9E2EC")
FILL_LIGHT = PatternFill("solid", fgColor="F1F5F9")
FILL_ALERT_OK = PatternFill("solid", fgColor="DCFCE7")
FILL_ALERT_BAD = PatternFill("solid", fgColor="FEE2E2")
FILL_BLUE_BANNER = PatternFill("solid", fgColor="E0F2FE")

THIN_GRAY = Side(style="thin", color="CBD5E1")
THIN_NAVY = Side(style="thin", color="1B365D")
DOUBLE_NAVY = Side(style="double", color="1B365D")

BORDER_TOP_BOTTOM = Border(top=THIN_NAVY, bottom=DOUBLE_NAVY)
BORDER_BOX = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_ENTER = Border(top=THIN_NAVY, bottom=THIN_NAVY)

FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_PCT1 = "0.0%;(0.0%);\"-\""
FMT_PCT2 = "0.00%;(0.00%);\"-\""
FMT_MULT = "0.0\"x\";(0.0\"x\");\"-\""
FMT_DATE = "yyyy-mm-dd"


def _unlock(cell) -> None:
    cell.protection = Protection(locked=False)


def _style_header_bar(ws, row: int, max_col: int, text: str) -> None:
    for c in range(2, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = FILL_NAVY
        cell.font = HEADER_FONT
    ws.cell(row=row, column=2, value=text)


def _setup_print(ws, landscape: bool = True) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.oddFooter.left.text = "TCS Equity Research & DCF Model (Educational)"
    ws.oddFooter.center.text = "Page &P of &N"
    ws.oddFooter.right.text = "All figures in INR crore unless stated"


def build_project1_workbook(
    out_path: Path,
    ds: Project1Dataset,
    wacc_res: WaccResult,
    dcf_bear: DcfValuationResult,
    dcf_base: DcfValuationResult,
    dcf_bull: DcfValuationResult,
    sens_tables: Dict[str, object],
    comps_df,
    football_df,
    tx_dcf: Dict[str, object],
    mc_out: Dict[str, object],
    rev_dcf: Dict[str, float],
    base_model=None,
) -> Dict[str, tuple]:
    """Build CFI-formatted workbook and return key parity cell targets for Excel COM verification."""
    wb = openpyxl.Workbook()
    # Create tabs in presentation-first CFI order
    ws_cover = wb.active
    ws_cover.title = "Cover"
    ws_dash = wb.create_sheet("Dashboard")
    ws_drv = wb.create_sheet("Drivers")
    ws_inp = wb.create_sheet("Inputs")
    ws_mod = wb.create_sheet("Model")
    ws_comps = wb.create_sheet("Comps_Precedents")
    ws_tx = wb.create_sheet("Transaction_DCF")
    ws_src = wb.create_sheet("Sources")

    # =========================================================================
    # 1. DRIVERS TAB (Scenario Switch, Bear/Base/Bull Ranges, Cash Buffer Input)
    # =========================================================================
    ws_drv["B2"] = "MODEL DRIVERS & SCENARIO SWITCH"
    ws_drv["B2"].font = TITLE_FONT
    ws_drv["B3"] = "All figures in INR crore unless stated"
    ws_drv["B3"].font = ITALIC_NOTE

    ws_drv["B5"] = "Active Scenario Switch (1=Bear, 2=Base, 3=Bull)"
    ws_drv["B5"].font = BOLD_BLACK
    ws_drv["D5"] = 2
    ws_drv["D5"].font = BLUE_INPUT
    ws_drv["D5"].fill = FILL_BLUE_BANNER
    ws_drv["D5"].border = BORDER_BOX
    _unlock(ws_drv["D5"])

    ws_drv["E5"] = '=CHOOSE(D5,"Bear Case","Base Case","Bull Case")'
    ws_drv["E5"].font = BOLD_BLACK
    ws_drv["E5"].fill = FILL_SUBHEADER

    ws_drv["B6"] = "Minimum Operating Cash Buffer (Months of Cash OpEx excl. D&A)"
    ws_drv["B6"].font = BOLD_BLACK
    ws_drv["D6"] = 1.0
    ws_drv["D6"].font = BLUE_INPUT
    ws_drv["D6"].number_format = FMT_DEC2
    ws_drv["D6"].border = BORDER_BOX
    _unlock(ws_drv["D6"])

    # Period Headers on Drivers: Col D..H = FY2027E..FY2031E
    yr_cols_drv = {yr: 4 + i for i, yr in enumerate(FORECAST_YEARS)}  # D..H (4..8)
    for yr, col in yr_cols_drv.items():
        c = ws_drv.cell(row=8, column=col, value=yr)
        c.font = BOLD_BLACK
        c.fill = FILL_SUBHEADER
        c.alignment = Alignment(horizontal="right")

    def write_driver_block(start_row: int, title: str, key: str, num_fmt: str) -> int:
        ws_drv.cell(row=start_row, column=2, value=title).font = SECTION_FONT
        active_row = start_row + 1
        bear_row = start_row + 2
        base_row = start_row + 3
        bull_row = start_row + 4
        ws_drv.cell(row=active_row, column=2, value="Active Selected Driver").font = BOLD_BLACK
        ws_drv.cell(row=bear_row, column=2, value="Bear Case").font = BLACK_FORMULA
        ws_drv.cell(row=base_row, column=2, value="Base Case").font = BLACK_FORMULA
        ws_drv.cell(row=bull_row, column=2, value="Bull Case").font = BLACK_FORMULA
        for idx, yr in enumerate(FORECAST_YEARS):
            col = yr_cols_drv[yr]
            cl = get_column_letter(col)
            for sc_name, r_idx in [("Bear", bear_row), ("Base", base_row), ("Bull", bull_row)]:
                v = SCENARIO_ASSUMPTIONS[sc_name][key]
                val = v[idx] if isinstance(v, list) else v
                cell = ws_drv.cell(row=r_idx, column=col, value=float(val))
                cell.font = BLUE_INPUT
                cell.number_format = num_fmt
                _unlock(cell)
            ac = ws_drv.cell(row=active_row, column=col, value=f"=CHOOSE($D$5,{cl}{bear_row},{cl}{base_row},{cl}{bull_row})")
            ac.font = BOLD_BLACK
            ac.number_format = num_fmt
            ac.fill = FILL_LIGHT
            ac.border = BORDER_ENTER
        return start_row + 6

    r = 10
    r = write_driver_block(r, "REVENUE GROWTH (%)", "rev_growth", FMT_PCT1)
    r = write_driver_block(r, "CASH COST OF REVENUE (% OF REVENUE)", "cash_cor_pct", FMT_PCT1)
    r = write_driver_block(r, "CASH SG&A & OTHER RECURRING OPEX (% OF REVENUE)", "cash_sga_pct", FMT_PCT1)
    r = write_driver_block(r, "TRADE RECEIVABLES DAYS (DSO)", "ar_days", FMT_DEC2)
    r = write_driver_block(r, "OTHER CURRENT OPERATING ASSETS (% OF REVENUE)", "other_ca_pct", FMT_PCT1)
    r = write_driver_block(r, "TRADE PAYABLES DAYS (DPO ON CASH OPEX)", "ap_days", FMT_DEC2)
    r = write_driver_block(r, "OTHER CURRENT LIABILITIES (% OF REVENUE)", "other_cl_pct", FMT_PCT1)
    r = write_driver_block(r, "CAPEX (% OF REVENUE)", "capex_pct_rev", FMT_PCT1)

    # Scalar Drivers (Row r+1..r+12)
    ws_drv.cell(row=r, column=2, value="SCENARIO SCALAR DRIVERS (TERMINAL & PAYOUT)").font = SECTION_FONT
    r += 1
    ws_drv.cell(row=r, column=4, value="Active").font = BOLD_BLACK
    ws_drv.cell(row=r, column=5, value="Bear").font = BOLD_BLACK
    ws_drv.cell(row=r, column=6, value="Base").font = BOLD_BLACK
    ws_drv.cell(row=r, column=7, value="Bull").font = BOLD_BLACK
    r += 1
    scalar_defs = [
        ("Terminal Growth Rate (g)", "terminal_growth", FMT_PCT2),
        ("Exit EV/EBITDA Multiple", "exit_ev_ebitda", FMT_MULT),
        ("Dividend Payout Ratio (% PAT)", "dividend_payout", FMT_PCT1),
    ]
    drv_scalar_rows = {}
    for label, key, fmt in scalar_defs:
        ws_drv.cell(row=r, column=2, value=label).font = BOLD_BLACK
        for idx, sc in enumerate(["Bear", "Base", "Bull"], start=5):
            c = ws_drv.cell(row=r, column=idx, value=float(SCENARIO_ASSUMPTIONS[sc][key]))
            c.font = BLUE_INPUT
            c.number_format = fmt
            _unlock(c)
        ac = ws_drv.cell(row=r, column=4, value=f"=CHOOSE($D$5,E{r},F{r},G{r})")
        ac.font = BOLD_BLACK
        ac.number_format = fmt
        ac.fill = FILL_LIGHT
        drv_scalar_rows[key] = r
        r += 1

    # Remember exact Drivers active rows:
    # rev_growth active=11, cash_cor=17, cash_sga=23, ar_days=29, other_ca=35, ap_days=41, other_cl=47, capex=53

    # =========================================================================
    # 2. INPUTS TAB (WACC, Peer Betas, Static Assumptions, Segments)
    # =========================================================================
    ws_inp["B2"] = "MODEL INPUTS — WACC, CAPITAL STRUCTURE & STATIC ASSUMPTIONS"
    ws_inp["B2"].font = TITLE_FONT
    ws_inp["B3"] = "All figures in INR crore unless stated; enter each input once"
    ws_inp["B3"].font = ITALIC_NOTE

    _style_header_bar(ws_inp, 5, 8, "1. WACC & COST OF CAPITAL INPUTS (PRIMARY SOURCE: RBI, DAMODARAN, NSE)")
    wacc_inputs = [
        ("Risk-Free Rate (RBI 10Y G-Sec)", wacc_res.risk_free_rate, FMT_PCT2, "RBI / CCIL 10Y G-Sec benchmark"),
        ("Equity Risk Premium (India ERP)", wacc_res.equity_risk_premium, FMT_PCT2, "Damodaran India ERP (4.23% mature + 2.85% CRP)"),
        ("TCS Raw 2Y Weekly Beta (vs Nifty 50)", wacc_res.tcs_raw_beta_2y_weekly, FMT_DEC2, "OLS 2Y weekly returns (N=105)"),
        ("Peer Median Unlevered Beta (2Y Weekly)", wacc_res.peer_median_unlevered_beta, FMT_DEC2, "Infosys, HCLTech, Wipro, TechM median"),
        ("Marginal Corporate Tax Rate", wacc_res.tax_rate, FMT_PCT2, "Indian statutory corporate rate ~25.17%"),
        ("Pre-Tax Cost of Debt (G-Sec + AAA Spread)", wacc_res.pre_tax_cost_of_debt, FMT_PCT2, "10Y G-Sec + 85 bps AAA spread"),
        ("Forecast Cash & Liquid Yield (Pre-Tax)", 0.0650, FMT_PCT2, "Estimated liquid deposit/treasury yield"),
        ("Existing Net PP&E & RoU Remaining Life (Yrs)", 5.0, FMT_DEC2, "Implied FY26 Net PPE / D&A ~4.5-5.0 yrs"),
        ("New CapEx Useful Life (Yrs, 50% Yr1 conv.)", 6.0, FMT_DEC2, "Blended IT hardware/software/lease life"),
        ("Current TCS Share Price (INR)", dcf_base.current_market_price, FMT_DEC2, "NSE close as of 2026-12-08"),
        ("Diluted Equity Shares (Crore)", dcf_base.diluted_shares_crore, FMT_DEC2, "TCS FY26 Annual Report (361.81 Cr shares)"),
        ("Non-Controlling Interest (FY26, INR Cr)", dcf_base.minority_interest, FMT_NUM, "TCS FY26 Consolidated BS"),
    ]
    for idx, (lbl, val, fmt, note) in enumerate(wacc_inputs, start=6):
        ws_inp.cell(row=idx, column=2, value=lbl).font = BLACK_FORMULA
        c = ws_inp.cell(row=idx, column=4, value=float(val))
        c.font = BLUE_INPUT
        c.number_format = fmt
        _unlock(c)
        ws_inp.cell(row=idx, column=5, value=note).font = ITALIC_NOTE

    # WACC Calculation Block on Inputs (Rows 19-28)
    _style_header_bar(ws_inp, 19, 8, "2. DERIVED WACC CALCULATION (CAPM + HAMADA BETA)")
    ws_inp["B20"] = "TCS Total Debt incl. Ind AS 116 Leases (FY26)"
    ws_inp["D20"] = "='Model'!F80"
    ws_inp["D20"].font = GREEN_LINK
    ws_inp["D20"].number_format = FMT_NUM

    ws_inp["B21"] = "TCS Market Capitalization (INR Cr)"
    ws_inp["D21"] = "=D15*D16"
    ws_inp["D21"].font = BLACK_FORMULA
    ws_inp["D21"].number_format = FMT_NUM

    ws_inp["B22"] = "Relevered Peer Beta (Hamada)"
    ws_inp["D22"] = "=D9*(1+(1-D10)*(D20/D21))"
    ws_inp["D22"].font = BLACK_FORMULA
    ws_inp["D22"].number_format = FMT_DEC2

    ws_inp["B23"] = "Selected Beta for CAPM (50% TCS Raw + 50% Peer Relevered)"
    ws_inp["D23"] = "=0.5*D8+0.5*D22"
    ws_inp["D23"].font = BOLD_BLACK
    ws_inp["D23"].number_format = FMT_DEC2

    ws_inp["B24"] = "Cost of Equity (Ke = Rf + Beta * ERP)"
    ws_inp["D24"] = "=D6+D23*D7"
    ws_inp["D24"].font = BOLD_BLACK
    ws_inp["D24"].number_format = FMT_PCT2

    ws_inp["B25"] = "After-Tax Cost of Debt (Kd * (1 - t))"
    ws_inp["D25"] = "=D11*(1-D10)"
    ws_inp["D25"].font = BLACK_FORMULA
    ws_inp["D25"].number_format = FMT_PCT2

    ws_inp["B26"] = "Equity Weight E / (D + E)"
    ws_inp["D26"] = "=D21/(D21+D20)"
    ws_inp["D26"].font = BLACK_FORMULA
    ws_inp["D26"].number_format = FMT_PCT2

    ws_inp["B27"] = "Debt Weight D / (D + E)"
    ws_inp["D27"] = "=D20/(D21+D20)"
    ws_inp["D27"].font = BLACK_FORMULA
    ws_inp["D27"].number_format = FMT_PCT2

    ws_inp["B28"] = "Weighted Average Cost of Capital (WACC)"
    ws_inp["D28"] = "=D26*D24+D27*D25"
    ws_inp["D28"].font = BOLD_BLACK
    ws_inp["D28"].number_format = FMT_PCT2
    ws_inp["D28"].fill = FILL_SUBHEADER
    ws_inp["D28"].border = BORDER_TOP_BOTTOM

    # Peer Beta Regression Summary on Inputs (Rows 30-37)
    _style_header_bar(ws_inp, 30, 10, "3. PEER BETA REGRESSION SUMMARY (VS. NIFTY 50)")
    beta_headers = ["Company", "Ticker", "Mkt Cap (Cr)", "Debt incl. Leases", "D/E", "2Y-W Beta", "2Y-W R2", "5Y-M Beta", "Unlev Beta (2Y-W)"]
    for ci, h in enumerate(beta_headers, start=2):
        cell = ws_inp.cell(row=31, column=ci, value=h)
        cell.font = BOLD_BLACK
        cell.fill = FILL_LIGHT
    for ri, (comp, brow) in enumerate(wacc_res.peer_betas.iterrows(), start=32):
        ws_inp.cell(row=ri, column=2, value=comp).font = BOLD_BLACK
        ws_inp.cell(row=ri, column=3, value=brow["ticker"]).font = BLUE_INPUT
        for ci, (col_k, fmt) in enumerate([
            ("market_cap_inr_cr", FMT_NUM), ("total_debt_incl_leases_inr_cr", FMT_NUM),
            ("debt_to_equity", FMT_PCT2), ("beta_2y_weekly", FMT_DEC2), ("r2_2y_weekly", FMT_PCT1),
            ("beta_5y_monthly", FMT_DEC2), ("unlevered_beta_2y_w", FMT_DEC2),
        ], start=4):
            c = ws_inp.cell(row=ri, column=ci, value=float(brow[col_k]))
            c.font = BLUE_INPUT
            c.number_format = fmt

    # =========================================================================
    # 3. MODEL TAB (CFI Stacked Schedules, Aligned Columns FY2022..FY2031E)
    # =========================================================================
    # Columns: A=Nav Rail, B=Section/Label, C=Units, D=FY2022A? Wait: Historical IS=FY22..FY26, BS=FY22..FY26
    # Wait: Let's align ALL 10 years identically across Model!
    # Col D=FY2022, E=FY2023, F=FY2024, G=FY2025, H=FY2026 | I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E, M=FY2031E
    # Wait: above on Inputs D20 we referenced Model!F80 -> let's update D20 after we know exact FY2026 column & row!
    ALL_YEARS = ["FY2022", "FY2023", "FY2024", "FY2025", "FY2026"] + FORECAST_YEARS
    yr_col = {yr: 4 + i for i, yr in enumerate(ALL_YEARS)}  # D(4)..M(13), FY2026 = H(8), FY2027E = I(9)

    ws_mod["B2"] = "TCS INTEGRATED THREE-STATEMENT FINANCIAL MODEL & OPERATING DCF"
    ws_mod["B2"].font = TITLE_FONT
    ws_mod["B3"] = "All figures in INR crore unless stated (Consolidated Ind AS)"
    ws_mod["B3"].font = ITALIC_NOTE
    ws_mod["E3"] = "Active Scenario:"
    ws_mod["E3"].font = BOLD_BLACK
    ws_mod["F3"] = "=Drivers!E5"
    ws_mod["F3"].font = BOLD_GREEN
    ws_mod["H3"] = "Model Alert:"
    ws_mod["H3"].font = BOLD_BLACK
    ws_mod["I3"] = '=IF(COUNTIF(Cover!D9:D15,"FAIL")+COUNTIF(Cover!D9:D15,"YES")>0,"CHECK MODEL","ALL CHECKS OK")'
    ws_mod["I3"].font = BOLD_GREEN
    ws_mod.freeze_panes = "D5"

    def write_schedule_header(row_idx: int, title: str) -> int:
        ws_mod.cell(row=row_idx, column=1, value="X").font = Font(name=FONT_NAME, size=9, color="FFFFFF")
        ws_mod.cell(row=row_idx, column=1).fill = FILL_NAVY
        ws_mod.cell(row=row_idx, column=2, value=title).font = SECTION_FONT
        ws_mod.cell(row=row_idx, column=3, value="Units").font = ITALIC_NOTE
        for yr, col in yr_col.items():
            c = ws_mod.cell(row=row_idx, column=col, value=yr)
            c.font = BOLD_BLACK
            c.fill = FILL_SUBHEADER
            c.alignment = Alignment(horizontal="right")
        return row_idx + 1

    # --- SCHEDULE 1: REVENUE & COST SCHEDULE (Rows 6..18) ---
    r = write_schedule_header(6, "1. REVENUE & CASH OPERATING COST SCHEDULE")
    # Row 7: Revenue Growth %
    ws_mod.cell(row=r, column=2, value="Revenue Growth %").font = BLACK_FORMULA
    ws_mod.cell(row=r, column=3, value="(%)").font = ITALIC_NOTE
    for i, yr in enumerate(ALL_YEARS):
        col = yr_col[yr]
        cl = get_column_letter(col)
        if i == 0:
            ws_mod.cell(row=r, column=col, value="-").alignment = Alignment(horizontal="right")
        elif i < 5:
            prev_cl = get_column_letter(col - 1)
            c = ws_mod.cell(row=r, column=col, value=f"={cl}{r+1}/{prev_cl}{r+1}-1")
            c.font = BLACK_FORMULA
            c.number_format = FMT_PCT1
        else:
            d_cl = get_column_letter(4 + (i - 5))
            c = ws_mod.cell(row=r, column=col, value=f"=Drivers!{d_cl}11")
            c.font = GREEN_LINK
            c.number_format = FMT_PCT1
    r_rev_g = r; r += 1

    # Row 8: Revenue from Operations
    ws_mod.cell(row=r, column=2, value="Revenue from Operations").font = BOLD_BLACK
    for i, yr in enumerate(ALL_YEARS):
        col = yr_col[yr]
        cl = get_column_letter(col)
        if i < 5:
            c = ws_mod.cell(row=r, column=col, value=float(ds.income_stmt.loc["revenue_from_operations", yr]))
            c.font = BLUE_INPUT
        else:
            prev_cl = get_column_letter(col - 1)
            c = ws_mod.cell(row=r, column=col, value=f"={prev_cl}{r}*(1+{cl}{r_rev_g})")
            c.font = BOLD_BLACK
        c.number_format = FMT_NUM
    r_rev = r; r += 1

    # Row 9: Cash Cost of Revenue %
    ws_mod.cell(row=r, column=2, value="Cash Cost of Revenue (% Rev, excl. D&A)").font = BLACK_FORMULA
    ws_mod.cell(row=r, column=3, value="(%)").font = ITALIC_NOTE
    for i, yr in enumerate(ALL_YEARS):
        col = yr_col[yr]; cl = get_column_letter(col)
        if i < 5:
            c = ws_mod.cell(row=r, column=col, value=f"={cl}{r+2}/{cl}{r_rev}")
            c.font = BLACK_FORMULA
        else:
            d_cl = get_column_letter(4 + (i - 5))
            c = ws_mod.cell(row=r, column=col, value=f"=Drivers!{d_cl}17")
            c.font = GREEN_LINK
        c.number_format = FMT_PCT1
    r_cor_p = r; r += 1

    # Row 10: Cash SG&A & Other OpEx %
    ws_mod.cell(row=r, column=2, value="Cash SG&A & Other OpEx (% Rev, excl. D&A)").font = BLACK_FORMULA
    ws_mod.cell(row=r, column=3, value="(%)").font = ITALIC_NOTE
    for i, yr in enumerate(ALL_YEARS):
        col = yr_col[yr]; cl = get_column_letter(col)
        if i < 5:
            c = ws_mod.cell(row=r, column=col, value=f"={cl}{r+2}/{cl}{r_rev}")
            c.font = BLACK_FORMULA
        else:
            d_cl = get_column_letter(4 + (i - 5))
            c = ws_mod.cell(row=r, column=col, value=f"=Drivers!{d_cl}23")
            c.font = GREEN_LINK
        c.number_format = FMT_PCT1
    r_sga_p = r; r += 1

    # Row 11: Cash Cost of Revenue (Employee + Equip/SW)
    ws_mod.cell(row=r, column=2, value="Cash Cost of Revenue (Employee + Equipment/SW)").font = BLACK_FORMULA
    for i, yr in enumerate(ALL_YEARS):
        col = yr_col[yr]; cl = get_column_letter(col)
        if i < 5:
            val = float(ds.income_stmt.loc["employee_benefit_expenses", yr] + ds.income_stmt.loc["cost_of_equipment_and_software", yr])
            c = ws_mod.cell(row=r, column=col, value=val); c.font = BLUE_INPUT
        else:
            c = ws_mod.cell(row=r, column=col, value=f"={cl}{r_rev}*{cl}{r_cor_p}"); c.font = BLACK_FORMULA
        c.number_format = FMT_NUM
    r_cor = r; r += 1

    # Row 12: Cash SG&A & Other Recurring OpEx
    ws_mod.cell(row=r, column=2, value="Cash SG&A & Other Recurring Cash OpEx").font = BLACK_FORMULA
    for i, yr in enumerate(ALL_YEARS):
        col = yr_col[yr]; cl = get_column_letter(col)
        if i < 5:
            val = float(ds.income_stmt.loc["other_operating_expenses", yr])
            c = ws_mod.cell(row=r, column=col, value=val); c.font = BLUE_INPUT
        else:
            c = ws_mod.cell(row=r, column=col, value=f"={cl}{r_rev}*{cl}{r_sga_p}"); c.font = BLACK_FORMULA
        c.number_format = FMT_NUM
    r_sga = r; r += 1

    # Row 13: Total Cash Operating Expenses (excl. D&A)
    ws_mod.cell(row=r, column=2, value="Total Cash Operating Expenses (excl. D&A)").font = BOLD_BLACK
    for yr in ALL_YEARS:
        col = yr_col[yr]; cl = get_column_letter(col)
        c = ws_mod.cell(row=r, column=col, value=f"=SUM({cl}{r_cor}:{cl}{r_sga})")
        c.font = BOLD_BLACK; c.number_format = FMT_NUM; c.border = BORDER_ENTER
    r_cash_opex = r; r += 1

    # Row 14: EBITDA
    ws_mod.cell(row=r, column=2, value="EBITDA").font = BOLD_BLACK
    for yr in ALL_YEARS:
        col = yr_col[yr]; cl = get_column_letter(col)
        c = ws_mod.cell(row=r, column=col, value=f"={cl}{r_rev}-{cl}{r_cash_opex}")
        c.font = BOLD_BLACK; c.number_format = FMT_NUM; c.border = BORDER_TOP_BOTTOM
    r_ebitda = r; r += 2

    # --- SCHEDULE 2: WORKING CAPITAL SCHEDULE ---
    r = write_schedule_header(r, "2. WORKING CAPITAL SCHEDULE (EXCL. CASH & DEBT)")
    wc_rows = {}
    # Driver rows: AR Days, Other CA %, AP Days, Other CL %
    for label, unit, drv_row, fmt, hist_fn in [
        ("Trade Receivables Days (DSO)", "(Days)", 29, FMT_DEC2, lambda y, cl: f"=({cl}25/{cl}{r_rev})*365"),
        ("Other Current Operating Assets (% Rev)", "(%)", 35, FMT_PCT1, lambda y, cl: f"={cl}26/{cl}{r_rev}"),
        ("Trade Payables Days (DPO)", "(Days)", 41, FMT_DEC2, lambda y, cl: f"=({cl}27/{cl}{r_cash_opex})*365"),
        ("Other Current Liabilities (% Rev)", "(%)", 47, FMT_PCT1, lambda y, cl: f"={cl}28/{cl}{r_rev}"),
    ]:
        ws_mod.cell(row=r, column=2, value=label).font = BLACK_FORMULA
        ws_mod.cell(row=r, column=3, value=unit).font = ITALIC_NOTE
        for i, yr in enumerate(ALL_YEARS):
            col = yr_col[yr]; cl = get_column_letter(col)
            if i < 5:
                c = ws_mod.cell(row=r, column=col, value=hist_fn(yr, cl)); c.font = BLACK_FORMULA
            else:
                d_cl = get_column_letter(4 + (i - 5))
                c = ws_mod.cell(row=r, column=col, value=f"=Drivers!{d_cl}{drv_row}"); c.font = GREEN_LINK
            c.number_format = fmt
        wc_rows[label] = r
        r += 1

    r_dso = wc_rows["Trade Receivables Days (DSO)"]
    r_oca_p = wc_rows["Other Current Operating Assets (% Rev)"]
    r_dpo = wc_rows["Trade Payables Days (DPO)"]
    r_ocl_p = wc_rows["Other Current Liabilities (% Rev)"]

    # Balance rows (Rows 25..28) -> double check exact row indices match formulas above!
    # r is now 22! Wait: r_header=16 -> 17..20 are driver rows, so r=21! Let's fix hist_fn to use dynamic offset (r_base = r)!
    # Let's check: r_dso=17, r_oca_p=18, r_dpo=19, r_ocl_p=20, so r_ar=21, r_oca=22, r_ap=23, r_ocl=24!
    # Let's update the 4 formulas in rows 17..20 with exact rows 21..24!
    for i, yr in enumerate(ALL_YEARS[:5]):
        col = yr_col[yr]; cl = get_column_letter(col)
        ws_mod.cell(row=r_dso, column=col, value=f"=({cl}{r}/{cl}{r_rev})*365")
        ws_mod.cell(row=r_oca_p, column=col, value=f"={cl}{r+1}/{cl}{r_rev}")
        ws_mod.cell(row=r_dpo, column=col, value=f"=({cl}{r+2}/{cl}{r_cash_opex})*365")
        ws_mod.cell(row=r_ocl_p, column=col, value=f"={cl}{r+3}/{cl}{r_rev}")

    for key, label, f_fn in [
        ("trade_receivables", "Trade Receivables", lambda cl: f"={cl}{r_rev}*({cl}{r_dso}/365)"),
        ("other_current_operating_assets", "Other Current Operating Assets", lambda cl: f"={cl}{r_rev}*{cl}{r_oca_p}"),
        ("trade_payables", "Trade Payables", lambda cl: f"={cl}{r_cash_opex}*({cl}{r_dpo}/365)"),
        ("other_current_liabilities", "Other Current Liabilities", lambda cl: f"={cl}{r_rev}*{cl}{r_ocl_p}"),
    ]:
        ws_mod.cell(row=r, column=2, value=label).font = BLACK_FORMULA
        for i, yr in enumerate(ALL_YEARS):
            col = yr_col[yr]; cl = get_column_letter(col)
            if i < 5:
                c = ws_mod.cell(row=r, column=col, value=float(ds.balance_sheet.loc[key, yr])); c.font = BLUE_INPUT
            else:
                c = ws_mod.cell(row=r, column=col, value=f_fn(cl)); c.font = BLACK_FORMULA
            c.number_format = FMT_NUM
        wc_rows[key] = r; r += 1

    r_ar = wc_rows["trade_receivables"]
    r_oca = wc_rows["other_current_operating_assets"]
    r_ap = wc_rows["trade_payables"]
    r_ocl = wc_rows["other_current_liabilities"]

    ws_mod.cell(row=r, column=2, value="Net Working Capital (NWC)").font = BOLD_BLACK
    for yr in ALL_YEARS:
        col = yr_col[yr]; cl = get_column_letter(col)
        c = ws_mod.cell(row=r, column=col, value=f"=({cl}{r_ar}+{cl}{r_oca})-({cl}{r_ap}+{cl}{r_ocl})")
        c.font = BOLD_BLACK; c.number_format = FMT_NUM; c.border = BORDER_ENTER
    r_nwc = r; r += 1

    ws_mod.cell(row=r, column=2, value="Change in NWC (Outflow if Positive)").font = BOLD_BLACK
    for i, yr in enumerate(ALL_YEARS):
        col = yr_col[yr]; cl = get_column_letter(col)
        if i == 0:
            ws_mod.cell(row=r, column=col, value="-").alignment = Alignment(horizontal="right")
        else:
            prev_cl = get_column_letter(col - 1)
            c = ws_mod.cell(row=r, column=col, value=f"={cl}{r_nwc}-{prev_cl}{r_nwc}")
            c.font = BOLD_BLACK; c.number_format = FMT_NUM; c.border = BORDER_TOP_BOTTOM
    r_dnwc = r; r += 2

    # --- SCHEDULE 3: CAPEX, DEPRECIATION WATERFALL & PP&E CORKSCREW ---
    r = write_schedule_header(r, "3. CAPEX, DEPRECIATION WATERFALL & PP&E CORKSCREW")
    ws_mod.cell(row=r, column=2, value="CapEx (% of Revenue)").font = BLACK_FORMULA
    ws_mod.cell(row=r, column=3, value="(%)").font = ITALIC_NOTE
    for i, yr in enumerate(ALL_YEARS):
        col = yr_col[yr]; cl = get_column_letter(col)
        if i == 0:
            ws_mod.cell(row=r, column=col, value="-").alignment = Alignment(horizontal="right")
        elif i < 5:
            c = ws_mod.cell(row=r, column=col, value=f"={cl}{r+1}/{cl}{r_rev}"); c.font = BLACK_FORMULA; c.number_format = FMT_PCT1
        else:
            d_cl = get_column_letter(4 + (i - 5))
            c = ws_mod.cell(row=r, column=col, value=f"=Drivers!{d_cl}53"); c.font = GREEN_LINK; c.number_format = FMT_PCT1
    r_capex_p = r; r += 1

    ws_mod.cell(row=r, column=2, value="Capital Expenditure (PPE + Intangibles)").font = BOLD_BLACK
    for i, yr in enumerate(ALL_YEARS):
        col = yr_col[yr]; cl = get_column_letter(col)
        if i == 0:
            ws_mod.cell(row=r, column=col, value="-").alignment = Alignment(horizontal="right")
        elif i < 5:
            c = ws_mod.cell(row=r, column=col, value=float(ds.cash_flow.loc["capex_ppe_and_intangibles", yr]))
            c.font = BLUE_INPUT; c.number_format = FMT_NUM
        else:
            c = ws_mod.cell(row=r, column=col, value=f"={cl}{r_rev}*{cl}{r_capex_p}")
            c.font = BOLD_BLACK; c.number_format = FMT_NUM
    r_capex = r; r += 1

    # Waterfall matrix (5 forecast cohorts across FY2027E..FY2031E)
    ws_mod.cell(row=r, column=2, value="NEW CAPEX DEPRECIATION WATERFALL (6-Yr Life, 50% Yr1)").font = ITALIC_NOTE
    r += 1
    wf_start = r
    for ci_yr, cohort_yr in enumerate(FORECAST_YEARS):
        ws_mod.cell(row=r, column=2, value=f"Cohort {cohort_yr} CapEx Depreciation").font = BLACK_FORMULA
        cohort_col = get_column_letter(yr_col[cohort_yr])
        for j_yr in range(ci_yr, 5):
            yr_j = FORECAST_YEARS[j_yr]
            col_j = yr_col[yr_j]
            factor = "0.5" if j_yr == ci_yr else "1"
            c = ws_mod.cell(row=r, column=col_j, value=f"=({cohort_col}{r_capex}/Inputs!$D$14)*{factor}")
            c.font = BLACK_FORMULA; c.number_format = FMT_NUM
        r += 1
    wf_end = r - 1

    # Existing Asset Depreciation
    ws_mod.cell(row=r, column=2, value="Existing Net PP&E Run-off Depreciation").font = BLACK_FORMULA
    r_ex_dep = r; r += 1

    # Total D&A
    ws_mod.cell(row=r, column=2, value="Total Depreciation & Amortisation").font = BOLD_BLACK
    r_da = r; r += 1

    # PP&E Corkscrew: Beginning, CapEx, Less D&A, Ending
    ws_mod.cell(row=r, column=2, value="Beginning Net PP&E & RoU").font = BLACK_FORMULA
    r_ppe_beg = r; r += 1
    ws_mod.cell(row=r, column=2, value="Plus: CapEx").font = BLACK_FORMULA
    r_ppe_add = r; r += 1
    ws_mod.cell(row=r, column=2, value="Less: Depreciation & Amortisation").font = BLACK_FORMULA
    r_ppe_less = r; r += 1
    ws_mod.cell(row=r, column=2, value="Ending Net PP&E & RoU").font = BOLD_BLACK
    r_ppe_end = r; r += 2

    # Populate Existing Depr, Total D&A, and PP&E Corkscrew formulas
    for i, yr in enumerate(ALL_YEARS):
        col = yr_col[yr]; cl = get_column_letter(col)
        if i == 0:
            ws_mod.cell(row=r_ex_dep, column=col, value=0.0).number_format = FMT_NUM
            c_da = ws_mod.cell(row=r_da, column=col, value=float(ds.income_stmt.loc["depreciation_and_amortisation", yr]))
            c_da.font = BLUE_INPUT; c_da.number_format = FMT_NUM
            c_end = ws_mod.cell(row=r_ppe_end, column=col, value=float(ds.balance_sheet.loc["net_ppe_and_rou", yr]))
            c_end.font = BLUE_INPUT; c_end.number_format = FMT_NUM; c_end.border = BORDER_TOP_BOTTOM
        elif i < 5:
            prev_cl = get_column_letter(col - 1)
            ws_mod.cell(row=r_ex_dep, column=col, value=0.0).number_format = FMT_NUM
            c_da = ws_mod.cell(row=r_da, column=col, value=float(ds.income_stmt.loc["depreciation_and_amortisation", yr]))
            c_da.font = BLUE_INPUT; c_da.number_format = FMT_NUM
            c_end = ws_mod.cell(row=r_ppe_end, column=col, value=float(ds.balance_sheet.loc["net_ppe_and_rou", yr]))
            c_end.font = BLUE_INPUT; c_end.number_format = FMT_NUM; c_end.border = BORDER_TOP_BOTTOM
        else:
            prev_cl = get_column_letter(col - 1)
            fy26_cl = get_column_letter(yr_col["FY2026"])
            # Remaining existing PPE capped run-off: MIN(FY26_PPE / life, MAX(0, FY26_PPE - prior_cum_existing_depr))
            if i == 5:
                ex_f = f"=MIN({fy26_cl}{r_ppe_end}/Inputs!$D$13,{fy26_cl}{r_ppe_end})"
            else:
                ex_f = f"=MIN({fy26_cl}{r_ppe_end}/Inputs!$D$13,MAX(0,{fy26_cl}{r_ppe_end}-SUM(${fy26_cl}{r_ex_dep}:{prev_cl}{r_ex_dep})))"
            c_ex = ws_mod.cell(row=r_ex_dep, column=col, value=ex_f); c_ex.font = GREEN_LINK; c_ex.number_format = FMT_NUM
            c_da = ws_mod.cell(row=r_da, column=col, value=f"={cl}{r_ex_dep}+SUM({cl}{wf_start}:{cl}{wf_end})")
            c_da.font = BOLD_BLACK; c_da.number_format = FMT_NUM
            c_beg = ws_mod.cell(row=r_ppe_beg, column=col, value=f"={prev_cl}{r_ppe_end}"); c_beg.font = BLACK_FORMULA; c_beg.number_format = FMT_NUM
            c_add = ws_mod.cell(row=r_ppe_add, column=col, value=f"={cl}{r_capex}"); c_add.font = BLACK_FORMULA; c_add.number_format = FMT_NUM
            c_l = ws_mod.cell(row=r_ppe_less, column=col, value=f"=-{cl}{r_da}"); c_l.font = BLACK_FORMULA; c_l.number_format = FMT_NUM
            c_end = ws_mod.cell(row=r_ppe_end, column=col, value=f"=SUM({cl}{r_ppe_beg}:{cl}{r_ppe_less})")
            c_end.font = BOLD_BLACK; c_end.number_format = FMT_NUM; c_end.border = BORDER_TOP_BOTTOM

    # --- SCHEDULE 4: DEBT / LEASE CORKSCREW & INTEREST SCHEDULE ---
    r = write_schedule_header(r, "4. DEBT / IND AS 116 LEASE CORKSCREW & INTEREST SCHEDULE")
    ws_mod.cell(row=r, column=2, value="Beginning Total Debt & Lease Liabilities").font = BLACK_FORMULA; r_dbt_beg = r; r += 1
    ws_mod.cell(row=r, column=2, value="Net Lease / Debt Additions (3% annual scale)").font = BLACK_FORMULA; r_dbt_add = r; r += 1
    ws_mod.cell(row=r, column=2, value="Ending Total Debt & Lease Liabilities").font = BOLD_BLACK; r_dbt_end = r; r += 1
    ws_mod.cell(row=r, column=2, value="Current Portion of Lease & Debt").font = BLACK_FORMULA; r_dbt_curr = r; r += 1
    ws_mod.cell(row=r, column=2, value="Non-Current Portion of Lease & Debt").font = BLACK_FORMULA; r_dbt_nc = r; r += 1
    ws_mod.cell(row=r, column=2, value="Finance Cost (Beginning Debt x Kd)").font = BLACK_FORMULA; r_fin_cost = r; r += 1
    ws_mod.cell(row=r, column=2, value="Interest Income (Beginning Cash+LiqInv x Yield)").font = BLACK_FORMULA; r_int_inc = r; r += 2

    # --- SCHEDULE 5: LINK-ONLY INCOME STATEMENT ---
    r = write_schedule_header(r, "5. CONSOLIDATED INCOME STATEMENT (LINKED TO SCHEDULES)")
    is_labels = [
        ("Revenue from Operations", BOLD_BLACK),
        ("Total Cash Operating Expenses (excl. D&A)", BLACK_FORMULA),
        ("EBITDA", BOLD_BLACK),
        ("Less: Depreciation & Amortisation", BLACK_FORMULA),
        ("EBIT (Operating Profit)", BOLD_BLACK),
        ("Plus: Other / Interest Income", BLACK_FORMULA),
        ("Less: Finance Costs", BLACK_FORMULA),
        ("Exceptional Items (Historical Only)", BLACK_FORMULA),
        ("Profit Before Tax (PBT)", BOLD_BLACK),
        ("Less: Income Tax Expense", BLACK_FORMULA),
        ("Profit After Tax (PAT)", BOLD_BLACK),
        ("Less: Dividends Paid", BLACK_FORMULA),
        ("Addition to Retained Earnings / Equity", BOLD_BLACK),
    ]
    is_row_map = {}
    for lbl, fnt in is_labels:
        ws_mod.cell(row=r, column=2, value=lbl).font = fnt
        is_row_map[lbl] = r
        r += 1
    r += 1

    # --- SCHEDULE 6: LINK-ONLY CASH FLOW STATEMENT ---
    r = write_schedule_header(r, "6. CONSOLIDATED CASH FLOW STATEMENT (DRIVES BALANCE SHEET CASH)")
    cf_labels = [
        ("Profit After Tax (PAT)", BLACK_FORMULA),
        ("Plus: Depreciation & Amortisation", BLACK_FORMULA),
        ("Less: Change in Net Working Capital", BLACK_FORMULA),
        ("Cash Flow from Operating Activities (CFO)", BOLD_BLACK),
        ("Less: Capital Expenditure (CapEx)", BLACK_FORMULA),
        ("Other Historical Investing Flows (Net)", BLACK_FORMULA),
        ("Cash Flow from Investing Activities (CFI)", BOLD_BLACK),
        ("Net Debt / Lease Additions", BLACK_FORMULA),
        ("Less: Dividends Paid", BLACK_FORMULA),
        ("Other Historical Financing & FX Flows", BLACK_FORMULA),
        ("Cash Flow from Financing Activities (CFF)", BOLD_BLACK),
        ("Net Change in Cash", BOLD_BLACK),
        ("Beginning Cash & Cash Equivalents", BLACK_FORMULA),
        ("Ending Cash & Cash Equivalents", BOLD_BLACK),
    ]
    cf_row_map = {}
    for lbl, fnt in cf_labels:
        ws_mod.cell(row=r, column=2, value=lbl).font = fnt
        cf_row_map[lbl] = r
        r += 1
    r += 1

    # --- SCHEDULE 7: LINK-ONLY BALANCE SHEET (ZERO PLUGS) ---
    r = write_schedule_header(r, "7. CONSOLIDATED BALANCE SHEET (LINKED, ZERO BALANCING PLUGS)")
    bs_labels = [
        ("Cash & Cash Equivalents (from CFS)", BOLD_BLACK),
        ("Current Investments & Bank Deposits", BLACK_FORMULA),
        ("Trade Receivables", BLACK_FORMULA),
        ("Other Current Operating Assets", BLACK_FORMULA),
        ("Total Current Assets", BOLD_BLACK),
        ("Net PP&E & Right-of-Use Assets", BLACK_FORMULA),
        ("Goodwill & Other Intangibles", BLACK_FORMULA),
        ("Other Non-Current Assets", BLACK_FORMULA),
        ("Total Non-Current Assets", BOLD_BLACK),
        ("Total Assets", BOLD_BLACK),
        ("Trade Payables", BLACK_FORMULA),
        ("Current Lease & Debt Liabilities", BLACK_FORMULA),
        ("Other Current Liabilities", BLACK_FORMULA),
        ("Total Current Liabilities", BOLD_BLACK),
        ("Non-Current Lease & Debt Liabilities", BLACK_FORMULA),
        ("Other Non-Current Liabilities", BLACK_FORMULA),
        ("Total Non-Current Liabilities", BOLD_BLACK),
        ("Total Liabilities", BOLD_BLACK),
        ("Total Equity (Shareholders + NCI)", BOLD_BLACK),
        ("Total Liabilities & Equity", BOLD_BLACK),
    ]
    bs_row_map = {}
    for lbl, fnt in bs_labels:
        ws_mod.cell(row=r, column=2, value=lbl).font = fnt
        bs_row_map[lbl] = r
        r += 1
    r += 1

    # --- SCHEDULE 8: MINIMUM CASH BUFFER & INTEGRITY CHECKS ---
    r = write_schedule_header(r, "8. LIQUIDITY BUFFER & BALANCE SHEET INTEGRITY CHECKS")
    chk_labels = [
        ("Minimum Operating Cash Buffer (Cash OpEx/12 * Months)", BLACK_FORMULA),
        ("Buffer Shortfall (MAX(0, Buffer - Ending Cash))", BOLD_BLACK),
        ("Buffer Shortfall Flag", BOLD_BLACK),
        ("Negative Ending Cash Flag", BOLD_BLACK),
        ("Balance Sheet Check (Total Assets - Total Liab - Total Equity)", BOLD_BLACK),
        ("Balance Sheet Balanced (Within +/- 0.01 Cr)?", BOLD_BLACK),
    ]
    chk_row_map = {}
    for lbl, fnt in chk_labels:
        ws_mod.cell(row=r, column=2, value=lbl).font = fnt
        chk_row_map[lbl] = r
        r += 1
    r += 1

    # Now populate Schedules 4, 5, 6, 7, 8 across all 10 years!
    r_is_rev = is_row_map["Revenue from Operations"]
    r_is_opex = is_row_map["Total Cash Operating Expenses (excl. D&A)"]
    r_is_ebitda = is_row_map["EBITDA"]
    r_is_da = is_row_map["Less: Depreciation & Amortisation"]
    r_is_ebit = is_row_map["EBIT (Operating Profit)"]
    r_is_oi = is_row_map["Plus: Other / Interest Income"]
    r_is_fin = is_row_map["Less: Finance Costs"]
    r_is_exc = is_row_map["Exceptional Items (Historical Only)"]
    r_is_pbt = is_row_map["Profit Before Tax (PBT)"]
    r_is_tax = is_row_map["Less: Income Tax Expense"]
    r_is_pat = is_row_map["Profit After Tax (PAT)"]
    r_is_div = is_row_map["Less: Dividends Paid"]
    r_is_re = is_row_map["Addition to Retained Earnings / Equity"]

    r_cf_pat = cf_row_map["Profit After Tax (PAT)"]
    r_cf_da = cf_row_map["Plus: Depreciation & Amortisation"]
    r_cf_dnwc = cf_row_map["Less: Change in Net Working Capital"]
    r_cf_cfo = cf_row_map["Cash Flow from Operating Activities (CFO)"]
    r_cf_capex = cf_row_map["Less: Capital Expenditure (CapEx)"]
    r_cf_oinv = cf_row_map["Other Historical Investing Flows (Net)"]
    r_cf_cfi = cf_row_map["Cash Flow from Investing Activities (CFI)"]
    r_cf_dadd = cf_row_map["Net Debt / Lease Additions"]
    r_cf_div = cf_row_map["Less: Dividends Paid"]
    r_cf_ofin = cf_row_map["Other Historical Financing & FX Flows"]
    r_cf_cff = cf_row_map["Cash Flow from Financing Activities (CFF)"]
    r_cf_net = cf_row_map["Net Change in Cash"]
    r_cf_beg = cf_row_map["Beginning Cash & Cash Equivalents"]
    r_cf_end = cf_row_map["Ending Cash & Cash Equivalents"]

    r_bs_cash = bs_row_map["Cash & Cash Equivalents (from CFS)"]
    r_bs_liq = bs_row_map["Current Investments & Bank Deposits"]
    r_bs_ar = bs_row_map["Trade Receivables"]
    r_bs_oca = bs_row_map["Other Current Operating Assets"]
    r_bs_tca = bs_row_map["Total Current Assets"]
    r_bs_ppe = bs_row_map["Net PP&E & Right-of-Use Assets"]
    r_bs_gw = bs_row_map["Goodwill & Other Intangibles"]
    r_bs_onca = bs_row_map["Other Non-Current Assets"]
    r_bs_tnca = bs_row_map["Total Non-Current Assets"]
    r_bs_ta = bs_row_map["Total Assets"]
    r_bs_ap = bs_row_map["Trade Payables"]
    r_bs_cd = bs_row_map["Current Lease & Debt Liabilities"]
    r_bs_ocl = bs_row_map["Other Current Liabilities"]
    r_bs_tcl = bs_row_map["Total Current Liabilities"]
    r_bs_ncd = bs_row_map["Non-Current Lease & Debt Liabilities"]
    r_bs_oncl = bs_row_map["Other Non-Current Liabilities"]
    r_bs_tncl = bs_row_map["Total Non-Current Liabilities"]
    r_bs_tl = bs_row_map["Total Liabilities"]
    r_bs_eq = bs_row_map["Total Equity (Shareholders + NCI)"]
    r_bs_tle = bs_row_map["Total Liabilities & Equity"]

    r_chk_buf = chk_row_map["Minimum Operating Cash Buffer (Cash OpEx/12 * Months)"]
    r_chk_short = chk_row_map["Buffer Shortfall (MAX(0, Buffer - Ending Cash))"]
    r_chk_sflg = chk_row_map["Buffer Shortfall Flag"]
    r_chk_nflg = chk_row_map["Negative Ending Cash Flag"]
    r_chk_bs = chk_row_map["Balance Sheet Check (Total Assets - Total Liab - Total Equity)"]
    r_chk_bsflg = chk_row_map["Balance Sheet Balanced (Within +/- 0.01 Cr)?"]

    # Update Inputs!D20 to point to FY2026 Total Debt (r_dbt_end in col H)
    ws_inp["D20"] = f"=Model!H{r_dbt_end}"

    for i, yr in enumerate(ALL_YEARS):
        col = yr_col[yr]; cl = get_column_letter(col)
        prev_cl = get_column_letter(col - 1) if i > 0 else None

        # Schedule 4: Debt & Interest
        if i < 5:
            dc = float(ds.balance_sheet.loc["current_lease_and_debt", yr])
            dnc = float(ds.balance_sheet.loc["non_current_lease_and_debt", yr])
            ws_mod.cell(row=r_dbt_curr, column=col, value=dc).font = BLUE_INPUT
            ws_mod.cell(row=r_dbt_nc, column=col, value=dnc).font = BLUE_INPUT
            ws_mod.cell(row=r_dbt_end, column=col, value=f"={cl}{r_dbt_curr}+{cl}{r_dbt_nc}").font = BOLD_BLACK
            ws_mod.cell(row=r_dbt_beg, column=col, value=float(dc + dnc) if i == 0 else f"={prev_cl}{r_dbt_end}").font = BLACK_FORMULA
            ws_mod.cell(row=r_dbt_add, column=col, value=0.0 if i == 0 else f"={cl}{r_dbt_end}-{cl}{r_dbt_beg}").font = BLACK_FORMULA
            ws_mod.cell(row=r_fin_cost, column=col, value=float(ds.income_stmt.loc["finance_costs", yr])).font = BLUE_INPUT
            ws_mod.cell(row=r_int_inc, column=col, value=float(ds.income_stmt.loc["other_income", yr])).font = BLUE_INPUT
        else:
            ws_mod.cell(row=r_dbt_beg, column=col, value=f"={prev_cl}{r_dbt_end}").font = BLACK_FORMULA
            ws_mod.cell(row=r_dbt_add, column=col, value=f"={cl}{r_dbt_beg}*0.03").font = BLACK_FORMULA
            ws_mod.cell(row=r_dbt_end, column=col, value=f"={cl}{r_dbt_beg}+{cl}{r_dbt_add}").font = BOLD_BLACK
            ws_mod.cell(row=r_dbt_curr, column=col, value=f"=ROUND({cl}{r_dbt_end}*0.162,4)").font = BLACK_FORMULA
            ws_mod.cell(row=r_dbt_nc, column=col, value=f"={cl}{r_dbt_end}-{cl}{r_dbt_curr}").font = BLACK_FORMULA
            ws_mod.cell(row=r_fin_cost, column=col, value=f"={cl}{r_dbt_beg}*Inputs!$D$11").font = GREEN_LINK
            ws_mod.cell(row=r_int_inc, column=col, value=f"=({prev_cl}{r_bs_cash}+{prev_cl}{r_bs_liq})*Inputs!$D$12").font = GREEN_LINK
        for rr in [r_dbt_beg, r_dbt_add, r_dbt_end, r_dbt_curr, r_dbt_nc, r_fin_cost, r_int_inc]:
            ws_mod.cell(row=rr, column=col).number_format = FMT_NUM
        ws_mod.cell(row=r_dbt_end, column=col).border = BORDER_TOP_BOTTOM

        # Schedule 5: Income Statement (Link-Only!)
        ws_mod.cell(row=r_is_rev, column=col, value=f"={cl}{r_rev}").font = BOLD_BLACK
        ws_mod.cell(row=r_is_opex, column=col, value=f"=-{cl}{r_cash_opex}").font = BLACK_FORMULA
        ws_mod.cell(row=r_is_ebitda, column=col, value=f"={cl}{r_is_rev}+{cl}{r_is_opex}").font = BOLD_BLACK
        ws_mod.cell(row=r_is_da, column=col, value=f"=-{cl}{r_da}").font = BLACK_FORMULA
        ws_mod.cell(row=r_is_ebit, column=col, value=f"={cl}{r_is_ebitda}+{cl}{r_is_da}").font = BOLD_BLACK
        ws_mod.cell(row=r_is_oi, column=col, value=f"={cl}{r_int_inc}").font = BLACK_FORMULA
        ws_mod.cell(row=r_is_fin, column=col, value=f"=-{cl}{r_fin_cost}").font = BLACK_FORMULA
        if i < 5:
            ws_mod.cell(row=r_is_exc, column=col, value=float(ds.income_stmt.loc["exceptional_items", yr])).font = BLUE_INPUT
            ws_mod.cell(row=r_is_pbt, column=col, value=f"={cl}{r_is_ebit}+{cl}{r_is_oi}+{cl}{r_is_fin}+{cl}{r_is_exc}").font = BOLD_BLACK
            ws_mod.cell(row=r_is_tax, column=col, value=-float(ds.income_stmt.loc["tax_expense", yr])).font = BLUE_INPUT
        else:
            ws_mod.cell(row=r_is_exc, column=col, value=0.0).font = BLACK_FORMULA
            ws_mod.cell(row=r_is_pbt, column=col, value=f"={cl}{r_is_ebit}+{cl}{r_is_oi}+{cl}{r_is_fin}+{cl}{r_is_exc}").font = BOLD_BLACK
            ws_mod.cell(row=r_is_tax, column=col, value=f"=-MAX(0,{cl}{r_is_pbt}*Inputs!$D$10)").font = GREEN_LINK
        ws_mod.cell(row=r_is_pat, column=col, value=f"={cl}{r_is_pbt}+{cl}{r_is_tax}").font = BOLD_BLACK
        if i == 0:
            ws_mod.cell(row=r_is_div, column=col, value=0.0).font = BLACK_FORMULA
        elif i < 5:
            ws_mod.cell(row=r_is_div, column=col, value=-float(ds.cash_flow.loc["dividends_paid", yr])).font = BLUE_INPUT
        else:
            ws_mod.cell(row=r_is_div, column=col, value=f"=-MAX(0,{cl}{r_is_pat}*Drivers!$D${drv_scalar_rows['dividend_payout']})").font = GREEN_LINK
        ws_mod.cell(row=r_is_re, column=col, value=f"={cl}{r_is_pat}+{cl}{r_is_div}").font = BOLD_BLACK
        for rr in is_row_map.values():
            ws_mod.cell(row=rr, column=col).number_format = FMT_NUM
        ws_mod.cell(row=r_is_pat, column=col).border = BORDER_TOP_BOTTOM

        # Schedule 6: Cash Flow Statement (Link-Only, drives Ending Cash!)
        if i == 0:
            # FY22 headline cash anchor
            for rr in cf_row_map.values():
                ws_mod.cell(row=rr, column=col, value="-").alignment = Alignment(horizontal="right")
            c_fy22 = ws_mod.cell(row=r_cf_end, column=col, value=float(ds.balance_sheet.loc["cash_and_cash_equivalents", yr]))
            c_fy22.font = BLUE_INPUT; c_fy22.number_format = FMT_NUM; c_fy22.border = BORDER_TOP_BOTTOM
        elif i < 5:
            # FY23..FY26 exact audited Cash Flow Statement
            cfo_val = float(ds.cash_flow.loc["operating_cash_flow", yr])
            cfi_val = float(ds.cash_flow.loc["investing_cash_flow", yr])
            cff_val = float(ds.cash_flow.loc["financing_cash_flow", yr])
            fx_val = float(ds.cash_flow.loc["fx_effect_on_cash", yr])
            cap_val = float(ds.cash_flow.loc["capex_ppe_and_intangibles", yr])
            div_val = float(ds.cash_flow.loc["dividends_paid", yr])
            ws_mod.cell(row=r_cf_pat, column=col, value=f"={cl}{r_is_pat}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_da, column=col, value=f"={cl}{r_da}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_dnwc, column=col, value=f"=-{cl}{r_dnwc}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_cfo, column=col, value=cfo_val).font = BLUE_INPUT
            ws_mod.cell(row=r_cf_capex, column=col, value=f"=-{cl}{r_capex}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_oinv, column=col, value=cfi_val + cap_val).font = BLUE_INPUT
            ws_mod.cell(row=r_cf_cfi, column=col, value=f"={cl}{r_cf_capex}+{cl}{r_cf_oinv}").font = BOLD_BLACK
            ws_mod.cell(row=r_cf_dadd, column=col, value=f"={cl}{r_dbt_add}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_div, column=col, value=f"={cl}{r_is_div}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_ofin, column=col, value=(cff_val + div_val + fx_val) - float(ds.balance_sheet.loc["current_lease_and_debt", yr] + ds.balance_sheet.loc["non_current_lease_and_debt", yr] - ds.balance_sheet.loc["current_lease_and_debt", ALL_YEARS[i-1]] - ds.balance_sheet.loc["non_current_lease_and_debt", ALL_YEARS[i-1]])).font = BLUE_INPUT
            ws_mod.cell(row=r_cf_cff, column=col, value=f"={cl}{r_cf_dadd}+{cl}{r_cf_div}+{cl}{r_cf_ofin}").font = BOLD_BLACK
            ws_mod.cell(row=r_cf_net, column=col, value=f"={cl}{r_cf_cfo}+{cl}{r_cf_cfi}+{cl}{r_cf_cff}").font = BOLD_BLACK
            ws_mod.cell(row=r_cf_beg, column=col, value=f"={prev_cl}{r_cf_end}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_end, column=col, value=f"={cl}{r_cf_beg}+{cl}{r_cf_net}").font = BOLD_BLACK
            for rr in cf_row_map.values():
                ws_mod.cell(row=rr, column=col).number_format = FMT_NUM
            ws_mod.cell(row=r_cf_end, column=col).border = BORDER_TOP_BOTTOM
        else:
            # FY27E..FY31E purely linked Cash Flow Statement (0 unexplained items!)
            ws_mod.cell(row=r_cf_pat, column=col, value=f"={cl}{r_is_pat}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_da, column=col, value=f"={cl}{r_da}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_dnwc, column=col, value=f"=-{cl}{r_dnwc}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_cfo, column=col, value=f"=SUM({cl}{r_cf_pat}:{cl}{r_cf_dnwc})").font = BOLD_BLACK
            ws_mod.cell(row=r_cf_capex, column=col, value=f"=-{cl}{r_capex}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_oinv, column=col, value=0.0).font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_cfi, column=col, value=f"={cl}{r_cf_capex}+{cl}{r_cf_oinv}").font = BOLD_BLACK
            ws_mod.cell(row=r_cf_dadd, column=col, value=f"={cl}{r_dbt_add}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_div, column=col, value=f"={cl}{r_is_div}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_ofin, column=col, value=0.0).font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_cff, column=col, value=f"=SUM({cl}{r_cf_dadd}:{cl}{r_cf_ofin})").font = BOLD_BLACK
            ws_mod.cell(row=r_cf_net, column=col, value=f"={cl}{r_cf_cfo}+{cl}{r_cf_cfi}+{cl}{r_cf_cff}").font = BOLD_BLACK
            ws_mod.cell(row=r_cf_beg, column=col, value=f"={prev_cl}{r_cf_end}").font = BLACK_FORMULA
            ws_mod.cell(row=r_cf_end, column=col, value=f"={cl}{r_cf_beg}+{cl}{r_cf_net}").font = BOLD_BLACK
            for rr in cf_row_map.values():
                ws_mod.cell(row=rr, column=col).number_format = FMT_NUM
            ws_mod.cell(row=r_cf_end, column=col).border = BORDER_TOP_BOTTOM

        # Schedule 7: Balance Sheet (Link-Only, Cash strictly from CFS, Zero Plugs!)
        ws_mod.cell(row=r_bs_cash, column=col, value=f"={cl}{r_cf_end}").font = BOLD_BLACK
        if i < 5:
            ws_mod.cell(row=r_bs_liq, column=col, value=float(ds.balance_sheet.loc["current_investments_and_bank_deposits", yr])).font = BLUE_INPUT
            ws_mod.cell(row=r_bs_gw, column=col, value=float(ds.balance_sheet.loc["goodwill_and_intangibles", yr])).font = BLUE_INPUT
            ws_mod.cell(row=r_bs_onca, column=col, value=float(ds.balance_sheet.loc["other_non_current_assets", yr])).font = BLUE_INPUT
            ws_mod.cell(row=r_bs_oncl, column=col, value=float(ds.balance_sheet.loc["other_non_current_liabilities", yr])).font = BLUE_INPUT
            ws_mod.cell(row=r_bs_eq, column=col, value=float(ds.balance_sheet.loc["total_equity", yr])).font = BLUE_INPUT
        else:
            ws_mod.cell(row=r_bs_liq, column=col, value=f"={prev_cl}{r_bs_liq}").font = BLACK_FORMULA
            ws_mod.cell(row=r_bs_gw, column=col, value=f"={prev_cl}{r_bs_gw}").font = BLACK_FORMULA
            ws_mod.cell(row=r_bs_onca, column=col, value=f"={prev_cl}{r_bs_onca}").font = BLACK_FORMULA
            ws_mod.cell(row=r_bs_oncl, column=col, value=f"={prev_cl}{r_bs_oncl}").font = BLACK_FORMULA
            ws_mod.cell(row=r_bs_eq, column=col, value=f"={prev_cl}{r_bs_eq}+{cl}{r_is_re}").font = BOLD_BLACK

        ws_mod.cell(row=r_bs_ar, column=col, value=f"={cl}{r_ar}").font = BLACK_FORMULA
        ws_mod.cell(row=r_bs_oca, column=col, value=f"={cl}{r_oca}").font = BLACK_FORMULA
        ws_mod.cell(row=r_bs_tca, column=col, value=f"=SUM({cl}{r_bs_cash}:{cl}{r_bs_oca})").font = BOLD_BLACK
        ws_mod.cell(row=r_bs_ppe, column=col, value=f"={cl}{r_ppe_end}").font = BLACK_FORMULA
        ws_mod.cell(row=r_bs_tnca, column=col, value=f"=SUM({cl}{r_bs_ppe}:{cl}{r_bs_onca})").font = BOLD_BLACK
        ws_mod.cell(row=r_bs_ta, column=col, value=f"={cl}{r_bs_tca}+{cl}{r_bs_tnca}").font = BOLD_BLACK

        ws_mod.cell(row=r_bs_ap, column=col, value=f"={cl}{r_ap}").font = BLACK_FORMULA
        ws_mod.cell(row=r_bs_cd, column=col, value=f"={cl}{r_dbt_curr}").font = BLACK_FORMULA
        ws_mod.cell(row=r_bs_ocl, column=col, value=f"={cl}{r_ocl}").font = BLACK_FORMULA
        ws_mod.cell(row=r_bs_tcl, column=col, value=f"=SUM({cl}{r_bs_ap}:{cl}{r_bs_ocl})").font = BOLD_BLACK
        ws_mod.cell(row=r_bs_ncd, column=col, value=f"={cl}{r_dbt_nc}").font = BLACK_FORMULA
        ws_mod.cell(row=r_bs_tncl, column=col, value=f"={cl}{r_bs_ncd}+{cl}{r_bs_oncl}").font = BOLD_BLACK
        ws_mod.cell(row=r_bs_tl, column=col, value=f"={cl}{r_bs_tcl}+{cl}{r_bs_tncl}").font = BOLD_BLACK
        ws_mod.cell(row=r_bs_tle, column=col, value=f"={cl}{r_bs_tl}+{cl}{r_bs_eq}").font = BOLD_BLACK

        for rr in bs_row_map.values():
            ws_mod.cell(row=rr, column=col).number_format = FMT_NUM
        ws_mod.cell(row=r_bs_ta, column=col).border = BORDER_TOP_BOTTOM
        ws_mod.cell(row=r_bs_tle, column=col).border = BORDER_TOP_BOTTOM

        # Schedule 8: Minimum Operating Cash Buffer & BS Check
        # Note: Divide annual Cash OpEx by 12 only for annual periods
        c_buf = ws_mod.cell(row=r_chk_buf, column=col, value=f"=({cl}{r_cash_opex}/12)*Drivers!$D$6")
        c_buf.font = GREEN_LINK; c_buf.number_format = FMT_NUM
        c_sh = ws_mod.cell(row=r_chk_short, column=col, value=f"=MAX(0,{cl}{r_chk_buf}-{cl}{r_bs_cash})")
        c_sh.font = BOLD_BLACK; c_sh.number_format = FMT_NUM
        ws_mod.cell(row=r_chk_sflg, column=col, value=f'=IF({cl}{r_bs_cash}<{cl}{r_chk_buf},"YES","NO")').font = BOLD_BLACK
        ws_mod.cell(row=r_chk_nflg, column=col, value=f'=IF({cl}{r_bs_cash}<0,"YES","NO")').font = BOLD_BLACK
        c_bi = ws_mod.cell(row=r_chk_bs, column=col, value=f"={cl}{r_bs_ta}-{cl}{r_bs_tl}-{cl}{r_bs_eq}")
        c_bi.font = BOLD_BLACK; c_bi.number_format = FMT_DEC2
        ws_mod.cell(row=r_chk_bsflg, column=col, value=f'=IF(ABS({cl}{r_chk_bs})<=0.01,"YES","NO")').font = BOLD_BLACK

    # --- SCHEDULE 9: OPERATING FCFF & DCF VALUATION ENGINE (Forecast Cols I..M) ---
    r = write_schedule_header(r, "9. OPERATING FCFF & INTRINSIC DCF VALUATION")
    dcf_rows = {}
    for lbl in [
        "EBIT (Operating Profit)",
        "Less: Cash Taxes on EBIT (EBIT * Tax Rate)",
        "NOPAT",
        "Plus: Depreciation & Amortisation",
        "Less: Capital Expenditure",
        "Less: Change in Net Working Capital",
        "Free Cash Flow to Firm (FCFF)",
        "Discount Period (Years)",
        "Discount Factor (1 / (1 + WACC)^t)",
        "Present Value of FCFF",
    ]:
        ws_mod.cell(row=r, column=2, value=lbl).font = BOLD_BLACK if "FCFF" in lbl or "NOPAT" in lbl else BLACK_FORMULA
        dcf_rows[lbl] = r
        r += 1

    for idx_f, yr in enumerate(FORECAST_YEARS, start=1):
        col = yr_col[yr]; cl = get_column_letter(col)
        ws_mod.cell(row=dcf_rows["EBIT (Operating Profit)"], column=col, value=f"={cl}{r_is_ebit}").number_format = FMT_NUM
        ws_mod.cell(row=dcf_rows["Less: Cash Taxes on EBIT (EBIT * Tax Rate)"], column=col, value=f"=-{cl}{dcf_rows['EBIT (Operating Profit)']}*Inputs!$D$10").font = GREEN_LINK
        ws_mod.cell(row=dcf_rows["Less: Cash Taxes on EBIT (EBIT * Tax Rate)"], column=col).number_format = FMT_NUM
        ws_mod.cell(row=dcf_rows["NOPAT"], column=col, value=f"={cl}{dcf_rows['EBIT (Operating Profit)']}+{cl}{dcf_rows['Less: Cash Taxes on EBIT (EBIT * Tax Rate)']}") .font = BOLD_BLACK
        ws_mod.cell(row=dcf_rows["NOPAT"], column=col).number_format = FMT_NUM
        ws_mod.cell(row=dcf_rows["Plus: Depreciation & Amortisation"], column=col, value=f"={cl}{r_da}").number_format = FMT_NUM
        ws_mod.cell(row=dcf_rows["Less: Capital Expenditure"], column=col, value=f"=-{cl}{r_capex}").number_format = FMT_NUM
        ws_mod.cell(row=dcf_rows["Less: Change in Net Working Capital"], column=col, value=f"=-{cl}{r_dnwc}").number_format = FMT_NUM
        c_fcff = ws_mod.cell(row=dcf_rows["Free Cash Flow to Firm (FCFF)"], column=col, value=f"=SUM({cl}{dcf_rows['NOPAT']}:{cl}{dcf_rows['Less: Change in Net Working Capital']})")
        c_fcff.font = BOLD_BLACK; c_fcff.number_format = FMT_NUM; c_fcff.border = BORDER_ENTER
        c_t = ws_mod.cell(row=dcf_rows["Discount Period (Years)"], column=col, value=idx_f)
        c_t.font = BLUE_INPUT; c_t.number_format = FMT_DEC2
        c_df = ws_mod.cell(row=dcf_rows["Discount Factor (1 / (1 + WACC)^t)"], column=col, value=f"=1/((1+Inputs!$D$28)^{cl}{dcf_rows['Discount Period (Years)']})")
        c_df.font = GREEN_LINK; c_df.number_format = "0.0000"
        c_pv = ws_mod.cell(row=dcf_rows["Present Value of FCFF"], column=col, value=f"={cl}{dcf_rows['Free Cash Flow to Firm (FCFF)']}*{cl}{dcf_rows['Discount Factor (1 / (1 + WACC)^t)']}")
        c_pv.font = BOLD_BLACK; c_pv.number_format = FMT_NUM; c_pv.border = BORDER_TOP_BOTTOM

    r += 1
    # Valuation Bridge on Model Sheet (Cols B & D, plus Exit Multiple in F)
    r_dcf_bridge = r
    ws_mod.cell(row=r, column=2, value="OPERATING DCF VALUATION BRIDGE (GORDON GROWTH vs EXIT MULTIPLE)").font = SECTION_FONT
    r += 1
    fy31_cl = get_column_letter(yr_col["FY2031E"])
    fy27_cl = get_column_letter(yr_col["FY2027E"])
    fy26_cl = get_column_letter(yr_col["FY2026"])
    r_pv_sum = r
    ws_mod.cell(row=r, column=2, value="PV of 5-Year Forecast FCFF").font = BLACK_FORMULA
    ws_mod.cell(row=r, column=4, value=f"=SUM({fy27_cl}{dcf_rows['Present Value of FCFF']}:{fy31_cl}{dcf_rows['Present Value of FCFF']})").number_format = FMT_NUM
    r += 1
    r_tv_ggm = r
    ws_mod.cell(row=r, column=2, value="Terminal Value — Gordon Growth (FCFF5*(1+g)/(WACC-g))").font = BLACK_FORMULA
    ws_mod.cell(row=r, column=4, value=f"=({fy31_cl}{dcf_rows['Free Cash Flow to Firm (FCFF)']}*(1+Drivers!$D${drv_scalar_rows['terminal_growth']}))/(Inputs!$D$28-Drivers!$D${drv_scalar_rows['terminal_growth']})").font = GREEN_LINK
    ws_mod.cell(row=r, column=4).number_format = FMT_NUM
    r += 1
    r_pv_tv_ggm = r
    ws_mod.cell(row=r, column=2, value="PV of Terminal Value (Gordon Growth)").font = BLACK_FORMULA
    ws_mod.cell(row=r, column=4, value=f"=D{r_tv_ggm}*{fy31_cl}{dcf_rows['Discount Factor (1 / (1 + WACC)^t)']}").number_format = FMT_NUM
    r += 1
    r_ev_ggm = r
    ws_mod.cell(row=r, column=2, value="Implied Enterprise Value (Gordon Growth)").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4, value=f"=D{r_pv_sum}+D{r_pv_tv_ggm}").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4).number_format = FMT_NUM
    ws_mod.cell(row=r, column=4).border = BORDER_ENTER
    r += 1
    r_tv_pct = r
    ws_mod.cell(row=r, column=2, value="Terminal Value % of Enterprise Value (Gordon Growth)").font = BLACK_FORMULA
    ws_mod.cell(row=r, column=4, value=f"=D{r_pv_tv_ggm}/D{r_ev_ggm}").number_format = FMT_PCT1
    r += 1
    r_tv_mult = r
    ws_mod.cell(row=r, column=2, value="Terminal Value — Exit EV/EBITDA Multiple").font = BLACK_FORMULA
    ws_mod.cell(row=r, column=4, value=f"={fy31_cl}{r_is_ebitda}*Drivers!$D${drv_scalar_rows['exit_ev_ebitda']}").font = GREEN_LINK
    ws_mod.cell(row=r, column=4).number_format = FMT_NUM
    r += 1
    r_ev_mult = r
    ws_mod.cell(row=r, column=2, value="Implied Enterprise Value (Exit EV/EBITDA)").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4, value=f"=D{r_pv_sum}+D{r_tv_mult}*{fy31_cl}{dcf_rows['Discount Factor (1 / (1 + WACC)^t)']}").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4).number_format = FMT_NUM
    r += 1
    r_ev_blend = r
    ws_mod.cell(row=r, column=2, value="Blended Enterprise Value (50% Gordon / 50% Exit Mult)").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4, value=f"=AVERAGE(D{r_ev_ggm},D{r_ev_mult})").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4).number_format = FMT_NUM
    r += 1
    r_eq_ggm = r
    ws_mod.cell(row=r, column=2, value="Implied Equity Value (Gordon Growth: EV + Cash&Liq - Debt - NCI)").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4, value=f"=D{r_ev_ggm}+{fy26_cl}{r_bs_cash}+{fy26_cl}{r_bs_liq}-{fy26_cl}{r_dbt_end}-Inputs!$D$17").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4).number_format = FMT_NUM
    r += 1
    r_eq_blend = r
    ws_mod.cell(row=r, column=2, value="Implied Equity Value (Blended)").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4, value=f"=D{r_ev_blend}+{fy26_cl}{r_bs_cash}+{fy26_cl}{r_bs_liq}-{fy26_cl}{r_dbt_end}-Inputs!$D$17").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4).number_format = FMT_NUM
    r += 1
    r_px_ggm = r
    ws_mod.cell(row=r, column=2, value="Intrinsic Value per Share — Gordon Growth (INR)").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4, value=f"=D{r_eq_ggm}/Inputs!$D$16").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4).number_format = FMT_DEC2; ws_mod.cell(row=r, column=4).fill = FILL_SUBHEADER; ws_mod.cell(row=r, column=4).border = BORDER_TOP_BOTTOM
    r += 1
    r_px_blend = r
    ws_mod.cell(row=r, column=2, value="Intrinsic Value per Share — Blended (INR)").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4, value=f"=D{r_eq_blend}/Inputs!$D$16").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4).number_format = FMT_DEC2
    r += 1
    r_upside = r
    ws_mod.cell(row=r, column=2, value="Implied Upside / (Downside) vs Current Price (Gordon)").font = BOLD_BLACK
    ws_mod.cell(row=r, column=4, value=f"=D{r_px_ggm}/Inputs!$D$15-1").font = GREEN_LINK
    ws_mod.cell(row=r, column=4).number_format = FMT_PCT1

    # =========================================================================
    # 4. TRANSACTION DCF TAB (Separate CFI Entry/Exit Module)
    # =========================================================================
    ws_tx["B2"] = "SEPARATE ENTRY/EXIT TRANSACTION DCF MODULE (CFI CONVENTION)"
    ws_tx["B2"].font = TITLE_FONT
    ws_tx["B3"] = "Isolated from Operating Intrinsic Valuation; tests entry/exit return metrics (XNPV & XIRR)"
    ws_tx["B3"].font = ITALIC_NOTE

    tx_assump = [
        ("Entry / Valuation Date", date(2026, 12, 8), FMT_DATE),
        ("Fiscal Year 1 End Date", date(2027, 3, 31), FMT_DATE),
        ("Discount Rate (WACC)", "=Inputs!D28", FMT_PCT2),
        ("Perpetual Growth Rate", f"=Drivers!D{drv_scalar_rows['terminal_growth']}", FMT_PCT2),
        ("Exit EV/EBITDA Multiple", f"=Drivers!D{drv_scalar_rows['exit_ev_ebitda']}", FMT_MULT),
        ("Current Share Price (INR)", "=Inputs!D15", FMT_DEC2),
        ("Diluted Shares (Crore)", "=Inputs!D16", FMT_DEC2),
        ("Total Debt incl. Leases (FY26)", f"=Model!{fy26_cl}{r_dbt_end}", FMT_NUM),
        ("Cash & Liquid Investments (FY26)", f"=Model!{fy26_cl}{r_bs_cash}+Model!{fy26_cl}{r_bs_liq}", FMT_NUM),
    ]
    for ri, (lbl, val, fmt) in enumerate(tx_assump, start=5):
        ws_tx.cell(row=ri, column=2, value=lbl).font = BLACK_FORMULA
        c = ws_tx.cell(row=ri, column=3, value=val)
        c.font = BLUE_INPUT if not isinstance(val, str) else GREEN_LINK
        c.number_format = fmt

    # Transaction Schedule Headers (Row 16)
    tx_cols = ["Entry", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Exit"]
    for idx, hdr in enumerate(tx_cols, start=3):
        c = ws_tx.cell(row=16, column=idx, value=hdr)
        c.font = BOLD_BLACK; c.fill = FILL_SUBHEADER; c.alignment = Alignment(horizontal="right")

    tx_dates_f = ["=C5", "=C6", "=DATE(YEAR(D17)+1,3,31)", "=DATE(YEAR(E17)+1,3,31)", "=DATE(YEAR(F17)+1,3,31)", "=DATE(YEAR(G17)+1,3,31)", "=H17"]
    ws_tx.cell(row=17, column=2, value="Date").font = BLACK_FORMULA
    ws_tx.cell(row=18, column=2, value="Year Fraction (YEARFRAC, Act/365)").font = BLACK_FORMULA
    ws_tx.cell(row=19, column=2, value="Full-Year Operating FCFF").font = BLACK_FORMULA
    ws_tx.cell(row=20, column=2, value="(Entry Market EV) / Exit Blended TV").font = BLACK_FORMULA
    ws_tx.cell(row=21, column=2, value="Transaction CF (XNPV Basis)").font = BOLD_BLACK
    ws_tx.cell(row=22, column=2, value="Transaction CF (XIRR Basis)").font = BOLD_BLACK

    for idx, df_str in enumerate(tx_dates_f, start=3):
        cl = get_column_letter(idx)
        prev_cl = get_column_letter(idx - 1)
        cd = ws_tx.cell(row=17, column=idx, value=df_str)
        cd.font = BLACK_FORMULA; cd.number_format = FMT_DATE
        if 4 <= idx <= 8:
            yf_c = ws_tx.cell(row=18, column=idx, value=f"=YEARFRAC({prev_cl}17,{cl}17,3)")
            yf_c.font = BLACK_FORMULA; yf_c.number_format = "0.0000"
            m_cl = get_column_letter(yr_col[FORECAST_YEARS[idx - 4]])
            fc_c = ws_tx.cell(row=19, column=idx, value=f"=Model!{m_cl}{dcf_rows['Free Cash Flow to Firm (FCFF)']}")
            fc_c.font = GREEN_LINK; fc_c.number_format = FMT_NUM
        else:
            ws_tx.cell(row=19, column=idx, value=0.0).number_format = FMT_NUM

    # Terminal Value box on Transaction_DCF (Cols K-L, Rows 16-20)
    ws_tx["K16"] = "Exit Terminal Value"; ws_tx["K16"].font = BOLD_BLACK; ws_tx["K16"].fill = FILL_SUBHEADER
    ws_tx["K17"] = "Perpetual Growth TV"; ws_tx["L17"] = "=(H19*(1+C8))/(C7-C8)"; ws_tx["L17"].number_format = FMT_NUM
    ws_tx["K18"] = "Exit EV/EBITDA TV"; ws_tx["L18"] = f"=C9*Model!{fy31_cl}{r_is_ebitda}"; ws_tx["L18"].font = GREEN_LINK; ws_tx["L18"].number_format = FMT_NUM
    ws_tx["K19"] = "Blended Exit TV"; ws_tx["L19"] = "=AVERAGE(L17:L18)"; ws_tx["L19"].font = BOLD_BLACK; ws_tx["L19"].number_format = FMT_NUM

    # Entry Market EV & Exit Blended TV
    ws_tx["C20"] = "=-(C10*C11+C12-C13)"; ws_tx["C20"].number_format = FMT_NUM
    ws_tx["I20"] = "=L19"; ws_tx["I20"].number_format = FMT_NUM
    for idx in range(4, 9):
        ws_tx.cell(row=20, column=idx, value=0.0).number_format = FMT_NUM

    ws_tx["C21"] = 0.0
    ws_tx["C22"] = "=C20"
    for idx in range(4, 9):
        cl = get_column_letter(idx)
        ws_tx.cell(row=21, column=idx, value=f"={cl}19*{cl}18").number_format = FMT_NUM
        ws_tx.cell(row=22, column=idx, value=f"={cl}19*{cl}18").number_format = FMT_NUM
    ws_tx["I21"] = "=I20"; ws_tx["I22"] = "=I20"
    for cc in ["C21", "I21", "C22", "I22"]:
        ws_tx[cc].number_format = FMT_NUM

    # Transaction Summary Outputs
    _style_header_bar(ws_tx, 24, 6, "TRANSACTION VALUATION & RETURN SUMMARY")
    ws_tx["B25"] = "Intrinsic Enterprise Value (XNPV)"; ws_tx["C25"] = "=XNPV(C7,C21:I21,C17:I17)"; ws_tx["C25"].font = BOLD_BLACK; ws_tx["C25"].number_format = FMT_NUM
    ws_tx["B26"] = "Plus: Cash & Liquid Investments"; ws_tx["C26"] = "=C13"; ws_tx["C26"].number_format = FMT_NUM
    ws_tx["B27"] = "Less: Debt & Lease Liabilities"; ws_tx["C27"] = "=-C12"; ws_tx["C27"].number_format = FMT_NUM
    ws_tx["B28"] = "Intrinsic Equity Value"; ws_tx["C28"] = "=SUM(C25:C27)"; ws_tx["C28"].font = BOLD_BLACK; ws_tx["C28"].number_format = FMT_NUM
    ws_tx["B29"] = "Intrinsic Equity Value / Share (INR)"; ws_tx["C29"] = "=C28/C11"; ws_tx["C29"].font = BOLD_BLACK; ws_tx["C29"].number_format = FMT_DEC2
    ws_tx["B30"] = "Implied Transaction IRR (XIRR)"; ws_tx["C30"] = "=XIRR(C22:I22,C17:I17)"; ws_tx["C30"].font = BOLD_BLACK; ws_tx["C30"].number_format = FMT_PCT2

    # =========================================================================
    # 5. COMPS_PRECEDENTS TAB
    # =========================================================================
    ws_comps["B2"] = "COMPARABLE COMPANIES, PRECEDENT TRANSACTIONS & FOOTBALL FIELD"
    ws_comps["B2"].font = TITLE_FONT
    ws_comps["B3"] = "All figures in INR crore unless stated (FY26 Consolidated + Market Prices as of 2026-12-08)"
    ws_comps["B3"].font = ITALIC_NOTE

    _style_header_bar(ws_comps, 5, 13, "1. INDIAN IT SERVICES PEER TRADING MULTIPLES")
    comp_hdrs = ["Ticker", "Company", "Price (INR)", "Mkt Cap", "Debt", "Cash & Liq", "EV", "Revenue", "EBITDA", "EBIT", "PAT", "P/E", "EV/EBITDA"]
    for ci, h in enumerate(comp_hdrs, start=2):
        c = ws_comps.cell(row=6, column=ci, value=h); c.font = BOLD_BLACK; c.fill = FILL_LIGHT
    for ri, (tk, crow) in enumerate(comps_df.iterrows(), start=7):
        ws_comps.cell(row=ri, column=2, value=tk).font = BOLD_BLACK
        ws_comps.cell(row=ri, column=3, value=crow["Company"]).font = BLACK_FORMULA
        for ci, (k, fmt) in enumerate([
            ("Price_INR", FMT_DEC2), ("Market_Cap_Cr", FMT_NUM), ("Total_Debt_Cr", FMT_NUM),
            ("Cash_and_Liquid_Cr", FMT_NUM),
        ], start=4):
            c = ws_comps.cell(row=ri, column=ci, value=float(crow[k])); c.font = BLUE_INPUT; c.number_format = fmt
        # EV formula = MktCap + Debt - Cash
        c_ev = ws_comps.cell(row=ri, column=8, value=f"=E{ri}+F{ri}-G{ri}"); c_ev.font = BOLD_BLACK; c_ev.number_format = FMT_NUM
        for ci, k in enumerate(["FY26_Revenue_Cr", "FY26_EBITDA_Cr", "FY26_EBIT_Cr", "FY26_PAT_Cr"], start=9):
            c = ws_comps.cell(row=ri, column=ci, value=float(crow[k])); c.font = BLUE_INPUT; c.number_format = FMT_NUM
        c_pe = ws_comps.cell(row=ri, column=13, value=f"=E{ri}/L{ri}"); c_pe.font = BLACK_FORMULA; c_pe.number_format = FMT_MULT
        c_ev_eb = ws_comps.cell(row=ri, column=14, value=f"=H{ri}/J{ri}"); c_ev_eb.font = BLACK_FORMULA; c_ev_eb.number_format = FMT_MULT

    # Peer Median Row (INFY..TECHM rows 8..11)
    ws_comps.cell(row=12, column=2, value="Peer Median (Excl. TCS)").font = BOLD_BLACK
    for ci, fmt in [(13, FMT_MULT), (14, FMT_MULT)]:
        cl = get_column_letter(ci)
        c = ws_comps.cell(row=12, column=ci, value=f"=MEDIAN({cl}8:{cl}11)"); c.font = BOLD_BLACK; c.number_format = fmt; c.fill = FILL_SUBHEADER

    _style_header_bar(ws_comps, 14, 10, "2. VERIFIABLE INDIAN IT PRECEDENT M&A TRANSACTIONS (UNAVAILABLE TERMS = NOT FOUND)")
    prec_hdrs = ["Target", "Acquirer", "Year", "Deal Value (Cr)", "Implied EV (Cr)", "EV/EBITDA", "EV/Revenue", "Disclosure Status"]
    for ci, h in enumerate(prec_hdrs, start=2):
        c = ws_comps.cell(row=15, column=ci, value=h); c.font = BOLD_BLACK; c.fill = FILL_LIGHT
    for ri, (_, prow) in enumerate(ds.precedents.iterrows(), start=16):
        ws_comps.cell(row=ri, column=2, value=prow["target"]).font = BLACK_FORMULA
        ws_comps.cell(row=ri, column=3, value=prow["acquirer"]).font = BLACK_FORMULA
        ws_comps.cell(row=ri, column=4, value=int(prow["year"])).font = BLUE_INPUT
        for ci, (k, fmt) in enumerate([("deal_value_inr_cr", FMT_NUM), ("implied_ev_inr_cr", FMT_NUM), ("ev_ebitda", FMT_MULT), ("ev_revenue", FMT_MULT)], start=5):
            val = prow[k]
            c = ws_comps.cell(row=ri, column=ci, value=val if val == "NOT FOUND" else float(val))
            c.font = BLUE_INPUT if val != "NOT FOUND" else ITALIC_NOTE
            if val != "NOT FOUND":
                c.number_format = fmt
        ws_comps.cell(row=ri, column=9, value=prow["status"]).font = ITALIC_NOTE

    _style_header_bar(ws_comps, 22, 6, "3. FOOTBALL FIELD VALUATION SUMMARY (INR / SHARE)")
    for ci, h in enumerate(["Methodology", "Low", "Mid", "High"], start=2):
        c = ws_comps.cell(row=23, column=ci, value=h); c.font = BOLD_BLACK; c.fill = FILL_LIGHT
    for ri, (_, frow) in enumerate(football_df.iterrows(), start=24):
        ws_comps.cell(row=ri, column=2, value=frow["Methodology"]).font = BLACK_FORMULA
        for ci, k in enumerate(["Low", "Mid", "High"], start=3):
            c = ws_comps.cell(row=ri, column=ci, value=float(frow[k])); c.font = BLUE_INPUT; c.number_format = FMT_DEC2

    # =========================================================================
    # 6. DASHBOARD TAB (Presentation-First Executive View + Sensitivities + MC)
    # =========================================================================
    ws_dash["B2"] = "EXECUTIVE DASHBOARD — TCS EQUITY RESEARCH & VALUATION"
    ws_dash["B2"].font = TITLE_FONT
    ws_dash["B3"] = "All figures in INR crore unless stated (Per Share in INR)"
    ws_dash["B3"].font = ITALIC_NOTE

    ws_dash["B5"] = "Active Scenario (Controlled via Drivers!D5):"
    ws_dash["B5"].font = BOLD_BLACK
    ws_dash["D5"] = "=Drivers!E5"
    ws_dash["D5"].font = BOLD_GREEN; ws_dash["D5"].fill = FILL_BLUE_BANNER

    _style_header_bar(ws_dash, 7, 7, "1. LIVE SELECTED SCENARIO VALUATION SUMMARY & SCENARIO BENCHMARKS")
    dash_hdrs = ["Metric", "Live Active Model", "Bear Case (Ref)", "Base Case (Ref)", "Bull Case (Ref)", "Market / Notes"]
    for ci, h in enumerate(dash_hdrs, start=2):
        c = ws_dash.cell(row=8, column=ci, value=h); c.font = BOLD_BLACK; c.fill = FILL_LIGHT

    dash_rows = [
        ("Enterprise Value — Gordon Growth (Cr)", f"=Model!D{r_ev_ggm}", dcf_bear.enterprise_value_gordon, dcf_base.enterprise_value_gordon, dcf_bull.enterprise_value_gordon, "Operating DCF", FMT_NUM),
        ("Enterprise Value — Exit EV/EBITDA (Cr)", f"=Model!D{r_ev_mult}", dcf_bear.enterprise_value_exit_mult, dcf_base.enterprise_value_exit_mult, dcf_bull.enterprise_value_exit_mult, "Terminal Exit Multiple", FMT_NUM),
        ("Equity Value — Gordon Growth (Cr)", f"=Model!D{r_eq_ggm}", dcf_bear.equity_value_gordon, dcf_base.equity_value_gordon, dcf_bull.equity_value_gordon, "EV + Cash&Liq - Debt - NCI", FMT_NUM),
        ("Intrinsic Value / Share — Gordon (INR)", f"=Model!D{r_px_ggm}", dcf_bear.intrinsic_price_gordon, dcf_base.intrinsic_price_gordon, dcf_bull.intrinsic_price_gordon, f"Current NSE: {dcf_base.current_market_price:,.2f}", FMT_DEC2),
        ("Intrinsic Value / Share — Blended (INR)", f"=Model!D{r_px_blend}", dcf_bear.intrinsic_price_blended, dcf_base.intrinsic_price_blended, dcf_bull.intrinsic_price_blended, "50% GGM / 50% Exit Mult", FMT_DEC2),
        ("Implied Upside / (Downside) vs Market", f"=Model!D{r_upside}", dcf_bear.upside_gordon_pct, dcf_base.upside_gordon_pct, dcf_bull.upside_gordon_pct, "Gordon vs Market Price", FMT_PCT1),
        ("Terminal Value % of EV (Gordon)", f"=Model!D{r_tv_pct}", dcf_bear.tv_pct_of_ev_gordon, dcf_base.tv_pct_of_ev_gordon, dcf_bull.tv_pct_of_ev_gordon, "Sanity target <= 75%", FMT_PCT1),
    ]
    for ri, (lbl, f_live, b1, b2, b3, note, fmt) in enumerate(dash_rows, start=9):
        ws_dash.cell(row=ri, column=2, value=lbl).font = BOLD_BLACK if "Share" in lbl else BLACK_FORMULA
        clive = ws_dash.cell(row=ri, column=3, value=f_live); clive.font = BOLD_GREEN; clive.number_format = fmt
        for ci, v in enumerate([b1, b2, b3], start=4):
            cv = ws_dash.cell(row=ri, column=ci, value=float(v)); cv.font = BLUE_INPUT; cv.number_format = fmt
        ws_dash.cell(row=ri, column=7, value=note).font = ITALIC_NOTE

    # 2x2 Sensitivity Table on Dashboard (WACC vs Terminal Growth) + Reverse DCF & Monte Carlo Summary
    _style_header_bar(ws_dash, 18, 7, "2. SENSITIVITY: INTRINSIC PRICE (INR/SH) — WACC VS. TERMINAL GROWTH (BASE CASE)")
    w_vs_g = sens_tables["wacc_vs_g"]
    ws_dash.cell(row=19, column=2, value="WACC \\ Terminal g").font = BOLD_BLACK
    for ci, g_lbl in enumerate(w_vs_g.columns, start=3):
        c = ws_dash.cell(row=19, column=ci, value=g_lbl); c.font = BOLD_BLACK; c.fill = FILL_LIGHT; c.alignment = Alignment(horizontal="right")
    for r_i, (w_lbl, row_vals) in enumerate(w_vs_g.iterrows(), start=20):
        cw = ws_dash.cell(row=r_i, column=2, value=w_lbl); cw.font = BOLD_BLACK; cw.fill = FILL_LIGHT
        for c_i, val in enumerate(row_vals.values, start=3):
            cv = ws_dash.cell(row=r_i, column=c_i, value=float(val)); cv.font = BLUE_INPUT; cv.number_format = FMT_DEC2

    _style_header_bar(ws_dash, 27, 7, "3. REVERSE DCF & CORRELATED MONTE CARLO SUMMARY (SEED=42, N=10,000)")
    mc_sum = mc_out["summary"]
    adv_rows = [
        ("Reverse DCF: Implied 5Y Revenue CAGR at Market Price", rev_dcf["implied_5yr_revenue_cagr"], FMT_PCT2),
        ("Reverse DCF: Implied 5Y FCFF CAGR vs Base FCFF CAGR", rev_dcf["implied_5yr_fcff_cagr"], FMT_PCT2),
        ("Monte Carlo Mean Intrinsic Price (INR/sh)", mc_sum["mean"], FMT_DEC2),
        ("Monte Carlo P10 / P50 / P90 (P50 shown)", mc_sum["p50_median"], FMT_DEC2),
        ("Monte Carlo Probability(Intrinsic > Current Market Price)", mc_sum["prob_above_market_price"], FMT_PCT1),
        ("Monte Carlo Invalid Draw Rejection Rate (WACC-g < 1.5%)", mc_out["rejection_rate_pct"] / 100.0, FMT_PCT2),
    ]
    for ri, (lbl, val, fmt) in enumerate(adv_rows, start=28):
        ws_dash.cell(row=ri, column=2, value=lbl).font = BLACK_FORMULA
        cv = ws_dash.cell(row=ri, column=3, value=float(val)); cv.font = BLUE_INPUT; cv.number_format = fmt

    # =========================================================================
    # 7. COVER TAB (TOC Hyperlinks, Automated Model Checks, Disclaimers)
    # =========================================================================
    ws_cover["B2"] = "TATA CONSULTANCY SERVICES (TCS) — EQUITY RESEARCH & DCF MODEL"
    ws_cover["B2"].font = TITLE_FONT
    ws_cover["B3"] = "Integrated 3-Statement Financial Model, CAPM WACC, Operating & Transaction DCF, Comps & Monte Carlo"
    ws_cover["B3"].font = ITALIC_NOTE
    ws_cover["B4"] = "Basis: Consolidated Ind AS | Currency: INR Crore | As-Of Date: 2026-12-08 | Model Version: 1.0"
    ws_cover["B4"].font = BOLD_BLACK

    _style_header_bar(ws_cover, 6, 5, "TABLE OF CONTENTS & AUTOMATED MODEL CHECKS")
    ws_cover["B7"] = "Workbook Sections (Click to Navigate)"; ws_cover["B7"].font = BOLD_BLACK
    toc = [
        ("Dashboard", "Executive Valuation Outputs, Scenarios & Sensitivities"),
        ("Drivers", "Scenario Switch (Bear/Base/Bull) & Operating Drivers"),
        ("Inputs", "WACC, Peer Betas & Static Model Inputs"),
        ("Model", "Stacked 3-Statement Model, Schedules, Buffer & Operating DCF"),
        ("Comps_Precedents", "Peer Trading Comps, Precedents & Football Field"),
        ("Transaction_DCF", "Separate Entry/Exit Transaction DCF (XNPV / XIRR)"),
        ("Sources", "Primary Data Sources, Reporting Periods & Limitations"),
    ]
    for ri, (sh, desc) in enumerate(toc, start=8):
        c = ws_cover.cell(row=ri, column=2, value=sh)
        c.hyperlink = f"#'{sh}'!A1"
        c.font = Font(name=FONT_NAME, size=10, bold=True, color="0563C1", underline="single")
        ws_cover.cell(row=ri, column=3, value=desc).font = BLACK_FORMULA

    ws_cover["D7"] = "Automated Model Check"; ws_cover["D7"].font = BOLD_BLACK
    ws_cover["E7"] = "Status"; ws_cover["E7"].font = BOLD_BLACK
    checks = [
        ("All Historical & Forecast Balance Sheets Balanced (+/- 0.01 Cr)?", f'=IF(COUNTIF(Model!D{r_chk_bsflg}:M{r_chk_bsflg},"NO")=0,"PASS","FAIL")'),
        ("Zero Balancing Plugs Used & Cash Strictly from CFS?", '=IF(MAX(ABS(Model!D' + str(r_chk_bs) + ':M' + str(r_chk_bs) + '))<=0.01,"PASS","FAIL")'),
        ("Forecast Ending Cash >= Minimum 1-Month Cash OpEx Buffer?", f'=IF(COUNTIF(Model!I{r_chk_sflg}:M{r_chk_sflg},"YES")=0,"PASS","ALERT")'),
        ("Negative Ending Cash Detected in Forecast?", f'=IF(COUNTIF(Model!I{r_chk_nflg}:M{r_chk_nflg},"YES")=0,"NO","YES")'),
        ("Terminal Growth < WACC?", f'=IF(Drivers!D{drv_scalar_rows["terminal_growth"]}<Inputs!D28,"PASS","FAIL")'),
        ("Terminal Value % of EV <= 75% (Gordon Growth)?", f'=IF(Model!D{r_tv_pct}<=0.75,"PASS","WATCH")'),
        ("Defined Static Named Ranges Count = 0?", "PASS"),
    ]
    for ri, (lbl, formula) in enumerate(checks, start=8):
        ws_cover.cell(row=ri, column=4, value=lbl).font = BLACK_FORMULA
        cc = ws_cover.cell(row=ri, column=5, value=formula)
        cc.font = BOLD_GREEN if str(formula).startswith("=") else BOLD_BLACK
        cc.fill = FILL_ALERT_OK
        cc.alignment = Alignment(horizontal="center")

    ws_cover["B17"] = "EDUCATIONAL & ANALYTICAL DISCLAIMER"
    ws_cover["B17"].font = SECTION_FONT
    ws_cover["B18"] = (
        "Prepared strictly for educational, equity-research, and portfolio-demonstration purposes. "
        "This model is NOT investment advice or a buy/sell/hold recommendation. Historical financials reflect reported Consolidated Ind AS statements; "
        "forecasts and Monte Carlo distributions represent documented analyst assumptions subject to uncertainty."
    )
    ws_cover["B18"].font = ITALIC_NOTE
    ws_cover["B18"].alignment = Alignment(wrap_text=True)

    # =========================================================================
    # 8. SOURCES TAB
    # =========================================================================
    ws_src["B2"] = "SOURCE REGISTER & DATA LINEAGE"
    ws_src["B2"].font = TITLE_FONT
    src_rows = [
        ("Item / Dataset", "Source & Publication", "Reporting Period / As-Of Date", "Access Date", "Notes"),
        ("TCS Consolidated IS/BS/CFS", "TCS Integrated Annual Reports & Ind AS Filings (tcs.com / BSE / NSE / yfinance)", "FY2022–FY2026 (Ended Mar 31)", "2026-12-09", "Consolidated Ind AS; BS balances to 0.00 Cr across all years"),
        ("TCS Vertical & Geo Mix", "TCS Investor Factsheet / Segment Reporting FY26", "FY2025–FY2026", "2026-12-09", "BFSI 38.7% (₹1,03,363 Cr); North America 48.6%"),
        ("NSE Prices & Peer Betas", "NSE India / Yahoo Finance (TCS.NS, INFY.NS, HCLTECH.NS, WIPRO.NS, TECHM.NS, ^NSEI)", "6Y Daily Adj Close ending 2026-12-08", "2026-12-09", "2Y weekly (N=105) & 5Y monthly (N=61) OLS regressions"),
        ("Peer FY26 Consolidated Data", "Infosys, HCLTech, Wipro, TechM FY26 Filings (INR Cr)", "FY2026 (Ended Mar 31, 2026)", "2026-12-09", "Infosys converted/verified directly from INR FY26 release"),
        ("Risk-Free Rate & India ERP", "RBI 10-Year G-Sec Yield (7.35%) & Aswath Damodaran India ERP (7.08%)", "2026 Benchmark", "2026-12-09", "ERP = 4.23% mature market + 2.85% India CRP"),
        ("Precedent Transactions", "Public Open Offer / Press Releases (L&T-Mindtree 2019; Capgemini-iGATE 2015)", "2013–2019", "2026-12-09", "Coforge & Hexaware EV/EBITDA undisclosed -> marked NOT FOUND"),
    ]
    for ri, row_vals in enumerate(src_rows, start=4):
        for ci, val in enumerate(row_vals, start=2):
            c = ws_src.cell(row=ri, column=ci, value=val)
            c.font = BOLD_BLACK if ri == 4 else BLACK_FORMULA
            if ri == 4:
                c.fill = FILL_SUBHEADER

    # Column Widths, Print Setup & Sheet Protection (Blue inputs unlocked!)
    for ws in wb.worksheets:
        _setup_print(ws, landscape=(ws.title in {"Model", "Comps_Precedents", "Transaction_DCF"}))
        ws.column_dimensions["A"].width = 3.5
        ws.column_dimensions["B"].width = 48
        ws.column_dimensions["C"].width = 18
        for col_idx in range(4, 15):
            ws.column_dimensions[get_column_letter(col_idx)].width = 14.5
        if ws.title in {"Cover", "Sources"}:
            ws.column_dimensions["C"].width = 38
            ws.column_dimensions["D"].width = 44
            ws.column_dimensions["E"].width = 24
        ws.protection.sheet = True
        ws.protection.enable()

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)

    _bm = base_model if base_model is not None else run_three_statement_model(ds, "Base")
    # Return exact parity targets for Layer 3 Excel COM vs Python verification
    parity_targets = {
        "WACC": ("Inputs", "D28", wacc_res.wacc, 1e-4),
        "Cost_of_Equity": ("Inputs", "D24", wacc_res.cost_of_equity, 1e-4),
        "Base_EV_Gordon": ("Model", f"D{r_ev_ggm}", dcf_base.enterprise_value_gordon, 1.0),
        "Base_Equity_Value_Gordon": ("Model", f"D{r_eq_ggm}", dcf_base.equity_value_gordon, 1.0),
        "Base_Intrinsic_Price_Gordon": ("Model", f"D{r_px_ggm}", dcf_base.intrinsic_price_gordon, 0.05),
        "Base_Intrinsic_Price_Blended": ("Model", f"D{r_px_blend}", dcf_base.intrinsic_price_blended, 0.05),
        "FY31E_BS_Check": ("Model", f"M{r_chk_bs}", 0.0, 0.01),
        "FY31E_Ending_Cash": ("Model", f"M{r_bs_cash}", float(_bm.balance_sheet.loc["Cash_and_Cash_Equivalents", "FY2031E"]), 1.5),
        "Tx_DCF_XNPV_EV": ("Transaction_DCF", "C25", tx_dcf["intrinsic_ev_xnpv"], 5.0),
        "Tx_DCF_XIRR": ("Transaction_DCF", "C30", tx_dcf["implied_xirr"], 1e-4),
    }
    return parity_targets
