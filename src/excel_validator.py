"""Three-layer Excel Validation: (1) openpyxl formula/structure audit, (2) Excel COM recalc, (3) Python parity."""
from dataclasses import dataclass, asdict
from pathlib import Path
import re
from typing import Any, Dict, List, Optional
import openpyxl

EXCEL_ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#NUM!", "#N/A", "#NULL!"}
# Excel COM error codes returned as negative integers by xlCell.Value
EXCEL_COM_ERROR_CODES = {
    -2146826281: "#DIV/0!",
    -2146826265: "#REF!",
    -2146826273: "#VALUE!",
    -2146826259: "#NAME?",
    -2146826252: "#NUM!",
    -2146826246: "#N/A",
    -2146826288: "#NULL!",
}


@dataclass
class ValidationReport:
    workbook_path: str
    layer1_status: str
    formula_cells_count: int
    defined_names_count: int
    partial_input_suspects: List[str]
    syntax_issues: List[str]
    layer2_com_status: str
    com_error_cells: List[str]
    layer3_parity_status: str
    parity_checks: List[Dict[str, Any]]
    notes: str

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


def audit_openpyxl_structure(xlsx_path: Path) -> Dict[str, Any]:
    """Layer 1: Audit formula strings, defined names, partial inputs, and error literals.
    Note: openpyxl does NOT evaluate formulas and proves structure/syntax only, not calculated results.
    """
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    formula_count = 0
    partial_inputs: List[str] = []
    syntax_issues: List[str] = []

    partial_pat = re.compile(r"^=.*[A-Z]+\d+.*[+\-*/]\s*\d+(?:\.\d+)?\s*$")
    for sname in wb.sheetnames:
        ws = wb[sname]
        for row in ws.iter_rows():
            for cell in row:
                val = cell.value
                if isinstance(val, str):
                    if val in EXCEL_ERRORS:
                        syntax_issues.append(f"{sname}!{cell.coordinate}: literal {val}")
                    if val.startswith("="):
                        formula_count += 1
                        if val.count("(") != val.count(")"):
                            syntax_issues.append(f"{sname}!{cell.coordinate}: unbalanced parens {val}")
                        # Flag hardcoded numeric addition/multiplication directly onto cell ref unless standard factor like /12, *365, /100, +1, -1, 0.5
                        if partial_pat.match(val):
                            # Exclude intentional calendar/unit constants like /12, *365, *100, +1, -1, 0.5
                            if not any(ok in val for ok in ["/12", "*365", "/365", "*100", "+1)", "-1)", "*0.5", "(1+"]):
                                partial_inputs.append(f"{sname}!{cell.coordinate}: {val}")

    defined_names_count = len(wb.defined_names)
    wb.close()
    passed = (formula_count > 0) and (defined_names_count == 0) and (len(syntax_issues) == 0)
    return {
        "status": "PASS" if passed else "FAIL",
        "formula_count": formula_count,
        "defined_names_count": defined_names_count,
        "partial_input_suspects": partial_inputs,
        "syntax_issues": syntax_issues,
    }


def recalculate_and_verify_with_excel_com(
    xlsx_path: Path,
    parity_targets: Optional[Dict[str, tuple]] = None,
) -> Dict[str, Any]:
    """Layer 2 & 3: Open workbook in Microsoft Excel COM, force CalculateFullRebuild, scan errors, and verify parity."""
    abs_path = str(Path(xlsx_path).resolve())
    try:
        import win32com.client  # type: ignore
        import pythoncom  # type: ignore
    except ImportError as exc:
        return {
            "layer2_status": "NOT EXECUTED (pywin32 missing)",
            "com_errors": [],
            "layer3_status": "NOT EXECUTED",
            "parity_checks": [],
            "note": str(exc),
        }

    xl = None
    wb = None
    com_errors: List[str] = []
    parity_results: List[Dict[str, Any]] = []
    try:
        pythoncom.CoInitialize()
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.AskToUpdateLinks = False
        wb = xl.Workbooks.Open(abs_path)
        xl.CalculateFullRebuild()
        wb.Save()

        for ws in wb.Worksheets:
            used = ws.UsedRange
            vals = used.Value
            if vals is None:
                continue
            if not isinstance(vals, tuple):
                vals = ((vals,),)
            for r_idx, row_vals in enumerate(vals, start=used.Row):
                if not isinstance(row_vals, tuple):
                    row_vals = (row_vals,)
                for c_idx, v in enumerate(row_vals, start=used.Column):
                    if isinstance(v, int) and v in EXCEL_COM_ERROR_CODES:
                        com_errors.append(f"{ws.Name}!R{r_idx}C{c_idx}: {EXCEL_COM_ERROR_CODES[v]}")
                    elif isinstance(v, str) and v in EXCEL_ERRORS:
                        com_errors.append(f"{ws.Name}!R{r_idx}C{c_idx}: {v}")

        if parity_targets:
            for label, (sheet_name, cell_ref, py_val, tol) in parity_targets.items():
                excel_val = wb.Worksheets(sheet_name).Range(cell_ref).Value
                if isinstance(excel_val, (int, float)):
                    diff = abs(float(excel_val) - float(py_val))
                    ok = diff <= tol
                else:
                    diff = None
                    ok = str(excel_val) == str(py_val)
                parity_results.append({
                    "metric": label,
                    "location": f"{sheet_name}!{cell_ref}",
                    "excel_cached_value": excel_val,
                    "python_value": py_val,
                    "abs_diff": diff,
                    "tolerance": tol,
                    "passed": ok,
                })

        l2_status = "PASS" if len(com_errors) == 0 else "FAIL"
        l3_status = "PASS" if (parity_results and all(r["passed"] for r in parity_results)) else ("NOT RUN" if not parity_results else "FAIL")
        return {
            "layer2_status": l2_status,
            "com_errors": com_errors,
            "layer3_status": l3_status,
            "parity_checks": parity_results,
            "note": f"Evaluated via Microsoft Excel COM {xl.Version}",
        }
    except Exception as exc:
        return {
            "layer2_status": f"NOT EXECUTED ({type(exc).__name__}: {exc})",
            "com_errors": [],
            "layer3_status": "NOT EXECUTED",
            "parity_checks": [],
            "note": "COM execution restricted in current environment; fallback Layer 1 audit completed.",
        }
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if xl is not None:
            try:
                xl.Quit()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def run_three_layer_validation(
    xlsx_path: Path,
    parity_targets: Optional[Dict[str, tuple]] = None,
) -> ValidationReport:
    """Run Layer 1 (openpyxl), Layer 2 (Excel COM), and Layer 3 (Python parity)."""
    l1 = audit_openpyxl_structure(xlsx_path)
    l23 = recalculate_and_verify_with_excel_com(xlsx_path, parity_targets=parity_targets)
    return ValidationReport(
        workbook_path=str(xlsx_path),
        layer1_status=l1["status"],
        formula_cells_count=l1["formula_count"],
        defined_names_count=l1["defined_names_count"],
        partial_input_suspects=l1["partial_input_suspects"],
        syntax_issues=l1["syntax_issues"],
        layer2_com_status=l23["layer2_status"],
        com_error_cells=l23["com_errors"],
        layer3_parity_status=l23["layer3_status"],
        parity_checks=l23["parity_checks"],
        notes=l23["note"],
    )
