"""Tests for integrated 3-statement model, balance-sheet integrity, and minimum cash buffer."""
import pytest

from src.data_loader import load_project1_data
from src.three_statement_model import run_three_statement_model


@pytest.mark.parametrize("scenario", ["Bear", "Base", "Bull"])
def test_three_statement_balances_without_plugs(scenario):
    ds = load_project1_data()
    out = run_three_statement_model(ds, scenario=scenario)
    max_imb = float(out.model_checks.loc["BS_Check_Assets_Minus_L_Minus_E"].abs().max())
    assert max_imb < 1e-4
    assert (out.model_checks.loc["BS_Balanced"] == "YES").all()
    assert (out.model_checks.loc["Cash_Ties_To_CFS"] == "YES").all()


def test_minimum_cash_buffer_formula_and_shortfall_trigger():
    ds = load_project1_data()
    out = run_three_statement_model(ds, scenario="Base", min_cash_buffer_months=1.0)
    for yr in out.cash_buffer_schedule.columns:
        rev = float(out.income_statement.loc["Revenue_from_Operations", yr])
        ebitda = float(out.income_statement.loc["EBITDA", yr])
        expected_buf = (rev - ebitda) / 12.0 * 1.0
        assert float(out.cash_buffer_schedule.loc["Minimum_Operating_Cash_Buffer", yr]) == pytest.approx(expected_buf, rel=1e-6)
        assert out.cash_buffer_schedule.loc["Buffer_Shortfall_Flag", yr] == "NO"
        assert out.cash_buffer_schedule.loc["Negative_Cash_Flag", yr] == "NO"

    stress = run_three_statement_model(
        ds,
        scenario="Bear",
        min_cash_buffer_months=6.0,
        custom_overrides={"dividend_payout": 2.5},
    )
    assert (stress.cash_buffer_schedule.loc["Buffer_Shortfall_Flag"] == "YES").any()
    assert (stress.cash_buffer_schedule.loc["Negative_Cash_Flag"] == "YES").any()
    assert float(stress.model_checks.loc["BS_Check_Assets_Minus_L_Minus_E"].abs().max()) < 1e-4
