"""Business-rooted error injection for Debugging tasks."""

import shutil
from pathlib import Path

import openpyxl

from spreadsheet_eval.generators.task_factory import DEBUGGING_PROFILE_REGISTRY

ERROR_ID_TO_TEMPLATE = {
    "cash_flow_depreciation_sign": "three_statement_audit",
    "retained_earnings_link_break": "three_statement_audit",
    "debt_interest_period_shift": "three_statement_audit",
    "terminal_growth_wrong_scenario": "three_statement_audit",
    "lookup_segment_mismatch": "revenue_model_audit",
    "period_shift": "revenue_model_audit",
    "double_count_expansion": "revenue_model_audit",
    "hardcoded_retention": "revenue_model_audit",
    "average_balance_formula_error": "debt_model_audit",
    "absolute_reference_drift": "debt_model_audit",
    "cash_sweep_priority_error": "debt_model_audit",
    "covenant_denominator_error": "debt_model_audit",
    "range_omits_year": "working_capital_audit",
    "subtotal_double_count": "working_capital_audit",
    "hardcoded_days_sales_outstanding": "working_capital_audit",
    "sign_convention_error": "working_capital_audit",
    "wacc_component_mismatch": "valuation_audit",
    "terminal_growth_wrong_case": "valuation_audit",
    "ev_to_equity_bridge_error": "valuation_audit",
    "sensitivity_table_offset": "valuation_audit",
}


def inject_errors(reference_path: Path, input_path: Path, error_ids: list[str]) -> None:
    """Inject root-cause errors into a workbook."""
    if not error_ids:
        raise ValueError("At least one error id is required")
    templates = {ERROR_ID_TO_TEMPLATE.get(error_id) for error_id in error_ids}
    if None in templates:
        unknown = [error_id for error_id in error_ids if error_id not in ERROR_ID_TO_TEMPLATE]
        raise ValueError(f"Unknown error ids: {unknown}")
    if len(templates) != 1:
        raise ValueError(f"Error ids span multiple debugging templates: {sorted(templates)}")
    template = next(iter(templates))
    injection = DEBUGGING_PROFILE_REGISTRY[template]

    shutil.copy2(reference_path, input_path)
    wb = openpyxl.load_workbook(input_path)
    injection(wb)
    wb.save(input_path)
