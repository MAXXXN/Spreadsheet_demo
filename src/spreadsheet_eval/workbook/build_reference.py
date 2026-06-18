"""Build complete golden workbooks."""

from pathlib import Path

from spreadsheet_eval.specs.workbook_schema import WorkbookSpec
from spreadsheet_eval.generators.task_factory import build_three_statement_reference


def build_reference_workbook(spec: WorkbookSpec, output_path: Path) -> None:
    """Create reference.xlsx from a workbook spec."""
    if spec.template not in {
        "three_statement_dcf",
        "saas_cohort_model",
        "debt_schedule_covenant",
        "segment_forecast_fx",
        "comps_sensitivity_valuation",
        "three_statement_audit",
        "revenue_model_audit",
        "debt_model_audit",
        "working_capital_audit",
        "valuation_audit",
    }:
        raise ValueError(f"Unsupported workbook template: {spec.template}")
    build_three_statement_reference(output_path)
