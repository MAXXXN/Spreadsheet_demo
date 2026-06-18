"""Deterministic SpreadsheetEval task factory.

The factory implements the benchmark construction method used by all generated
tasks:

1. build a complete business-rule-first reference workbook;
2. apply a deterministic task profile from seed/config;
3. derive the agent-facing input workbook through semantic degradation or
   root-cause error injection;
4. derive the verifier manifest from the exact input/reference diff.
"""

from __future__ import annotations

import json
import shutil
from datetime import date
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from spreadsheet_eval.specs.task_schema import TaskConfig
from spreadsheet_eval.workbook.cell_diff import diff_workbooks

YEARS = list(range(2024, 2031))
YEAR_COLUMNS = [get_column_letter(col) for col in range(2, 2 + len(YEARS))]


def generate_task(config: TaskConfig, task_dir: Path) -> str:
    """Generate a deterministic Harbor task from a task config.

    All tasks share the same verified three-statement/DCF workbook engine and
    diverge through task-specific profiles, semantic blanking, and root-cause
    error injection.
    """
    reference_path = task_dir / "solution" / "reference.xlsx"
    tests_reference_path = task_dir / "tests" / "reference.xlsx"
    input_path = task_dir / "environment" / "input.xlsx"

    build_three_statement_reference(reference_path)
    apply_task_profile(reference_path, config)
    apply_task_specific_workbook_family(reference_path, config)
    shutil.copy2(reference_path, tests_reference_path)

    if config.category == "Financial Modeling":
        create_financial_input(reference_path, input_path, config)
        instruction = financial_instruction(config)
    elif config.category == "Debugging":
        create_debugging_input(reference_path, input_path, config)
        instruction = debugging_instruction(config)
    else:
        raise ValueError(f"Generator does not support category {config.category}")

    manifest = build_manifest(config, input_path, reference_path)
    (task_dir / "tests" / "manifest.json").write_text(
        json.dumps(manifest, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    (task_dir / "instruction.md").write_text(instruction, encoding="utf-8")
    return instruction


def apply_task_profile(reference_path: Path, config: TaskConfig) -> None:
    """Apply deterministic profile differences so tasks are not clones."""
    wb = openpyxl.load_workbook(reference_path)
    seed_offset = (config.seed % 17) / 1000
    scale = 1 + (config.seed % 11) / 100

    assumptions = wb["Assumptions"]
    assumptions["C2"] = config.template
    for col in YEAR_COLUMNS:
        assumptions[f"{col}5"] = round(float(assumptions[f"{col}5"].value) + seed_offset, 4)
        assumptions[f"{col}6"] = round(float(assumptions[f"{col}6"].value) - seed_offset / 2, 4)

    revenue = wb["Revenue Build"]
    revenue["B5"] = round(float(revenue["B5"].value) * scale, 2)
    revenue["B6"] = round(float(revenue["B6"].value) * (1 + (config.seed % 7) / 100), 2)
    revenue["A1"] = _profile_title(config)

    checks = wb["Checks"]
    checks["A1"] = f"{_profile_title(config)} Checks"

    try:
        wb.calculation.calcMode = "auto"
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except AttributeError:
        pass

    wb.save(reference_path)


def apply_task_specific_workbook_family(reference_path: Path, config: TaskConfig) -> None:
    """Add template-specific workbook families for non-generic financial tasks."""
    wb = openpyxl.load_workbook(reference_path)
    if config.template == "saas_cohort_model":
        _ensure_sheet(wb, "SaaS Cohorts")
        _ensure_sheet(wb, "ARR Bridge")
        _build_saas_cohorts(wb["SaaS Cohorts"])
        _build_arr_bridge(wb["ARR Bridge"])
    elif config.template == "segment_forecast_fx":
        _ensure_sheet(wb, "Regional FX")
        _ensure_sheet(wb, "FX Translation")
        _build_regional_fx(wb["Regional FX"])
        _build_fx_translation(wb["FX Translation"])
    elif config.template == "comps_sensitivity_valuation":
        _ensure_sheet(wb, "Peer Comps")
        _ensure_sheet(wb, "Comps Valuation")
        _build_peer_comps(wb["Peer Comps"])
        _build_comps_valuation(wb["Comps Valuation"])

    for ws in wb.worksheets:
        ws.freeze_panes = "B4"
        ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width or 0, 28)
        for col in range(2, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = max(
                ws.column_dimensions[get_column_letter(col)].width or 0,
                13,
            )
    try:
        wb.calculation.calcMode = "auto"
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except AttributeError:
        pass
    wb.save(reference_path)


def _ensure_sheet(wb: openpyxl.Workbook, sheet_name: str) -> None:
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    wb.create_sheet(sheet_name)


def _profile_title(config: TaskConfig) -> str:
    titles = {
        "three_statement_dcf": "Three-Statement DCF Model",
        "saas_cohort_model": "SaaS Cohort Operating Model",
        "debt_schedule_covenant": "Debt Covenant Model",
        "segment_forecast_fx": "Segment FX Forecast Model",
        "comps_sensitivity_valuation": "Comps Sensitivity Valuation",
        "three_statement_audit": "Three-Statement Audit Model",
        "revenue_model_audit": "Revenue Audit Model",
        "debt_model_audit": "Debt Audit Model",
        "working_capital_audit": "Working Capital Audit Model",
        "valuation_audit": "Valuation Audit Model",
    }
    return titles.get(config.template, config.template.replace("_", " ").title())


def build_three_statement_reference(output_path: Path) -> None:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet in [
        "Assumptions",
        "Revenue Build",
        "Income Statement",
        "Balance Sheet",
        "Cash Flow",
        "Debt Schedule",
        "DCF",
        "Sensitivity",
        "Operating Detail",
        "Scenario Cases",
        "Checks",
    ]:
        wb.create_sheet(sheet)

    _build_assumptions(wb["Assumptions"])
    _build_revenue(wb["Revenue Build"])
    _build_income_statement(wb["Income Statement"])
    _build_cash_flow(wb["Cash Flow"])
    _build_debt_schedule(wb["Debt Schedule"])
    _build_balance_sheet(wb["Balance Sheet"])
    _build_dcf(wb["DCF"])
    _build_sensitivity(wb["Sensitivity"])
    _build_operating_detail(wb["Operating Detail"])
    _build_scenario_cases(wb["Scenario Cases"])
    _build_checks(wb["Checks"])

    for ws in wb.worksheets:
        ws.freeze_panes = "B4"
        ws.column_dimensions["A"].width = 28
        for col in YEAR_COLUMNS:
            ws.column_dimensions[col].width = 14
    try:
        wb.calculation.calcMode = "auto"
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except AttributeError:
        pass

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def _style_title(ws: openpyxl.worksheet.worksheet.Worksheet, title: str) -> None:
    ws["A1"] = title
    ws["A1"].font = Font(bold=True, size=14)
    fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in ws[3]:
        cell.fill = fill
        cell.font = Font(bold=True)


def _write_year_headers(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    ws["A3"] = "Metric"
    for col, year in zip(YEAR_COLUMNS, YEARS):
        ws[f"{col}3"] = year


def _build_assumptions(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Assumptions")
    ws["B2"] = "Selected Scenario"
    ws["C2"] = "Base"
    _write_year_headers(ws)
    rows: list[tuple[str, list[Any]]] = [
        ("Revenue Growth", [0.07, 0.075, 0.08, 0.076, 0.07, 0.064, 0.058]),
        ("Gross Margin", [0.58, 0.585, 0.59, 0.595, 0.60, 0.603, 0.606]),
        ("OpEx % Revenue", [0.31, 0.305, 0.30, 0.297, 0.294, 0.292, 0.29]),
        ("Tax Rate", [0.23, 0.23, 0.235, 0.235, 0.24, 0.24, 0.24]),
        ("D&A % Revenue", [0.055, 0.054, 0.053, 0.052, 0.051, 0.05, 0.05]),
        ("Capex % Revenue", [0.072, 0.071, 0.07, 0.068, 0.067, 0.066, 0.065]),
        ("NWC % Revenue", [0.115, 0.114, 0.113, 0.112, 0.111, 0.11, 0.109]),
        ("Interest Rate", [0.061, 0.062, 0.063, 0.063, 0.064, 0.064, 0.065]),
        ("WACC", [0.092, 0.092, 0.092, 0.092, 0.092, 0.092, 0.092]),
        ("Terminal Growth", [0.028, 0.028, 0.028, 0.028, 0.028, 0.028, 0.028]),
        ("Shares Outstanding", [82, 82, 82, 82, 82, 82, 82]),
        ("Opening Cash", [95, 95, 95, 95, 95, 95, 95]),
        ("Opening Debt", [420, 420, 420, 420, 420, 420, 420]),
        ("Model Date", [date(year, 12, 31) for year in YEARS]),
    ]
    for row_idx, (label, values) in enumerate(rows, start=5):
        ws[f"A{row_idx}"] = label
        for col, value in zip(YEAR_COLUMNS, values):
            ws[f"{col}{row_idx}"] = value
            if isinstance(value, float):
                ws[f"{col}{row_idx}"].number_format = "0.0%"
            if isinstance(value, date):
                ws[f"{col}{row_idx}"].number_format = "yyyy-mm-dd"


def _build_revenue(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Revenue Build")
    _write_year_headers(ws)
    ws["A5"] = "Product Revenue"
    ws["A6"] = "Service Revenue"
    ws["A7"] = "Total Revenue"
    ws["B5"] = 520
    ws["B6"] = 190
    for idx, col in enumerate(YEAR_COLUMNS):
        if col != "B":
            prev = YEAR_COLUMNS[idx - 1]
            ws[f"{col}5"] = f"={prev}5*(1+Assumptions!{col}5)"
            ws[f"{col}6"] = f"={prev}6*(1+Assumptions!{col}5*0.82)"
        ws[f"{col}7"] = f"={col}5+{col}6"


def _build_income_statement(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Income Statement")
    _write_year_headers(ws)
    labels = [
        "Revenue",
        "COGS",
        "Gross Profit",
        "Operating Expense",
        "EBITDA",
        "D&A",
        "EBIT",
        "Cash Tax",
        "Net Income",
    ]
    for row, label in enumerate(labels, start=5):
        ws[f"A{row}"] = label
    for col in YEAR_COLUMNS:
        ws[f"{col}5"] = f"='Revenue Build'!{col}7"
        ws[f"{col}6"] = f"=-{col}5*(1-Assumptions!{col}6)"
        ws[f"{col}7"] = f"={col}5+{col}6"
        ws[f"{col}8"] = f"=-{col}5*Assumptions!{col}7"
        ws[f"{col}9"] = f"={col}7+{col}8"
        ws[f"{col}10"] = f"=-{col}5*Assumptions!{col}9"
        ws[f"{col}11"] = f"={col}9+{col}10"
        ws[f"{col}12"] = f"=-MAX(0,{col}11)*Assumptions!{col}8"
        ws[f"{col}13"] = f"={col}11+{col}12"


def _build_cash_flow(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Cash Flow")
    _write_year_headers(ws)
    labels = [
        "Net Income",
        "D&A Addback",
        "Net Working Capital",
        "Change in NWC",
        "Capex",
        "FCFF",
        "Debt Repayment",
        "Cash Flow to Equity",
    ]
    for row, label in enumerate(labels, start=5):
        ws[f"A{row}"] = label
    for idx, col in enumerate(YEAR_COLUMNS):
        prev = YEAR_COLUMNS[idx - 1] if idx else None
        ws[f"{col}5"] = f"='Income Statement'!{col}13"
        ws[f"{col}6"] = f"=-'Income Statement'!{col}10"
        ws[f"{col}7"] = f"='Revenue Build'!{col}7*Assumptions!{col}11"
        if prev:
            ws[f"{col}8"] = f"=-({col}7-{prev}7)"
        else:
            ws[f"{col}8"] = f"=-({col}7-'Revenue Build'!{col}7*0.105)"
        ws[f"{col}9"] = f"=-'Revenue Build'!{col}7*Assumptions!{col}10"
        ws[f"{col}10"] = f"=SUM({col}5:{col}9)"
        ws[f"{col}11"] = f"='Debt Schedule'!{col}7"
        ws[f"{col}12"] = f"={col}10+{col}11"


def _build_debt_schedule(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Debt Schedule")
    _write_year_headers(ws)
    labels = ["Beginning Debt", "Interest Expense", "Mandatory Repayment", "Ending Debt"]
    for row, label in enumerate(labels, start=5):
        ws[f"A{row}"] = label
    for idx, col in enumerate(YEAR_COLUMNS):
        prev = YEAR_COLUMNS[idx - 1] if idx else None
        ws[f"{col}5"] = f"={prev}8" if prev else "=Assumptions!B17"
        ws[f"{col}6"] = f"=-{col}5*Assumptions!{col}12"
        ws[f"{col}7"] = f"=-MIN({col}5,MAX(0,'Cash Flow'!{col}10*0.25))"
        ws[f"{col}8"] = f"={col}5+{col}7"


def _build_balance_sheet(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Balance Sheet")
    _write_year_headers(ws)
    labels = [
        "Cash",
        "Accounts Receivable",
        "Inventory",
        "Net PP&E",
        "Total Assets",
        "Debt",
        "Accounts Payable",
        "Retained Earnings",
        "Equity",
        "Total Liabilities & Equity",
        "Balance Check",
    ]
    for row, label in enumerate(labels, start=5):
        ws[f"A{row}"] = label
    for idx, col in enumerate(YEAR_COLUMNS):
        prev = YEAR_COLUMNS[idx - 1] if idx else None
        ws[f"{col}5"] = f"={prev}5+'Cash Flow'!{col}12" if prev else "=Assumptions!B16+'Cash Flow'!B12"
        ws[f"{col}6"] = f"='Revenue Build'!{col}7*Assumptions!{col}11*0.42"
        ws[f"{col}7"] = f"='Revenue Build'!{col}7*Assumptions!{col}11*0.33"
        ws[f"{col}8"] = f"={prev}8-'Cash Flow'!{col}9+'Income Statement'!{col}10" if prev else "=310-'Cash Flow'!B9+'Income Statement'!B10"
        ws[f"{col}9"] = f"=SUM({col}5:{col}8)"
        ws[f"{col}10"] = f"='Debt Schedule'!{col}8"
        ws[f"{col}11"] = f"='Revenue Build'!{col}7*Assumptions!{col}11*0.25"
        ws[f"{col}12"] = f"={prev}12+'Income Statement'!{col}13" if prev else "=220+'Income Statement'!B13"
        ws[f"{col}13"] = f"=300+{col}12"
        ws[f"{col}14"] = f"=SUM({col}10:{col}13)"
        ws[f"{col}15"] = f"={col}9-{col}14"


def _build_dcf(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "DCF")
    _write_year_headers(ws)
    labels = [
        "FCFF",
        "Discount Factor",
        "PV of FCFF",
        "Terminal Value",
        "PV of Terminal Value",
        "Enterprise Value",
        "Net Debt",
        "Equity Value",
        "Implied Share Price",
        "Current Share Price",
        "Upside / Downside",
    ]
    for row, label in enumerate(labels, start=5):
        ws[f"A{row}"] = label
    for idx, col in enumerate(YEAR_COLUMNS, start=1):
        ws[f"{col}5"] = f"='Cash Flow'!{col}10"
        ws[f"{col}6"] = f"=1/(1+Assumptions!{col}13)^{idx}"
        ws[f"{col}7"] = f"={col}5*{col}6"
        ws[f"{col}8"] = f"={col}5*(1+Assumptions!{col}14)/(Assumptions!{col}13-Assumptions!{col}14)" if col == YEAR_COLUMNS[-1] else ""
        ws[f"{col}9"] = f"={col}8*{col}6" if col == YEAR_COLUMNS[-1] else ""
    ws["B10"] = f"=SUM(B7:H7)+{YEAR_COLUMNS[-1]}9"
    ws["B11"] = "='Debt Schedule'!H8-'Balance Sheet'!H5"
    ws["B12"] = "=B10-B11"
    ws["B13"] = "=B12/Assumptions!H15"
    ws["B14"] = 32
    ws["B15"] = "=B13/B14-1"


def _build_sensitivity(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Sensitivity")
    ws["A3"] = "Terminal Growth / WACC"
    for idx, value in enumerate([0.085, 0.09, 0.095, 0.10], start=2):
        ws.cell(row=3, column=idx).value = value
    for idx, value in enumerate([0.02, 0.025, 0.03, 0.035], start=4):
        ws.cell(row=idx, column=1).value = value
        for col_idx in range(2, 6):
            col_letter = get_column_letter(col_idx)
            ws.cell(row=idx, column=col_idx).value = (
                f"=DCF!$B$13*(1+($A{idx}-Assumptions!$H$14)*8-"
                f"({col_letter}$3-Assumptions!$H$13)*6)"
            )


OPERATING_SEGMENTS = [
    "Enterprise NA",
    "Enterprise EU",
    "Enterprise APAC",
    "SMB NA",
    "SMB EU",
    "SMB APAC",
    "Public Sector",
    "Strategic Accounts",
    "Channel Partners",
    "Digital Self-Serve",
]

OPERATING_METRICS = [
    "Bookings",
    "Renewal Revenue",
    "Expansion Revenue",
    "Gross Profit",
    "Support Cost",
    "Sales Expense",
    "Capex Need",
    "Working Capital",
]


def _segment_weight(index: int) -> float:
    weights = [0.18, 0.12, 0.10, 0.11, 0.08, 0.07, 0.09, 0.13, 0.07, 0.05]
    return weights[index % len(weights)]


def _operating_formula(col: str, segment_idx: int, metric: str) -> str:
    weight = _segment_weight(segment_idx)
    base = f"'Revenue Build'!{col}7*{weight}"
    if metric == "Bookings":
        return f"={base}*(1+Assumptions!{col}5)"
    if metric == "Renewal Revenue":
        return f"={base}*(1-Assumptions!{col}5*0.20)"
    if metric == "Expansion Revenue":
        return f"={base}*Assumptions!{col}5*1.50"
    if metric == "Gross Profit":
        return f"={base}*Assumptions!{col}6"
    if metric == "Support Cost":
        return f"=-{base}*(1-Assumptions!{col}6)*0.18"
    if metric == "Sales Expense":
        return f"=-{base}*Assumptions!{col}7*0.35"
    if metric == "Capex Need":
        return f"=-{base}*Assumptions!{col}10"
    if metric == "Working Capital":
        return f"={base}*Assumptions!{col}11"
    raise ValueError(f"Unknown operating metric: {metric}")


def _build_operating_detail(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Operating Detail")
    _write_year_headers(ws)
    row_idx = 5
    for segment_idx, segment in enumerate(OPERATING_SEGMENTS):
        for metric in OPERATING_METRICS:
            ws[f"A{row_idx}"] = f"{segment} - {metric}"
            for col in YEAR_COLUMNS:
                ws[f"{col}{row_idx}"] = _operating_formula(col, segment_idx, metric)
            row_idx += 1


SCENARIO_NAMES = [
    "Base Case",
    "Upside Demand",
    "Downside Demand",
    "FX Pressure",
    "Margin Expansion",
    "Margin Compression",
    "Debt Paydown",
    "High WACC",
    "Low WACC",
    "Terminal Bull",
    "Terminal Bear",
    "Working Capital Stress",
]

SCENARIO_METRICS = [
    "Revenue Index",
    "EBITDA Index",
    "FCFF Index",
    "Net Debt Index",
    "Implied Price",
]


def _scenario_formula(col: str, scenario_idx: int, metric: str) -> str:
    scenario_factor = 1 + (scenario_idx - 5) * 0.0125
    if metric == "Revenue Index":
        return f"='Revenue Build'!{col}7*{scenario_factor}*(1+Assumptions!{col}5)"
    if metric == "EBITDA Index":
        return f"='Income Statement'!{col}9*{scenario_factor}*Assumptions!{col}6"
    if metric == "FCFF Index":
        return f"='Cash Flow'!{col}10*{scenario_factor}/(1+Assumptions!{col}13)"
    if metric == "Net Debt Index":
        return f"=('Debt Schedule'!{col}8-'Balance Sheet'!{col}5)*{scenario_factor}"
    if metric == "Implied Price":
        return f"=DCF!$B$13*{scenario_factor}*(1+Assumptions!{col}14-Assumptions!{col}13)"
    raise ValueError(f"Unknown scenario metric: {metric}")


def _build_scenario_cases(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Scenario Cases")
    _write_year_headers(ws)
    row_idx = 5
    for scenario_idx, scenario in enumerate(SCENARIO_NAMES):
        for metric in SCENARIO_METRICS:
            ws[f"A{row_idx}"] = f"{scenario} - {metric}"
            for col in YEAR_COLUMNS:
                ws[f"{col}{row_idx}"] = _scenario_formula(col, scenario_idx, metric)
            row_idx += 1


MONTH_COLUMNS = [get_column_letter(col) for col in range(2, 14)]
MONTH_LABELS = [
    "Jan-24",
    "Feb-24",
    "Mar-24",
    "Apr-24",
    "May-24",
    "Jun-24",
    "Jul-24",
    "Aug-24",
    "Sep-24",
    "Oct-24",
    "Nov-24",
    "Dec-24",
]


def _write_month_headers(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    ws["A3"] = "Metric"
    for col, label in zip(MONTH_COLUMNS, MONTH_LABELS):
        ws[f"{col}3"] = label


def _build_saas_cohorts(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "SaaS Cohorts")
    _write_month_headers(ws)
    labels = {
        5: "New Logo ARR",
        6: "Monthly Logo Churn",
        7: "Monthly Expansion",
        8: "Monthly NRR",
        23: "Total Cohort ARR",
        24: "Logo Churn ARR",
        25: "Expansion ARR",
        26: "Ending ARR",
        27: "MRR",
        28: "Net Revenue Retention",
        29: "ARR Bridge Check",
    }
    for row, label in labels.items():
        ws[f"A{row}"] = label
    for idx, col in enumerate(MONTH_COLUMNS):
        seasonality = 1 + ((idx % 4) - 1.5) * 0.018
        ws[f"{col}5"] = f"='Revenue Build'!$B$7*0.16/12*{seasonality:.4f}"
        ws[f"{col}6"] = f"=0.0105+Assumptions!$B$5*0.018+{(idx % 3) * 0.0005:.4f}"
        ws[f"{col}7"] = f"=0.0075+Assumptions!$B$5*0.020+{(idx % 4) * 0.0004:.4f}"
        ws[f"{col}8"] = f"=1-{col}6+{col}7"

    for cohort_idx, row in enumerate(range(10, 22)):
        ws[f"A{row}"] = f"{MONTH_LABELS[cohort_idx]} Cohort ARR"
        for month_idx, col in enumerate(MONTH_COLUMNS):
            if month_idx < cohort_idx:
                ws[f"{col}{row}"] = 0
            elif month_idx == cohort_idx:
                ws[f"{col}{row}"] = f"={col}$5"
            else:
                previous = MONTH_COLUMNS[month_idx - 1]
                ws[f"{col}{row}"] = f"={previous}{row}*(1-{previous}$6+{previous}$7)"

    for idx, col in enumerate(MONTH_COLUMNS):
        previous = MONTH_COLUMNS[idx - 1] if idx else None
        ws[f"{col}23"] = f"=SUM({col}10:{col}21)"
        if previous:
            ws[f"{col}24"] = f"=-{previous}23*{col}6"
            ws[f"{col}25"] = f"={previous}23*{col}7"
            ws[f"{col}29"] = f"={col}26-({previous}26+{col}5+{col}24+{col}25)"
            ws[f"{col}28"] = f"=({previous}26+{col}24+{col}25)/{previous}26"
        else:
            ws[f"{col}24"] = 0
            ws[f"{col}25"] = 0
            ws[f"{col}29"] = 0
            ws[f"{col}28"] = f"={col}8"
        ws[f"{col}26"] = f"={col}23"
        ws[f"{col}27"] = f"={col}26/12"


def _build_arr_bridge(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "ARR Bridge")
    _write_year_headers(ws)
    labels = [
        "Beginning ARR",
        "New Logo ARR",
        "Churned ARR",
        "Expansion ARR",
        "Ending ARR",
        "MRR",
        "ARR Growth",
        "Net Revenue Retention",
    ]
    for row, label in enumerate(labels, start=5):
        ws[f"A{row}"] = label
    for idx, col in enumerate(YEAR_COLUMNS):
        previous = YEAR_COLUMNS[idx - 1] if idx else None
        if idx == 0:
            ws[f"{col}5"] = 0
            ws[f"{col}6"] = "=SUM('SaaS Cohorts'!B5:M5)"
            ws[f"{col}7"] = "=SUM('SaaS Cohorts'!B24:M24)"
            ws[f"{col}8"] = "=SUM('SaaS Cohorts'!B25:M25)"
            ws[f"{col}9"] = "='SaaS Cohorts'!M26"
            ws[f"{col}11"] = 0
            ws[f"{col}12"] = "='SaaS Cohorts'!M28"
        else:
            ws[f"{col}5"] = f"={previous}9"
            ws[f"{col}6"] = f"={previous}6*(1+Assumptions!{col}5)"
            ws[f"{col}7"] = f"=-{col}5*(0.105-Assumptions!{col}5*0.20)"
            ws[f"{col}8"] = f"={col}5*(0.115+Assumptions!{col}5*0.15)"
            ws[f"{col}9"] = f"={col}5+{col}6+{col}7+{col}8"
            ws[f"{col}11"] = f"={col}9/{previous}9-1"
            ws[f"{col}12"] = f"=({col}5+{col}7+{col}8)/{col}5"
        ws[f"{col}10"] = f"={col}9/12"


FX_REGIONS = [
    ("US", 0.42, 1.00),
    ("Europe", 0.25, 1.08),
    ("Japan", 0.13, 0.0068),
    ("UK", 0.12, 1.25),
    ("LATAM", 0.08, 0.18),
]


def _build_regional_fx(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Regional FX")
    _write_year_headers(ws)
    row_idx = 5
    for region_idx, (region, weight, base_rate) in enumerate(FX_REGIONS):
        labels = [
            "Local Currency Revenue",
            "FX Rate",
            "USD Revenue",
            "Constant Currency Revenue",
            "Translation Adjustment",
        ]
        for metric_idx, metric in enumerate(labels):
            row = row_idx + metric_idx
            ws[f"A{row}"] = f"{region} - {metric}"
            for col_idx, col in enumerate(YEAR_COLUMNS):
                fx_drift = 1 + (col_idx - 2) * 0.012 + region_idx * 0.002
                if metric == "Local Currency Revenue":
                    ws[f"{col}{row}"] = f"='Revenue Build'!{col}7*{weight:.4f}/{base_rate:.6f}"
                elif metric == "FX Rate":
                    ws[f"{col}{row}"] = f"={base_rate:.6f}*{fx_drift:.4f}"
                elif metric == "USD Revenue":
                    ws[f"{col}{row}"] = f"={col}{row_idx}*{col}{row_idx + 1}"
                elif metric == "Constant Currency Revenue":
                    ws[f"{col}{row}"] = f"={col}{row_idx}*{base_rate:.6f}"
                elif metric == "Translation Adjustment":
                    ws[f"{col}{row}"] = f"={col}{row_idx + 2}-{col}{row_idx + 3}"
        row_idx += len(labels)


def _build_fx_translation(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "FX Translation")
    _write_year_headers(ws)
    labels = [
        "Reported USD Revenue",
        "Constant Currency Revenue",
        "Translation Adjustment",
        "Reported Growth",
        "Constant Currency Growth",
        "Translated EBITDA",
        "Translated NWC",
        "CTA Reserve",
    ]
    for row, label in enumerate(labels, start=5):
        ws[f"A{row}"] = label
    usd_rows = [7, 12, 17, 22, 27]
    constant_rows = [8, 13, 18, 23, 28]
    adjustment_rows = [9, 14, 19, 24, 29]
    for idx, col in enumerate(YEAR_COLUMNS):
        previous = YEAR_COLUMNS[idx - 1] if idx else None
        ws[f"{col}5"] = "=" + "+".join(f"'Regional FX'!{col}{row}" for row in usd_rows)
        ws[f"{col}6"] = "=" + "+".join(f"'Regional FX'!{col}{row}" for row in constant_rows)
        ws[f"{col}7"] = "=" + "+".join(f"'Regional FX'!{col}{row}" for row in adjustment_rows)
        ws[f"{col}8"] = f"={col}5/{previous}5-1" if previous else 0
        ws[f"{col}9"] = f"={col}6/{previous}6-1" if previous else 0
        ws[f"{col}10"] = f"={col}5*(Assumptions!{col}6-Assumptions!{col}7)"
        ws[f"{col}11"] = f"={col}5*Assumptions!{col}11"
        ws[f"{col}12"] = f"={col}7*0.35"


PEER_ROWS = [
    ("ApexCloud", 4200, 350, 980, 245),
    ("Northstar SaaS", 3650, 280, 820, 198),
    ("Vector Data", 5100, 420, 1110, 302),
    ("HelioSoft", 2950, 190, 700, 154),
    ("Nimbus Systems", 6100, 510, 1325, 370),
    ("Cobalt Apps", 3380, 240, 760, 181),
    ("SignalWorks", 4550, 390, 990, 260),
    ("OrbitSuite", 2750, 160, 650, 138),
    ("Beacon AI", 6900, 730, 1480, 410),
    ("AtlasOps", 3900, 310, 890, 225),
]


def _build_peer_comps(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Peer Comps")
    headers = [
        "Peer",
        "Market Cap",
        "Net Debt",
        "Revenue",
        "EBITDA",
        "Enterprise Value",
        "EV/Revenue",
        "EV/EBITDA",
        "Include",
    ]
    for col_idx, header in enumerate(headers, start=1):
        ws.cell(row=3, column=col_idx).value = header
    for row_idx, (name, market_cap, net_debt, revenue, ebitda) in enumerate(PEER_ROWS, start=5):
        ws[f"A{row_idx}"] = name
        ws[f"B{row_idx}"] = market_cap
        ws[f"C{row_idx}"] = net_debt
        ws[f"D{row_idx}"] = revenue
        ws[f"E{row_idx}"] = ebitda
        ws[f"F{row_idx}"] = f"=B{row_idx}+C{row_idx}"
        ws[f"G{row_idx}"] = f"=F{row_idx}/D{row_idx}"
        ws[f"H{row_idx}"] = f"=F{row_idx}/E{row_idx}"
        ws[f"I{row_idx}"] = 1
    selector_rows = [
        ("Selected Percentile", 0.50, None),
        ("25th Percentile", "=PERCENTILE.INC(G5:G14,0.25)", "=PERCENTILE.INC(H5:H14,0.25)"),
        ("Median / 50th Percentile", "=PERCENTILE.INC(G5:G14,0.50)", "=PERCENTILE.INC(H5:H14,0.50)"),
        ("75th Percentile", "=PERCENTILE.INC(G5:G14,0.75)", "=PERCENTILE.INC(H5:H14,0.75)"),
        ("Selected EV/Revenue", "=PERCENTILE.INC(G5:G14,$C$16)", None),
        ("Selected EV/EBITDA", "=PERCENTILE.INC(H5:H14,$C$16)", None),
    ]
    ws["C15"] = "EV/Revenue"
    ws["D15"] = "EV/EBITDA"
    for row_idx, (label, ev_revenue, ev_ebitda) in enumerate(selector_rows, start=16):
        ws[f"B{row_idx}"] = label
        ws[f"C{row_idx}"] = ev_revenue
        if ev_ebitda is not None:
            ws[f"D{row_idx}"] = ev_ebitda


def _build_comps_valuation(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Comps Valuation")
    _write_year_headers(ws)
    labels = [
        "Revenue",
        "EBITDA",
        "Selected Percentile",
        "Selected EV/Revenue",
        "Selected EV/EBITDA",
        "EV from Revenue",
        "EV from EBITDA",
        "Selected Enterprise Value",
        "Net Debt",
        "Equity Value",
        "Shares",
        "Implied Share Price",
        "DCF Share Price",
        "Blended Share Price",
        "Upside / Downside",
    ]
    for row, label in enumerate(labels, start=5):
        ws[f"A{row}"] = label
    for col in YEAR_COLUMNS:
        ws[f"{col}5"] = f"='Revenue Build'!{col}7"
        ws[f"{col}6"] = f"='Income Statement'!{col}9"
        ws[f"{col}7"] = "='Peer Comps'!$C$16"
        ws[f"{col}8"] = "='Peer Comps'!$C$20"
        ws[f"{col}9"] = "='Peer Comps'!$C$21"
        ws[f"{col}10"] = f"={col}5*{col}8"
        ws[f"{col}11"] = f"={col}6*{col}9"
        ws[f"{col}12"] = f"=AVERAGE({col}10:{col}11)"
        ws[f"{col}13"] = f"='Debt Schedule'!{col}8-'Balance Sheet'!{col}5"
        ws[f"{col}14"] = f"={col}12-{col}13"
        ws[f"{col}15"] = f"=Assumptions!{col}15"
        ws[f"{col}16"] = f"={col}14/{col}15"
        ws[f"{col}17"] = "=DCF!$B$13"
        ws[f"{col}18"] = f"=AVERAGE({col}16,{col}17)"
        ws[f"{col}19"] = f"={col}18/DCF!$B$14-1"


def _build_checks(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    _style_title(ws, "Checks")
    _write_year_headers(ws)
    ws["A5"] = "Balance Sheet Check"
    ws["A6"] = "Debt Rolls Forward"
    ws["A7"] = "DCF Upside"
    for col in YEAR_COLUMNS:
        ws[f"{col}5"] = f"='Balance Sheet'!{col}15"
        ws[f"{col}6"] = f"='Debt Schedule'!{col}8-'Balance Sheet'!{col}10"
        ws[f"{col}7"] = "=DCF!$B$15"


MODULE_BLANK_RANGES: dict[str, dict[str, list[str]]] = {
    "debt_schedule_forecast": {"Debt Schedule": ["B5:H8"]},
    "fcff_bridge": {"Cash Flow": ["B8:H12"]},
    "terminal_value": {"DCF": ["B5:H15"]},
    "sensitivity_table": {"Sensitivity": ["B4:E7"]},
    "cohort_retention": {"Revenue Build": ["C5:H7"]},
    "mrr_bridge": {"Income Statement": ["C5:H13"]},
    "arr_forecast": {"Cash Flow": ["C7:H12"]},
    "expansion_sensitivity": {"DCF": ["B10:B15"], "Sensitivity": ["B4:E7"]},
    "debt_waterfall": {"Debt Schedule": ["B5:H8"]},
    "cash_sweep": {"Cash Flow": ["B10:H12"]},
    "interest_circularity": {"Balance Sheet": ["B10:H15"]},
    "covenant_dashboard": {"Checks": ["B5:H7"]},
    "regional_revenue": {"Revenue Build": ["C5:H7"]},
    "fx_translation": {"Income Statement": ["C5:H13"], "Balance Sheet": ["C5:H15"]},
    "consolidated_income_statement": {"Cash Flow": ["C5:H12"]},
    "scenario_bridge": {"DCF": ["B5:H15"], "Checks": ["C5:H7"]},
    "peer_multiples": {"Sensitivity": ["B3:E7"]},
    "median_selection": {"Checks": ["B7:H7"]},
    "percentile_selection": {"Peer Comps": ["B15:D21"]},
    "valuation_bridge": {"DCF": ["B5:H15"]},
    "two_way_sensitivity": {"Sensitivity": ["B3:E7"]},
    "monthly_cohorts": {"SaaS Cohorts": ["B5:M29"]},
    "arr_bridge": {"ARR Bridge": ["B5:H12"]},
    "regional_fx_model": {"Regional FX": ["B5:H29"]},
    "fx_translation_model": {"FX Translation": ["B5:H12"]},
    "peer_comps_table": {"Peer Comps": ["B5:I21"]},
    "comps_valuation_bridge": {"Comps Valuation": ["B5:H19"]},
    "operating_detail": {"Operating Detail": ["B5:H84"]},
    "scenario_cases": {"Scenario Cases": ["B5:H64"]},
}


def create_financial_input(reference_path: Path, input_path: Path, config: TaskConfig) -> None:
    shutil.copy2(reference_path, input_path)
    wb = openpyxl.load_workbook(input_path)
    blanks = blank_ranges_from_config(config)
    for sheet, ranges in blanks.items():
        ws = wb[sheet]
        for range_name in ranges:
            for row in ws[range_name]:
                for cell in row:
                    cell.value = None
    wb.save(input_path)


def blank_ranges_from_config(config: TaskConfig) -> dict[str, list[str]]:
    """Map semantic module names from config to concrete workbook ranges."""
    blank_modules = config.degradation.get("blank_modules", [])
    if not blank_modules:
        raise ValueError(f"No financial degradation modules for {config.task_id}")
    merged: dict[str, list[str]] = {}
    for module_name in blank_modules:
        module_ranges = MODULE_BLANK_RANGES.get(module_name)
        if module_ranges is None:
            raise ValueError(f"Unknown degradation module {module_name!r} for {config.task_id}")
        for sheet, ranges in module_ranges.items():
            merged.setdefault(sheet, [])
            for range_name in ranges:
                if range_name not in merged[sheet]:
                    merged[sheet].append(range_name)
    return merged


def create_debugging_input(reference_path: Path, input_path: Path, config: TaskConfig) -> None:
    shutil.copy2(reference_path, input_path)
    wb = openpyxl.load_workbook(input_path)
    injection = DEBUGGING_PROFILE_REGISTRY.get(config.template)
    if injection is None:
        raise ValueError(f"No debugging injection profile for {config.task_id}")
    injection(wb)

    wb.save(input_path)


def _previous_col(col: str) -> str:
    return YEAR_COLUMNS[YEAR_COLUMNS.index(col) - 1]


def _scale_formula_surface(
    workbook: openpyxl.Workbook,
    sheet_name: str,
    range_name: str,
    factor: float,
) -> None:
    ws = workbook[sheet_name]
    for row in ws[range_name]:
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.value = f"=({cell.value[1:]})*{factor}"


def _inject_large_audit_surface_errors(
    open_workbook: openpyxl.Workbook,
    operating_factor: float,
    scenario_factor: float,
) -> None:
    """Inject systematic root-cause errors across the large audit surfaces."""
    _scale_formula_surface(open_workbook, "Operating Detail", "B5:H84", operating_factor)
    _scale_formula_surface(open_workbook, "Scenario Cases", "B5:H64", scenario_factor)


def _inject_three_statement_audit_errors(open_workbook: openpyxl.Workbook) -> None:
    cf = open_workbook["Cash Flow"]
    for col in YEAR_COLUMNS:
        cf[f"{col}6"] = f"='Income Statement'!{col}10"

    ds = open_workbook["Debt Schedule"]
    for col in YEAR_COLUMNS[1:]:
        previous = _previous_col(col)
        ds[f"{col}6"] = f"=-{col}5*Assumptions!{previous}12"

    bs = open_workbook["Balance Sheet"]
    for col in YEAR_COLUMNS[1:]:
        previous = _previous_col(col)
        bs[f"{col}12"] = f"={previous}12"

    rb = open_workbook["Revenue Build"]
    for col in YEAR_COLUMNS[1:]:
        previous = _previous_col(col)
        rb[f"{col}5"] = f"={previous}5*(1+Assumptions!{previous}5)"

    dcf = open_workbook["DCF"]
    dcf["H8"] = "=H5*(1+Assumptions!B14)/(Assumptions!H13-Assumptions!B14)"
    _inject_large_audit_surface_errors(open_workbook, 1.0125, 0.9875)


def _inject_revenue_audit_errors(open_workbook: openpyxl.Workbook) -> None:
    rb = open_workbook["Revenue Build"]
    for col in YEAR_COLUMNS[1:]:
        previous = _previous_col(col)
        rb[f"{col}5"] = f"={previous}5*(1+Assumptions!{previous}5)"
        rb[f"{col}6"] = f"={previous}5*(1+Assumptions!{col}5*0.82)"
        rb[f"{col}7"] = f"=SUM({col}5:{col}6)+{previous}6*0.03"

    is_sheet = open_workbook["Income Statement"]
    for col in YEAR_COLUMNS:
        is_sheet[f"{col}5"] = f"='Revenue Build'!{col}5"
        is_sheet[f"{col}8"] = f"=-'Revenue Build'!{col}7*Assumptions!B7"

    cf = open_workbook["Cash Flow"]
    for col in YEAR_COLUMNS[1:]:
        previous = _previous_col(col)
        cf[f"{col}8"] = f"=-({col}7-{previous}7)+{previous}7*0.01"
    _inject_large_audit_surface_errors(open_workbook, 1.0175, 0.9825)


def _inject_debt_audit_errors(open_workbook: openpyxl.Workbook) -> None:
    ds = open_workbook["Debt Schedule"]
    for col in YEAR_COLUMNS:
        ds[f"{col}6"] = f"=-{col}8*Assumptions!{col}12"
        ds[f"{col}7"] = f"=MIN({col}5,MAX(0,'Cash Flow'!{col}10*0.25))"
        ds[f"{col}8"] = f"={col}5-{col}7"
    for col in YEAR_COLUMNS[1:]:
        ds[f"{col}5"] = "=B8"

    cf = open_workbook["Cash Flow"]
    for col in YEAR_COLUMNS:
        cf[f"{col}11"] = f"=-'Debt Schedule'!{col}7"

    dcf = open_workbook["DCF"]
    dcf["B11"] = "='Debt Schedule'!H8+'Balance Sheet'!H5"
    _inject_large_audit_surface_errors(open_workbook, 0.9925, 1.0225)


def _inject_working_capital_errors(open_workbook: openpyxl.Workbook) -> None:
    cf = open_workbook["Cash Flow"]
    for idx, col in enumerate(YEAR_COLUMNS):
        prev = YEAR_COLUMNS[idx - 1] if idx else None
        cf[f"{col}7"] = f"='Revenue Build'!{col}7*Assumptions!B11"
        if prev:
            cf[f"{col}8"] = f"={col}7-{prev}7"
        else:
            cf[f"{col}8"] = f"={col}7-'Revenue Build'!{col}7*0.105"
        cf[f"{col}10"] = f"=SUM({col}5:{col}9)+{col}8"

    bs = open_workbook["Balance Sheet"]
    for col in YEAR_COLUMNS:
        bs[f"{col}6"] = f"='Revenue Build'!{col}7*Assumptions!B11*0.42"
        bs[f"{col}7"] = f"='Revenue Build'!{col}7*Assumptions!{col}11*0.66"
        bs[f"{col}11"] = f"=-'Revenue Build'!{col}7*Assumptions!{col}11*0.25"
    _inject_large_audit_surface_errors(open_workbook, 0.985, 1.015)


def _inject_valuation_errors(open_workbook: openpyxl.Workbook) -> None:
    dcf = open_workbook["DCF"]
    for idx, col in enumerate(YEAR_COLUMNS, start=1):
        dcf[f"{col}6"] = f"=1/(1+Assumptions!B13)^{idx}"
        dcf[f"{col}7"] = f"={col}5/{col}6"
    dcf["H8"] = "=H5*(1+Assumptions!B14)/(Assumptions!B13-Assumptions!B14)"
    dcf["H9"] = "=H8/H6"
    dcf["B10"] = "=SUM(B7:H7)"
    dcf["B11"] = "='Debt Schedule'!H8+'Balance Sheet'!H5"
    dcf["B13"] = "=B12/Assumptions!B15"
    dcf["B15"] = "=B14/B13-1"

    sensitivity = open_workbook["Sensitivity"]
    for row_idx in range(4, 8):
        for col_idx in range(2, 6):
            col_letter = get_column_letter(col_idx)
            sensitivity.cell(row=row_idx, column=col_idx).value = (
                f"=DCF!$B$13*(1+($A{row_idx}-Assumptions!$B$14)*8-"
                f"({col_letter}$3-Assumptions!$B$13)*6)"
            )
    _inject_large_audit_surface_errors(open_workbook, 1.005, 1.03)


DEBUGGING_PROFILE_REGISTRY = {
    "three_statement_audit": _inject_three_statement_audit_errors,
    "revenue_model_audit": _inject_revenue_audit_errors,
    "debt_model_audit": _inject_debt_audit_errors,
    "working_capital_audit": _inject_working_capital_errors,
    "valuation_audit": _inject_valuation_errors,
}


def build_manifest(config: TaskConfig, input_path: Path, reference_path: Path) -> dict[str, Any]:
    edit_cells = [
        {"sheet": diff.sheet, "cell": diff.cell}
        for diff in sorted(diff_workbooks(input_path, reference_path), key=lambda item: (item.sheet, item.cell))
    ]
    reference_wb = openpyxl.load_workbook(reference_path, read_only=True)
    sheet_count = len(reference_wb.sheetnames)
    sheet_names = set(reference_wb.sheetnames)
    reference_wb.close()
    value_check_ranges = [
        {"sheet": "Revenue Build", "range": "B5:H7"},
        {"sheet": "Income Statement", "range": "B5:H13"},
        {"sheet": "Balance Sheet", "range": "B5:H15"},
        {"sheet": "Cash Flow", "range": "B5:H12"},
        {"sheet": "Debt Schedule", "range": "B5:H8"},
        {"sheet": "DCF", "range": "B5:H15"},
        {"sheet": "Sensitivity", "range": "B4:E7"},
        {"sheet": "Operating Detail", "range": "B5:H84"},
        {"sheet": "Scenario Cases", "range": "B5:H64"},
        {"sheet": "Checks", "range": "B5:H7"},
    ]
    for sheet, range_ref in [
        ("SaaS Cohorts", "B5:M29"),
        ("ARR Bridge", "B5:H12"),
        ("Regional FX", "B5:H29"),
        ("FX Translation", "B5:H12"),
        ("Peer Comps", "B5:I21"),
        ("Comps Valuation", "B5:H19"),
    ]:
        if sheet in sheet_names:
            value_check_ranges.append({"sheet": sheet, "range": range_ref})

    def task_specific_ranges(*items: tuple[str, str]) -> list[dict[str, str]]:
        return [
            {"sheet": sheet, "range": range_ref}
            for sheet, range_ref in items
            if sheet in sheet_names
        ]

    metamorphic_tests = [
        {
            "name": "revenue_growth_up_50bps",
            "patches": [
                {"sheet": "Assumptions", "cell": "C5", "operation": "add", "value": 0.005}
            ],
            "check_ranges": [
                {"sheet": "Revenue Build", "range": "C5:H7"},
                {"sheet": "Income Statement", "range": "C5:H13"},
                {"sheet": "Operating Detail", "range": "C5:H84"},
                {"sheet": "Scenario Cases", "range": "C5:H64"},
                {"sheet": "DCF", "range": "B10:B15"},
                *task_specific_ranges(
                    ("SaaS Cohorts", "C5:M29"),
                    ("ARR Bridge", "C5:H12"),
                    ("Regional FX", "C5:H29"),
                    ("FX Translation", "C5:H12"),
                    ("Comps Valuation", "C5:H19"),
                ),
            ],
        },
        {
            "name": "wacc_up_50bps",
            "patches": [
                {"sheet": "Assumptions", "cell": "C13", "operation": "add", "value": 0.005}
            ],
            "check_ranges": [
                {"sheet": "DCF", "range": "B5:H15"},
                {"sheet": "Sensitivity", "range": "B4:E7"},
                {"sheet": "Scenario Cases", "range": "C5:H64"},
                *task_specific_ranges(("Comps Valuation", "C17:H19")),
            ],
        },
        {
            "name": "terminal_growth_down_25bps",
            "patches": [
                {"sheet": "Assumptions", "cell": "C14", "operation": "add", "value": -0.0025}
            ],
            "check_ranges": [
                {"sheet": "DCF", "range": "B8:H15"},
                {"sheet": "Sensitivity", "range": "B4:E7"},
                {"sheet": "Scenario Cases", "range": "C5:H64"},
                *task_specific_ranges(("Comps Valuation", "C17:H19")),
            ],
        },
        {
            "name": "tax_nwc_debt_stress",
            "patches": [
                {"sheet": "Assumptions", "cell": "C8", "operation": "add", "value": 0.01},
                {"sheet": "Assumptions", "cell": "C11", "operation": "add", "value": 0.005},
                {"sheet": "Assumptions", "cell": "C12", "operation": "add", "value": 0.005},
            ],
            "check_ranges": [
                {"sheet": "Income Statement", "range": "C5:H13"},
                {"sheet": "Balance Sheet", "range": "C5:H15"},
                {"sheet": "Cash Flow", "range": "C5:H12"},
                {"sheet": "Debt Schedule", "range": "C5:H8"},
                {"sheet": "DCF", "range": "B10:B15"},
                {"sheet": "Operating Detail", "range": "C5:H84"},
                *task_specific_ranges(
                    ("FX Translation", "C10:H12"),
                    ("Comps Valuation", "C13:H19"),
                ),
            ],
        },
    ]
    return {
        "task_id": config.task_id,
        "category": config.category,
        "seed": config.seed,
        "template": config.template,
        "difficulty": {
            "sheet_count": sheet_count,
            "configured_sheet_count": config.difficulty.sheet_count,
            "target_edit_cells": config.difficulty.target_edit_cells,
            "root_errors": config.difficulty.root_errors,
            "metamorphic_tests": config.difficulty.metamorphic_tests,
            "actual_edit_cells": len(edit_cells),
        },
        "files": {
            "input": "environment/input.xlsx",
            "reference": "solution/reference.xlsx",
            "output": "/app/output.xlsx",
        },
        "edit_check_cells": edit_cells,
        "frozen_ranges": [
            {"sheet": "Assumptions", "range": "A1:H19"},
            {"sheet": "Revenue Build", "range": "A1:H7"},
        ],
        "value_check_ranges": value_check_ranges,
        "normalization": {
            "numeric_decimals": 2,
            "date_format": "iso_date",
            "blank_equivalence": ["", None],
        },
        "metamorphic_tests": metamorphic_tests,
    }


def financial_instruction(config: TaskConfig) -> str:
    focus = {
        "fm_001_three_statement_dcf": (
            "complete the Debt Schedule, Cash Flow, DCF, and Sensitivity modules"
        ),
        "fm_002_saas_cohort": (
            "rebuild the monthly cohort schedule, logo churn, NRR, ARR bridge, "
            "MRR/ARR flow-through, cash flow, valuation bridge, and expansion sensitivity"
        ),
        "fm_003_debt_covenant": (
            "complete the debt waterfall, repayment logic, balance sheet debt bridge, "
            "and covenant/check dashboard"
        ),
        "fm_004_segment_fx": (
            "complete the regional revenue build, local-currency FX translation, "
            "translation-adjustment bridge, translated income statement, balance sheet, "
            "cash flow, DCF, and checks"
        ),
        "fm_005_comps_sensitivity": (
            "complete the peer comps table, median/percentile multiple selection, "
            "EV/Revenue and EV/EBITDA valuation bridge, DCF outputs, and "
            "upside/downside checks"
        ),
    }[config.task_id]
    return f"""Complete the financial model in `/app/input.xlsx`.

Use the workbook's existing business rules and assumptions to {focus}, including
the Operating Detail and Scenario Cases sheets. Preserve the workbook structure
and do not overwrite assumption or historical input cells.

"""


def debugging_instruction(config: TaskConfig) -> str:
    focus = {
        "dbg_001_three_statement_audit": (
            "revenue build period references, cash flow addbacks, debt interest, "
            "retained earnings, and terminal value"
        ),
        "dbg_002_revenue_model_audit": (
            "segment revenue lookup logic, service revenue expansion, double-counted "
            "revenue, operating expense flow-through, and working-capital timing"
        ),
        "dbg_003_debt_model_audit": (
            "debt beginning balance roll-forward, interest basis, mandatory repayment, "
            "cash flow to equity, and net-debt bridge"
        ),
        "dbg_004_working_capital_audit": (
            "net working capital drivers, sign conventions, duplicated NWC impact, "
            "AR/inventory/AP formulas, and balance sheet checks"
        ),
        "dbg_005_valuation_audit": (
            "discount factors, terminal value, enterprise-value bridge, share-price "
            "calculation, and sensitivity table references"
        ),
    }[config.task_id]
    return f"""Audit and fix the workbook in `/app/input.xlsx`.

The model contains root-cause formula errors that affect {focus}, plus the
Operating Detail and Scenario Cases sheets. Repair the workbook so the model,
DCF, sensitivity table, and checks recalculate consistently. Preserve the
workbook structure and do not overwrite assumption cells.

"""
