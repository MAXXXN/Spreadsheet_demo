# Failure Analysis

This report is generated from local Harbor job artifacts.

## Job Summary

| Job | Agent | Trials | Exceptions | Mean |
| --- | --- | ---: | ---: | ---: |
| `jobs/2026-06-17__17-06-59` | `oracle` | 10 | 0 | 1.000 |
| `jobs/2026-06-17__17-09-52` | `nop` | 10 | 0 | 0.000 |
| `jobs/codex-gpt55-20260617-frontier-debian-retry` | `codex` | 10 | 0 | 0.000 |

## Difficulty Target

The strongest completed non-oracle run is `codex` on `gpt-5.5__SpreadsheetEval` with mean `0.000`. The `<= 0.2` target is **satisfied**.

## Failure Pattern Summary

| Pattern | Count |
| --- | ---: |
| changed-set mismatch | 9 |
| value mismatch | 1 |

## Non-Oracle Failures Or Errors

| Agent | Task | Reward | Message |
| --- | --- | ---: | --- |
| `codex` | `dbg_001_three_statement_audit` | 0.0 | Changed-set mismatch. extra=['Balance Sheet!B13', 'Balance Sheet!C13', 'Balance Sheet!D13', 'Balance Sheet!E13', 'Balance Sheet!F13', 'Balance Sheet!G13', 'Balance Sheet!H13', 'Sensitivity!B4', 'Sensitivity!B5', 'Sens... |
| `codex` | `dbg_002_revenue_model_audit` | 0.0 | Changed-set mismatch. extra=['Balance Sheet!B12', 'Balance Sheet!B13', 'Balance Sheet!C13', 'Balance Sheet!D13', 'Balance Sheet!E13', 'Balance Sheet!F13', 'Balance Sheet!G13', 'Balance Sheet!H13', 'Cash Flow!B10', 'Ca... |
| `codex` | `dbg_003_debt_model_audit` | 0.0 | Changed-set mismatch. extra=['Cash Flow!B12', 'Cash Flow!C12', 'Cash Flow!D12', 'Cash Flow!E12', 'Cash Flow!F12', 'Cash Flow!G12', 'Cash Flow!H12'] missing=['Cash Flow!B11', 'Cash Flow!C11', 'Cash Flow!D11', 'Cash Flo... |
| `codex` | `dbg_004_working_capital_audit` | 0.0 | Changed-set mismatch. extra=['Balance Sheet!B13', 'Balance Sheet!B6', 'Balance Sheet!C13', 'Balance Sheet!D13', 'Balance Sheet!E13', 'Balance Sheet!F13', 'Balance Sheet!G13', 'Balance Sheet!H13', 'Cash Flow!B7'] missi... |
| `codex` | `dbg_005_valuation_audit` | 0.0 | Changed-set mismatch. extra=[] missing=['DCF!B13'] expected_count=1015 actual_count=1014 |
| `codex` | `fm_001_three_statement_dcf` | 0.0 | Changed-set mismatch. extra=['DCF!B8', 'DCF!B9', 'DCF!C10', 'DCF!C11', 'DCF!C12', 'DCF!C13', 'DCF!C14', 'DCF!C15', 'DCF!C8', 'DCF!C9', 'DCF!D10', 'DCF!D11', 'DCF!D12', 'DCF!D13', 'DCF!D14', 'DCF!D15', 'DCF!D8', 'DCF!D... |
| `codex` | `fm_002_saas_cohort` | 0.0 | Changed-set mismatch. extra=['Balance Sheet!B13', 'Balance Sheet!C13', 'Balance Sheet!D13', 'Balance Sheet!E13', 'Balance Sheet!F13', 'Balance Sheet!G13', 'Balance Sheet!H13', 'DCF!C10', 'DCF!C11', 'DCF!C12', 'DCF!C13... |
| `codex` | `fm_003_debt_covenant` | 0.0 | Value mismatch at Balance Sheet!B5: reference=235.56, output=95.0 |
| `codex` | `fm_004_segment_fx` | 0.0 | Changed-set mismatch. extra=['DCF!B8', 'DCF!B9', 'DCF!C10', 'DCF!C11', 'DCF!C12', 'DCF!C13', 'DCF!C14', 'DCF!C15', 'DCF!C8', 'DCF!C9', 'DCF!D10', 'DCF!D11', 'DCF!D12', 'DCF!D13', 'DCF!D14', 'DCF!D15', 'DCF!D8', 'DCF!D... |
| `codex` | `fm_005_comps_sensitivity` | 0.0 | Changed-set mismatch. extra=['DCF!B8', 'DCF!B9', 'DCF!C10', 'DCF!C11', 'DCF!C12', 'DCF!C13', 'DCF!C14', 'DCF!C15', 'DCF!C8', 'DCF!C9', 'DCF!D10', 'DCF!D11', 'DCF!D12', 'DCF!D13', 'DCF!D14', 'DCF!D15', 'DCF!D8', 'DCF!D... |
