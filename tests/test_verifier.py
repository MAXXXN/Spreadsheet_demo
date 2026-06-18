from __future__ import annotations

import json
import shutil
from argparse import Namespace
from pathlib import Path

import openpyxl
import pytest

from spreadsheet_eval.verifier.verify_task import (
    find_soffice,
    normalize_value,
    recalculate_in_place,
    verify,
)

ROOT = Path(__file__).resolve().parents[1]
TASK_IDS = sorted(
    path.name
    for path in (ROOT / "SpreadsheetEval").iterdir()
    if path.is_dir() and (path / "tests" / "manifest.json").exists()
)


def _task_dir(task_id: str) -> Path:
    return ROOT / "SpreadsheetEval" / task_id


def _paths(task_id: str, output_path: Path) -> Namespace:
    task_dir = _task_dir(task_id)
    return Namespace(
        input=task_dir / "environment" / "input.xlsx",
        reference=task_dir / "solution" / "reference.xlsx",
        output=output_path,
        manifest=task_dir / "tests" / "manifest.json",
        reward_file=output_path.parent / "reward.txt",
    )


def _manifest(task_id: str) -> dict:
    return json.loads((_task_dir(task_id) / "tests" / "manifest.json").read_text(encoding="utf-8"))


def _copy(path: Path, target: Path) -> Path:
    shutil.copy2(path, target)
    return target


def _first_edit_cell(task_id: str) -> tuple[str, str]:
    cell = _manifest(task_id)["edit_check_cells"][0]
    return cell["sheet"], cell["cell"]


def _requires_soffice() -> None:
    try:
        find_soffice()
    except FileNotFoundError as exc:
        pytest.skip(f"LibreOffice not installed: {exc}")


def test_normalization_rounds_numbers_and_dates() -> None:
    from datetime import date, datetime, time

    assert normalize_value(1.234) == 1.23
    assert normalize_value("1.235") == 1.24
    assert normalize_value("") is None
    assert normalize_value(None) is None
    assert normalize_value(date(2026, 6, 16)) == "2026-06-16"
    assert normalize_value(datetime(2026, 6, 16, 9, 30, 45)) == "2026-06-16"
    assert normalize_value(time(9, 30, 45)) == "09:30"


@pytest.mark.parametrize("task_id", TASK_IDS)
def test_reference_output_passes(task_id: str, tmp_path: Path) -> None:
    _requires_soffice()
    output = _copy(_task_dir(task_id) / "solution" / "reference.xlsx", tmp_path / "output.xlsx")

    reward, message = verify(_paths(task_id, output))

    assert reward == 1, message


@pytest.mark.parametrize("task_id", TASK_IDS)
def test_missing_output_fails(task_id: str, tmp_path: Path) -> None:
    reward, message = verify(_paths(task_id, tmp_path / "missing.xlsx"))

    assert reward == 0
    assert "Missing required files" in message


@pytest.mark.parametrize("task_id", TASK_IDS)
def test_noop_output_fails_changed_set(task_id: str, tmp_path: Path) -> None:
    output = _copy(_task_dir(task_id) / "environment" / "input.xlsx", tmp_path / "output.xlsx")

    reward, message = verify(_paths(task_id, output))

    assert reward == 0
    assert "Changed-set mismatch" in message


@pytest.mark.parametrize("task_id", TASK_IDS)
def test_missing_one_required_edit_fails_changed_set(task_id: str, tmp_path: Path) -> None:
    output = _copy(_task_dir(task_id) / "solution" / "reference.xlsx", tmp_path / "output.xlsx")
    input_wb = openpyxl.load_workbook(_task_dir(task_id) / "environment" / "input.xlsx", data_only=False)
    output_wb = openpyxl.load_workbook(output, data_only=False)
    sheet, cell = _first_edit_cell(task_id)
    output_wb[sheet][cell].value = input_wb[sheet][cell].value
    output_wb.save(output)

    reward, message = verify(_paths(task_id, output))

    assert reward == 0
    assert "Changed-set mismatch" in message
    assert "missing=" in message


@pytest.mark.parametrize("task_id", TASK_IDS)
def test_extra_edit_fails_changed_set(task_id: str, tmp_path: Path) -> None:
    output = _copy(_task_dir(task_id) / "solution" / "reference.xlsx", tmp_path / "output.xlsx")
    output_wb = openpyxl.load_workbook(output, data_only=False)
    output_wb["Assumptions"]["C2"].value = "__extra_edit__"
    output_wb.save(output)

    reward, message = verify(_paths(task_id, output))

    assert reward == 0
    assert "Changed-set mismatch" in message
    assert "extra=" in message


@pytest.mark.parametrize("task_id", TASK_IDS)
def test_wrong_value_with_correct_changed_set_fails_value_check(
    task_id: str, tmp_path: Path
) -> None:
    _requires_soffice()
    output = _copy(_task_dir(task_id) / "solution" / "reference.xlsx", tmp_path / "output.xlsx")
    output_wb = openpyxl.load_workbook(output, data_only=False)
    sheet, cell = _first_edit_cell(task_id)
    output_wb[sheet][cell].value = 999999
    output_wb.save(output)

    reward, message = verify(_paths(task_id, output))

    assert reward == 0
    assert "Value mismatch" in message


@pytest.mark.parametrize("task_id", TASK_IDS)
def test_hardcoded_current_values_fail_metamorphic_check(task_id: str, tmp_path: Path) -> None:
    _requires_soffice()
    task_dir = _task_dir(task_id)
    recalc_reference = _copy(task_dir / "solution" / "reference.xlsx", tmp_path / "reference_recalc.xlsx")
    recalculate_in_place(recalc_reference)

    output = _copy(task_dir / "environment" / "input.xlsx", tmp_path / "hardcoded_output.xlsx")
    value_wb = openpyxl.load_workbook(recalc_reference, data_only=True)
    output_wb = openpyxl.load_workbook(output, data_only=False)
    for item in _manifest(task_id)["edit_check_cells"]:
        output_wb[item["sheet"]][item["cell"]].value = value_wb[item["sheet"]][item["cell"]].value
    output_wb.save(output)

    reward, message = verify(_paths(task_id, output))

    assert reward == 0
    assert "Metamorphic test" in message
