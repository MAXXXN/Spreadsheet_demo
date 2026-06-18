"""Self-contained Harbor verifier for SpreadsheetEval tasks."""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import tempfile
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", required=True, type=Path)
    parser.add_argument("--reference", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--manifest", required=True, type=Path)
    parser.add_argument("--reward-file", required=True, type=Path)
    return parser.parse_args()


def write_reward(path: Path, reward: int) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(f"{reward}\n", encoding="utf-8")


def normalize_value(value: Any, numeric_decimals: int = 2) -> Any:
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return round(float(value), numeric_decimals)
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.isoformat(timespec="minutes")
    if isinstance(value, str):
        stripped = value.strip()
        try:
            return round(float(stripped), numeric_decimals)
        except ValueError:
            return stripped
    return value


def direct_value(value: Any) -> Any:
    if isinstance(value, str) and value.startswith("="):
        return value.strip()
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.isoformat(timespec="minutes")
    if isinstance(value, str):
        return value.strip()
    return value


def cell_key(sheet: str, cell: str) -> str:
    return f"{sheet}!{cell}"


def diff_workbooks(left_path: Path, right_path: Path) -> set[str]:
    left = openpyxl.load_workbook(left_path, data_only=False)
    right = openpyxl.load_workbook(right_path, data_only=False)
    diffs: set[str] = set()

    for sheet_name in sorted(set(left.sheetnames) | set(right.sheetnames)):
        if sheet_name not in left.sheetnames or sheet_name not in right.sheetnames:
            diffs.add(cell_key(sheet_name, "__SHEET_STRUCTURE__"))
            continue
        left_ws = left[sheet_name]
        right_ws = right[sheet_name]
        max_row = max(left_ws.max_row, right_ws.max_row)
        max_col = max(left_ws.max_column, right_ws.max_column)
        for row in range(1, max_row + 1):
            for col in range(1, max_col + 1):
                coord = f"{get_column_letter(col)}{row}"
                if direct_value(left_ws[coord].value) != direct_value(right_ws[coord].value):
                    diffs.add(cell_key(sheet_name, coord))
    return diffs


def find_soffice() -> str:
    for candidate in ("soffice", "libreoffice"):
        path = shutil.which(candidate)
        if path:
            return path
    mac_path = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    if mac_path.exists():
        return str(mac_path)
    raise FileNotFoundError("LibreOffice executable not found")


def recalculate_in_place(path: Path) -> None:
    soffice = find_soffice()
    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        source = tmp_path / path.name
        out_dir = tmp_path / "out"
        home_dir = tmp_path / "home"
        out_dir.mkdir()
        home_dir.mkdir()
        shutil.copy2(path, source)
        env = os.environ.copy()
        env["HOME"] = str(home_dir)
        result = subprocess.run(
            [
                soffice,
                "--headless",
                "--nologo",
                "--nofirststartwizard",
                "--convert-to",
                "xlsx:Calc MS Excel 2007 XML",
                "--outdir",
                str(out_dir),
                str(source),
            ],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            timeout=180,
            env=env,
        )
        if result.returncode != 0:
            raise RuntimeError(f"LibreOffice recalculation failed: {result.stderr}")
        converted = out_dir / path.name
        if not converted.exists():
            raise FileNotFoundError(f"LibreOffice did not produce {converted}")
        shutil.copy2(converted, path)


def recalc_copy(source: Path, tmp_dir: Path, name: str) -> Path:
    target = tmp_dir / name
    shutil.copy2(source, target)
    recalculate_in_place(target)
    return target


def range_cells(range_ref: str) -> list[str]:
    min_col, min_row, max_col, max_row = range_boundaries(range_ref)
    coords = []
    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            coords.append(f"{get_column_letter(col)}{row}")
    return coords


def compare_ranges(
    reference_path: Path,
    output_path: Path,
    ranges: list[dict[str, str]],
    numeric_decimals: int,
) -> tuple[bool, str]:
    reference = openpyxl.load_workbook(reference_path, data_only=True)
    output = openpyxl.load_workbook(output_path, data_only=True)
    for range_item in ranges:
        sheet = range_item["sheet"]
        range_ref = range_item["range"]
        if sheet not in reference.sheetnames or sheet not in output.sheetnames:
            return False, f"Missing sheet in value check: {sheet}"
        ref_ws = reference[sheet]
        out_ws = output[sheet]
        for coord in range_cells(range_ref):
            left = normalize_value(ref_ws[coord].value, numeric_decimals)
            right = normalize_value(out_ws[coord].value, numeric_decimals)
            if left != right:
                return False, f"Value mismatch at {sheet}!{coord}: reference={left!r}, output={right!r}"
    return True, ""


def apply_patch(workbook_path: Path, patch: dict[str, Any]) -> None:
    wb = openpyxl.load_workbook(workbook_path, data_only=False)
    ws = wb[patch["sheet"]]
    cell = ws[patch["cell"]]
    operation = patch["operation"]
    value = patch["value"]
    if operation == "set":
        cell.value = value
    elif operation == "add":
        cell.value = (cell.value or 0) + value
    elif operation == "multiply":
        cell.value = (cell.value or 0) * value
    else:
        raise ValueError(f"Unknown patch operation: {operation}")
    wb.save(workbook_path)


def run_metamorphic_tests(
    reference_path: Path,
    output_path: Path,
    tests: list[dict[str, Any]],
    numeric_decimals: int,
) -> tuple[bool, str]:
    for test in tests:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            ref_copy = tmp_dir / "reference.xlsx"
            out_copy = tmp_dir / "output.xlsx"
            shutil.copy2(reference_path, ref_copy)
            shutil.copy2(output_path, out_copy)
            for patch in test.get("patches", []):
                apply_patch(ref_copy, patch)
                apply_patch(out_copy, patch)
            recalculate_in_place(ref_copy)
            recalculate_in_place(out_copy)
            ok, message = compare_ranges(
                ref_copy,
                out_copy,
                test.get("check_ranges", []),
                numeric_decimals,
            )
            if not ok:
                return False, f"Metamorphic test {test.get('name', '<unnamed>')} failed: {message}"
    return True, ""


def verify(args: argparse.Namespace) -> tuple[int, str]:
    required = [args.input, args.reference, args.output, args.manifest]
    missing = [path for path in required if not path.exists()]
    if missing:
        return 0, "Missing required files: " + ", ".join(str(path) for path in missing)

    manifest = json.loads(args.manifest.read_text(encoding="utf-8"))
    numeric_decimals = int(manifest.get("normalization", {}).get("numeric_decimals", 2))

    expected_changes = {
        cell_key(item["sheet"], item["cell"]) for item in manifest.get("edit_check_cells", [])
    }
    actual_changes = diff_workbooks(args.input, args.output)
    if actual_changes != expected_changes:
        extra = sorted(actual_changes - expected_changes)[:20]
        missing_changes = sorted(expected_changes - actual_changes)[:20]
        return (
            0,
            "Changed-set mismatch. "
            f"extra={extra} missing={missing_changes} "
            f"expected_count={len(expected_changes)} actual_count={len(actual_changes)}",
        )

    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        ref_recalc = recalc_copy(args.reference, tmp_dir, "reference_recalc.xlsx")
        out_recalc = recalc_copy(args.output, tmp_dir, "output_recalc.xlsx")
        ok, message = compare_ranges(
            ref_recalc,
            out_recalc,
            manifest.get("value_check_ranges", []),
            numeric_decimals,
        )
        if not ok:
            return 0, message

    ok, message = run_metamorphic_tests(
        args.reference,
        args.output,
        manifest.get("metamorphic_tests", []),
        numeric_decimals,
    )
    if not ok:
        return 0, message

    return 1, "Task verified successfully."


def main() -> int:
    args = parse_args()
    try:
        reward, message = verify(args)
    except Exception as exc:
        reward, message = 0, f"Verifier error: {exc}"
    print(message)
    write_reward(args.reward_file, reward)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
