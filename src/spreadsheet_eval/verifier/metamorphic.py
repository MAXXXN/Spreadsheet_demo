"""Metamorphic verification against hard-coded workbook outputs."""

from dataclasses import asdict
from pathlib import Path

from spreadsheet_eval.specs.manifest_schema import MetamorphicTest
from spreadsheet_eval.verifier.verify_task import (
    apply_patch,
    compare_ranges,
    recalculate_in_place,
)


def run_metamorphic_test(
    reference_path: Path,
    output_path: Path,
    test: MetamorphicTest,
) -> bool:
    """Apply a perturbation to reference and output copies, then compare values."""
    import shutil
    import tempfile

    test_payload = asdict(test)
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        ref_copy = tmp_dir / "reference.xlsx"
        out_copy = tmp_dir / "output.xlsx"
        shutil.copy2(reference_path, ref_copy)
        shutil.copy2(output_path, out_copy)
        for patch in test_payload.get("patches", []):
            apply_patch(ref_copy, patch)
            apply_patch(out_copy, patch)
        recalculate_in_place(ref_copy)
        recalculate_in_place(out_copy)
        ok, _ = compare_ranges(
            ref_copy,
            out_copy,
            test_payload.get("check_ranges", []),
            numeric_decimals=2,
        )
        return ok
