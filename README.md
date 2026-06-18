# SpreadsheetEval

SpreadsheetEval is a deterministic Harbor-native spreadsheet benchmark for
evaluating spreadsheet agents on business workbook tasks.

The dataset contains 10 OJ-style tasks:

- 5 Financial Modeling tasks.
- 5 Debugging tasks.

Each task provides an `input.xlsx`; an agent must write `/app/output.xlsx`.
The verifier checks the output with strict changed-cell matching, LibreOffice
recalculation, value comparison, and metamorphic tests.

## Layout

```text
SpreadsheetEval/      Generated Harbor tasks.
configs/              Dataset and task configs.
src/spreadsheet_eval/ Generator and verifier code.
scripts/              Generation, validation, run, and analysis scripts.
results/              Score tables and failure analysis.
```

Each task follows the Harbor structure:

```text
SpreadsheetEval/<task_id>/
  instruction.md
  task.toml
  environment/
    Dockerfile
    input.xlsx
  solution/
    reference.xlsx
    solve.sh
  tests/
    Dockerfile
    test.sh
    verify_workbook.py
    manifest.json
```

## Install

```bash
python -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"
```

## Generate And Validate

```bash
PYTHONPATH=src python scripts/generate_dataset.py --config configs/dataset.yaml
PYTHONPATH=src python scripts/validate_dataset.py SpreadsheetEval
PYTHONPATH=src pytest -q tests
```

## Run Harbor Baselines

```bash
bash scripts/run_oracle.sh
bash scripts/run_noop.sh
```

## Run A Model

```bash
bash scripts/run_model.sh <agent> <model>
```

## Analyze Results

```bash
python scripts/analyze_failures.py \
  --job jobs/<oracle-job> \
  --job jobs/<noop-job> \
  --job jobs/<model-job> \
  --output-dir results
```
