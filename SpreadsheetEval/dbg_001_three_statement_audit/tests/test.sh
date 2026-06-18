#!/usr/bin/env bash
set -euo pipefail

python /tests/verify_workbook.py \
  --input /app/input.xlsx \
  --reference /tests/reference.xlsx \
  --output /app/output.xlsx \
  --manifest /tests/manifest.json \
  --reward-file /logs/verifier/reward.txt

