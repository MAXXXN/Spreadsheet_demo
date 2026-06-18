#!/usr/bin/env bash
set -euo pipefail

AGENT="${1:-}"
MODEL="${2:-}"

if [[ -z "${AGENT}" || -z "${MODEL}" ]]; then
  echo "Usage: bash scripts/run_model.sh <agent> <model>"
  exit 2
fi

HARBOR_BIN="${HARBOR_BIN:-}"
if [[ -z "${HARBOR_BIN}" ]]; then
  if [[ -x ".venv/bin/harbor" ]]; then
    HARBOR_BIN=".venv/bin/harbor"
  else
    HARBOR_BIN="harbor"
  fi
fi

"${HARBOR_BIN}" run -p SpreadsheetEval -a "${AGENT}" -m "${MODEL}"
