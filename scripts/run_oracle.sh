#!/usr/bin/env bash
set -euo pipefail

HARBOR_BIN="${HARBOR_BIN:-}"
if [[ -z "${HARBOR_BIN}" ]]; then
  if [[ -x ".venv/bin/harbor" ]]; then
    HARBOR_BIN=".venv/bin/harbor"
  else
    HARBOR_BIN="harbor"
  fi
fi

"${HARBOR_BIN}" run -p SpreadsheetEval -a oracle
