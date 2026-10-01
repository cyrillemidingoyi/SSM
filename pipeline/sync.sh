#!/usr/bin/env bash
# Regenerate the whole SSM command-line port from the Excel workbooks:
#   excel/*.xls -> vba/ + data/workbooks/ -> SsmCli/Converted/ -> build
#   -> regression against Excel -> CLI tests
set -euo pipefail
ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$ROOT"

# Python: $PYTHON if set, else the project virtualenv (.venv), else python3.
if [[ -n "${PYTHON:-}" ]]; then
  PY="$PYTHON"
elif [[ -x "$ROOT/.venv/bin/python" ]]; then
  PY="$ROOT/.venv/bin/python"
else
  PY="python3"
fi
if ! "$PY" -c "import olefile, oletools, xlrd" 2>/dev/null; then
  echo "error: $PY lacks the pipeline dependencies. Install them with:" >&2
  echo "  python3 -m venv .venv && .venv/bin/pip install -r pipeline/requirements.txt" >&2
  exit 1
fi
echo "== 1/6 extract VBA modules and worksheets"
"$PY" pipeline/xls_extract.py
echo "== 2/6 convert VBA -> VB.NET"
"$PY" pipeline/convert_vba.py
echo "== 3/6 build"
dotnet build SsmCli/SsmCli.vbproj -c Release --nologo -v q
echo "== 4/6 regression against the Excel results"
"$PY" pipeline/regression.py --no-build
echo "== 5/6 CLI tests"
"$PY" pipeline/test_cli.py --no-build
echo "== 6/6 R wrapper tests"
if command -v Rscript >/dev/null && Rscript -e 'quit(status = !requireNamespace("CroptimizR", quietly = TRUE))' >/dev/null 2>&1; then
  Rscript calibration/tests/test_ssm_wrapper.R
else
  echo "skipped: Rscript with CroptimizR not available"
fi
