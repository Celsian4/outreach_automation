#!/usr/bin/env bash
# Regenerate the golden cases, run pytest, then replay the cases in headless LibreOffice and run
# the windows' code there against stand-in controls (vba/lo-stubs, scripts/vba_forms_for_lo.py).
# Usage: scripts/check_vba.sh [python]   (python defaults to "python3"; LibreOffice uses the system python3)
set -euo pipefail
cd "$(dirname "$0")/.."
PY="${1:-python3}"
"$PY" scripts/export_vba_cases.py
"$PY" -m pytest -q | tail -1
out="$(python3 scripts/run_vba_lo.py vba vba/tests vba/lo-stubs --skip TM_Start.bas --entry TM_Tests.RunGolden --arg "$PWD/vba/tests/cases.txt" 2>/dev/null)"
printf '%s\n' "$out" | head -40
first="$(printf '%s\n' "$out" | head -1)"
case "$first" in
  Passed*"; failed 0; not wired 0") ;;
  *) exit 1 ;;
esac
# LibreOffice shows no compile errors: no output means a module didn't compile.
forms="$(mktemp -d)"
trap 'rm -rf "$forms"' EXIT
python3 scripts/vba_forms_for_lo.py "$forms"
out="$(python3 scripts/run_vba_lo.py vba vba/tests vba/lo-stubs "$forms" --skip TM_Start.bas --entry TM_FormTests.RunFormTests 2>/dev/null)"
printf '%s\n' "$out" | head -40
first="$(printf '%s\n' "$out" | head -1)"
case "$first" in
  "Window checks: passed "*"; failed 0") exit 0 ;;
  *) exit 1 ;;
esac
