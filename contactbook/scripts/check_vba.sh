#!/usr/bin/env bash
# Runs the contact book's VBA tests in headless LibreOffice. The shared classes come from
# templatemerge/vba. LibreOffice shows no compile errors: no output means a module didn't
# compile (templatemerge/scripts/vba_lo_bisect.py finds which procedure).
set -euo pipefail
cd "$(dirname "$0")/.."
work="$(mktemp -d)"
trap 'rm -rf "$work"' EXIT
cp vba/*.bas vba/tests/*.bas vba/tests/*.cls ../templatemerge/vba/{TMMap.cls,TMSb.cls,TM_Util.bas} "$work"
cp vba/*.cls "$work" 2>/dev/null || true
out="$(timeout 300 python3 ../templatemerge/scripts/run_vba_lo.py "$work" --skip CB_Main.bas --entry CB_Tests.RunAll 2>/dev/null || true)"
printf '%s\n' "${out:-No result: a module did not compile}"
first="$(printf '%s\n' "$out" | head -1)"
[[ "$first" == Passed*"; failed 0" && "$first" != "Passed 0"* ]]
