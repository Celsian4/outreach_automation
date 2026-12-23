#!/usr/bin/env bash
# Runs the contact book's VBA tests in headless LibreOffice.
set -euo pipefail
cd "$(dirname "$0")/.."
out="$(python3 ../templatemerge/scripts/run_vba_lo.py vba vba/tests --entry CB_Tests.RunAll --arg "" 2>/dev/null)"
printf '%s\n' "$out"
first="$(printf '%s\n' "$out" | head -1)"
[[ "$first" == Passed*"; failed 0" && "$first" != "Passed 0"* ]]
