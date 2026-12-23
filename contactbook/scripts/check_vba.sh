#!/usr/bin/env bash
# Runs the contact book's VBA tests in headless LibreOffice, one process per test module and as
# many at a time as there are processors, then has templatemerge read the merge workbook they
# wrote. The shared classes come from templatemerge/vba. LibreOffice shows no compile errors:
# no output means a module didn't compile (templatemerge/scripts/vba_lo_bisect.py finds which
# procedure).
set -euo pipefail
cd "$(dirname "$0")/.."
work="$(mktemp -d)"
trap 'rm -rf "$work"' EXIT
mkdir "$work/vba" "$work/files" "$work/out"
export CB_TEST_DIR="$work/files" work
cp vba/*.bas vba/*.cls vba/tests/*.bas vba/tests/*.cls ../templatemerge/vba/{TMMap.cls,TMSb.cls,TM_Util.bas} "$work/vba"
count="$(sed -n 's/.*MODULE_COUNT As Long = \([0-9]*\).*/\1/p' vba/tests/CB_Tests.bas)"
run_one() {
  timeout 120 python3 ../templatemerge/scripts/run_vba_lo.py "$work/vba" --skip CB_Start.bas \
    --entry CB_Tests.RunSome --arg "$1" >"$work/out/$1" 2>/dev/null || true
}
export -f run_one
seq "$count" | xargs -P "$(nproc)" -I{} bash -c 'run_one {}'
passed=0 bad=0
for n in $(seq "$count"); do
  first="$(head -1 "$work/out/$n")"
  if [[ "$first" =~ ^Passed\ ([1-9][0-9]*)\;\ failed\ 0$ ]]; then
    passed=$((passed + BASH_REMATCH[1]))
  else
    bad=1
    echo "Test module $n:"; cat "$work/out/$n"
    [[ -n "$first" ]] || echo "No result: a module did not compile, or the run took over two minutes"
  fi
done
echo "Passed $passed$([[ $bad == 0 ]] || echo '; some modules failed')"
[[ $bad == 0 ]] || exit 1
# LibreOffice's stand-in for SaveAs always writes the old .xls format, so convert it first.
mkdir "$work/xlsx"
soffice --headless "-env:UserInstallation=file://$work/profile" --convert-to xlsx \
  --outdir "$work/xlsx" "$work/files/merge.xlsx" >/dev/null 2>&1
PYTHONPATH=../templatemerge/src python3 scripts/read_merge_workbook.py "$work/xlsx/merge.xlsx"
