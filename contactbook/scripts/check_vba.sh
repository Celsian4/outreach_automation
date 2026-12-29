#!/usr/bin/env bash
# Runs the contact book's VBA tests, and its window's, in headless LibreOffice, one process per test module and as
# many at a time as there are processors, then has templatemerge read the merge workbook they
# wrote. All of templatemerge's modules are loaded too, as in Outlook, so a name both tools use
# shows up here. LibreOffice shows no compile errors:
# no output means a module didn't compile (templatemerge/scripts/vba_lo_bisect.py finds which
# procedure).
set -euo pipefail
cd "$(dirname "$0")/.."
work="$(mktemp -d)"
trap 'rm -rf "$work"' EXIT
mkdir "$work/vba" "$work/files" "$work/out"
# Outlook compiles these modules, and LibreOffice can't tell what only Excel has.
if grep -nE '\b(ThisWorkbook|ActiveWorkbook|ActiveSheet)\b|\bApplication\.(Work|Range|Cells|File|Get|Cursor|Status|Screen|Display)|(^|[ (=])(Workbooks|Worksheets|Range|Cells)[.(]' \
    vba/*.bas vba/*.cls vba/*.txt vba/tests/*.bas vba/tests/*.cls; then
  echo "Those lines need Excel's own macro project"; exit 1
fi
python3 scripts/check_calls.py vba/*.bas vba/*.cls vba/*.txt vba/tests/*.bas vba/tests/*.cls ../templatemerge/vba/*.bas ../templatemerge/vba/*.cls
export CB_TEST_DIR="$work/files" work
merge=../templatemerge/vba
cp vba/*.bas vba/*.cls vba/tests/*.bas vba/tests/*.cls $merge/*.bas $merge/*.cls "$work/vba"
cp $merge/lo-stubs/TM_Win.bas $merge/tests/TMFakeOutlook.cls $merge/tests/TMFakeProgress.cls "$work/vba"
rm "$work/vba/CB_Start.bas" "$work/vba/TM_Start.bas"        # they name windows, which this run lacks
count="$(sed -n 's/.*MODULE_COUNT As Long = \([0-9]*\).*/\1/p' vba/tests/CB_Tests.bas)"
run_one() {
  timeout 400 python3 ../templatemerge/scripts/run_vba_lo.py "$work/vba" \
    --entry CB_Tests.RunSome --arg "$1" >"$work/out/$1" 2>/dev/null || true
}
export -f run_one
seq "$count" | xargs -P "$(nproc)" -I{} bash -c 'run_one {}'
# The window's own code, on templatemerge's stand-in controls, with every module of both tools.
cp -r "$work/vba" "$work/window"
cp $merge/tests/*.bas $merge/tests/*.cls $merge/lo-stubs/*.bas $merge/lo-stubs/*.cls "$work/window"
cp vba/lo-stubs/*.bas "$work/window"
python3 ../templatemerge/scripts/vba_forms_for_lo.py "$work/window" vba/CBHome.txt vba/CBForm.txt vba/CBGenerate.txt
# LibreOffice has no default members and no properties with arguments on an object.
sed -i -E 's/Host\.Controls\(/Host.Controls.Named(/g; s/\.List\((.*), ([0-9])\) = (.*)$/.SetCell \1, \2, \3/; s/\.List\(/.Cell(/g' "$work/window/CBForm.cls"
timeout 400 python3 ../templatemerge/scripts/run_vba_lo.py "$work/window" --entry CB_HomeTests.RunHome \
  >"$work/out/window" 2>/dev/null || true
timeout 400 python3 ../templatemerge/scripts/run_vba_lo.py "$work/window" --entry CB_FormTests.RunForm \
  >"$work/out/findwindow" 2>/dev/null || true
timeout 400 python3 ../templatemerge/scripts/run_vba_lo.py "$work/window" --entry CB_GenerateTests.RunGenerate \
  >"$work/out/generatewindow" 2>/dev/null || true
passed=0 bad=0
for n in $(seq "$count") window findwindow generatewindow; do
  first="$(head -1 "$work/out/$n")"
  if [[ "$first" =~ ^Passed\ ([1-9][0-9]*)\;\ failed\ 0$ ]]; then
    passed=$((passed + BASH_REMATCH[1]))
  else
    bad=1
    echo "Test module $n:"; cat "$work/out/$n"
    [[ -n "$first" ]] || echo "No result: a module did not compile, or the run took over six minutes"
  fi
done
echo "Passed $passed$([[ $bad == 0 ]] || echo '; some modules failed')"
[[ $bad == 0 ]] || exit 1
# LibreOffice's stand-in for SaveAs always writes the old .xls format, so convert it first.
mkdir "$work/xlsx"
soffice --headless "-env:UserInstallation=file://$work/profile" --convert-to xlsx \
  --outdir "$work/xlsx" "$work/files/merge.xlsx" >/dev/null 2>&1
PYTHONPATH=../templatemerge/src python3 scripts/read_merge_workbook.py "$work/xlsx/merge.xlsx"
