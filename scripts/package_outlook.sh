#!/usr/bin/env bash
# One zip with everything Outlook's Project1 needs, TemplateMerge and the Contact Book together, with
# Windows line ends: scripts/package_outlook.sh OUT.zip. Its steps are docs/outlook-install.txt.
set -euo pipefail
out="$(realpath -m "$1")"
cd "$(dirname "$0")/.."
work="$(mktemp -d)"
trap 'rm -rf "$work"' EXIT
d="$work/Outlook-tools"
mkdir -p "$d/modules" "$d/forms" "$d/self-test"
for from in templatemerge/vba templatemerge/vba/tests contactbook/vba contactbook/vba/tests; do
  cp "$from"/*.bas "$from"/*.cls "$d/modules"
done
cp templatemerge/vba/TMForm.txt templatemerge/vba/TMViewForm.txt contactbook/vba/CBHome.txt contactbook/vba/CBForm.txt contactbook/vba/CBGenerate.txt "$d/forms"
cp templatemerge/vba/tests/cases.txt templatemerge/vba/tests/workbook-fixture.xlsx "$d/self-test"
cp contactbook/docs/install.md "$d/contactbook-install.md"
cp contactbook/docs/smoke-test.md "$d/contactbook-first-run.md"
count() { find "$d/modules" -name "*.$1" | wc -l; }
sed "s/@BAS@/$(count bas)/; s/@CLS@/$(count cls)/" docs/outlook-install.txt >"$d/README.txt"
find "$d" -type f \( -name '*.bas' -o -name '*.cls' -o -path '*/forms/*' -o -name README.txt \) -exec sed -i 's/\r*$/\r/' {} +
python3 - "$work" "$out" <<'P'
import sys, zipfile
from pathlib import Path
root = Path(sys.argv[1])
with zipfile.ZipFile(sys.argv[2], "x", zipfile.ZIP_DEFLATED) as z:
    for p in sorted(root.rglob("*")):
        if p.is_file():
            z.write(p, p.relative_to(root))
P
echo "$out"
