#!/usr/bin/env bash
# One zip with everything Outlook's Project1 needs, TemplateMerge and the Contact Book together, with
# Windows line ends: scripts/package_outlook.sh OUT.zip SINCE. Its steps are docs/outlook-install.txt.
# SINCE is the commit of the version sent before: the "update" folder has only what changed after it.
set -euo pipefail
out="$(realpath -m "$1")"
cd "$(dirname "$0")/.."
since="$(git rev-parse --verify "$2^{commit}")"
work="$(mktemp -d)"
trap 'rm -rf "$work"' EXIT
d="$work/Outlook-tools"
mkdir -p "$d/modules" "$d/forms" "$d/self-test" "$d/update/modules"
for from in templatemerge/vba templatemerge/vba/tests contactbook/vba contactbook/vba/tests; do
  cp "$from"/*.bas "$from"/*.cls "$d/modules"
done
cp templatemerge/vba/TMForm.txt templatemerge/vba/TMViewForm.txt contactbook/vba/CBHome.txt contactbook/vba/CBForm.txt contactbook/vba/CBGenerate.txt "$d/forms"
cp templatemerge/vba/tests/cases.txt templatemerge/vba/tests/workbook-fixture.xlsx "$d/self-test"
cp contactbook/docs/install.md "$d/contactbook-install.md"
cp contactbook/docs/smoke-test.md "$d/contactbook-first-run.md"
git diff --name-only --diff-filter=DR "$since" -- templatemerge/vba contactbook/vba | grep -v lo-stubs | grep . && { echo "A module was removed or renamed: write that into the steps"; exit 1; }
changed() { git diff --name-only "--diff-filter=$1" "$since" -- templatemerge/vba contactbook/vba | grep -v lo-stubs | grep "$2" || true; }
for f in $(changed AM '\.\(bas\|cls\)$'); do cp "$f" "$d/update/modules"; done
for f in $(changed AM 'Form\.txt$\|vba/CB[A-Z][a-z]*\.txt$'); do cp "$f" "$d/update"; done
[ "$(cd "$d/update" && ls ./*.txt)" = ./CBForm.txt ] || { echo "The quick update's steps name CBForm.txt only"; exit 1; }
changed M '\.\(bas\|cls\)$' | sed 's|.*/||; s|\.[a-z]*$||' | sort | paste -d' ' - - - | sed 's/^/       /; s/ *$//' >"$work/remove"
count() { find "$d/modules" -name "*.$1" | wc -l; }
sed "s/@BAS@/$(count bas)/; s/@CLS@/$(count cls)/; /@REMOVE@/{r $work/remove
 d}" docs/outlook-install.txt >"$d/README.txt"
find "$d" -type f \( -name '*.bas' -o -name '*.cls' -o -path '*/forms/*' -o -name CBForm.txt -o -name README.txt \) -exec sed -i 's/\r*$/\r/' {} +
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
