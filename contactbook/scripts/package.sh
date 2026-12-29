#!/usr/bin/env bash
# Puts the contact book's files for the work PC into one zip, with Windows line ends:
# scripts/package.sh OUT.zip. TemplateMerge's modules, which it uses, are installed from its own zip.
set -euo pipefail
out="$(realpath -m "$1")"
cd "$(dirname "$0")/.."
work="$(mktemp -d)"
trap 'rm -rf "$work"' EXIT
mkdir -p "$work/ContactBook/modules"
cp vba/*.bas vba/*.cls vba/tests/*.bas vba/tests/*.cls "$work/ContactBook/modules"
cp vba/CBHome.txt vba/CBForm.txt vba/CBGenerate.txt docs/install.md docs/smoke-test.md "$work/ContactBook"
find "$work" -type f \( -name '*.bas' -o -name '*.cls' -o -name '*.txt' \) -exec sed -i 's/\r*$/\r/' {} +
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
