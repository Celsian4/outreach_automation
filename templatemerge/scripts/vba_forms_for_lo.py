"""Turn the windows' code (vba/TMForm.txt, vba/TMViewForm.txt) into class modules LibreOffice can run.

Usage: python3 scripts/vba_forms_for_lo.py OUT_DIR [WINDOW.txt ...]
Any other window's code named after OUT_DIR (the contact book's) is turned into a class too.
LibreOffice has no UserForms, so each window's code becomes a class of the same name whose form
is a TMFakeFormHost and whose controls are TMFakeControls (vba/lo-stubs). scripts/check_vba.sh
then runs TM_FormTests against them. Only for the automated check: never import the output.
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
EVENT = re.compile(r"^Private Sub (\w+_(?:Click|Change|KeyDown|Activate|QueryClose|Initialize)\()", re.M)

HEAD = """VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "{name}"
"""

HOST = """
Public Host As TMFakeFormHost

Private Sub Class_Initialize()
    Set Host = New TMFakeFormHost
    UserForm_Initialize
End Sub

' A control by name, for the tests.
Public Function Ctl(ByVal controlName As String) As TMFakeControl
    Set Ctl = Host.Controls.Named(controlName)
End Function
"""

# Showing a window raises its Activate event before Show returns.
SHOW = """
Public Sub Show(Optional ByVal modal As Long = 1)
    Host.ShownAs = modal
    UserForm_Activate
End Sub
"""


def convert(name: str, text: str) -> str:
    text = text.replace("\r\n", "\n")
    text = re.sub(r"\bPrivate WithEvents\b", "Private", text)
    text = re.sub(r"\bMSForms\.\w+", "Object", text)
    text = re.sub(r"\bUnload Me\b", "Host.Unloaded = True", text)
    text = re.sub(r"\bMe\.", "Host.", text)
    text = EVENT.sub(r"Public Sub \1", text)
    head, option, rest = text.partition("Option Explicit\n")
    if not option:
        raise SystemExit(f"{name}: no Option Explicit line")
    host = HOST + (SHOW if "Sub UserForm_Activate(" in rest else "")
    return HEAD.format(name=name) + head + option + host + rest


def main() -> int:
    out = Path(sys.argv[1])
    out.mkdir(parents=True, exist_ok=True)
    paths = [ROOT / "vba" / "TMForm.txt", ROOT / "vba" / "TMViewForm.txt", *map(Path, sys.argv[2:])]
    for path in paths:
        source = path.read_text(encoding="ascii")
        (out / f"{path.stem}.cls").write_text(convert(path.stem, source), encoding="ascii", newline="\r\n")
    return 0


if __name__ == "__main__":
    sys.exit(main())
