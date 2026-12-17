"""Run VBA modules in headless LibreOffice (VBA compatibility mode) for quick checks.

Usage: python3 scripts/run_vba_lo.py MODULE_DIR ENTRY [ARG]
Loads every *.bas / *.cls in MODULE_DIR (skipping files named in --skip) into a
new Calc document's Standard library and prints the string returned by
Standard.<ENTRY>. LibreOffice is only a fast pre-check: Excel/Outlook decide.
"""
from __future__ import annotations

import argparse
import os
import re
import subprocess
import sys
import time
from pathlib import Path

import uno  # type: ignore
from com.sun.star.beans import PropertyValue  # type: ignore


def _source(path: Path) -> tuple[str, str]:
    text = path.read_text(encoding="latin-1").replace("\r\n", "\n")
    name = path.stem
    m = re.search(r'Attribute VB_Name = "([^"]+)"', text)
    if m:
        name = m.group(1)
    lines = []
    skipping = False
    for line in text.split("\n"):
        if line.startswith("VERSION ") and path.suffix == ".cls":
            continue
        if line.strip() == "BEGIN":
            skipping = True
            continue
        if skipping:
            if line.strip() == "END":
                skipping = False
            continue
        if line.startswith("Attribute "):
            continue
        lines.append(line)
    head = "Option VBASupport 1\n" + ("Option ClassModule\n" if path.suffix == ".cls" else "")
    return name, head + "\n".join(lines)


def _prop(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("folder", nargs="+")
    ap.add_argument("--entry", required=True)
    ap.add_argument("--arg", action="append", default=[])
    ap.add_argument("--skip", action="append", default=[])
    args = ap.parse_args()

    port = 2002 + os.getpid() % 1000
    proc = subprocess.Popen(["soffice", "--headless", "--invisible", "--nologo", "--norestore",
                             f"-env:UserInstallation=file:///tmp/lo-profile-{port}",
                             f"--accept=socket,host=127.0.0.1,port={port};urp;"],
                            stdout=subprocess.DEVNULL, stderr=None)
    try:
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        for _ in range(120):
            try:
                ctx = resolver.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext")
                break
            except Exception:
                time.sleep(0.5)
        else:
            print("LibreOffice didn't start", file=sys.stderr)
            return 2
        desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, (_prop("Hidden", True),))
        libs = doc.BasicLibraries
        libs.VBACompatibilityMode = True
        lib = libs.getByName("Standard")
        for folder in args.folder:
            for path in sorted(Path(folder).iterdir()):
                if path.suffix in (".bas", ".cls") and path.name not in args.skip:
                    name, src = _source(path)
                    if lib.hasByName(name):
                        lib.removeByName(name)
                    lib.insertByName(name, src)
        provider = doc.getScriptProvider()
        script = provider.getScript(
            f"vnd.sun.star.script:Standard.{args.entry}?language=Basic&location=document")
        result = script.invoke(tuple(args.arg), (), ())[0]
        sys.stdout.write(str(result) + ("\n" if not str(result).endswith("\n") else ""))
        doc.close(True)
        return 0
    finally:
        try:
            desktop.terminate()  # type: ignore[name-defined]
        except Exception:
            pass
        proc.terminate()
        proc.wait(10)


if __name__ == "__main__":
    sys.exit(main())
