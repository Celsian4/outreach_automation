"""Write vba/tests/cases.txt: inputs and the Python engine's answers, for the VBA self-test.

Run from the repository root:  python scripts/export_vba_cases.py

Python is the reference implementation. Each case names a function (``fn``), its
arguments and either the expected result or the expected error message. Paths are
POSIX-style here; the VBA path helpers accept both separators.
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any, Callable

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))

import vba_cases  # noqa: E402
from templatemerge import overrides  # noqa: E402
from templatemerge.model import normalise_name, resolve_path  # noqa: E402

OUT = ROOT / "vba" / "tests" / "cases.txt"

#: Text that must survive every function unchanged where it isn't markup (Review Focus 1).
UNICODE = ["Jos\u00e9", "Zo\u00eb", "\u201cquotes\u201d", "a\u00a0b", "\U0001F600 smile"]


def flag(value: bool) -> str:
    return "1" if value else "0"


class Cases:
    def __init__(self) -> None:
        self.items: list[dict] = []
        self.counts: dict[str, int] = {}

    def add(self, fn: str, args: dict[str, Any], call: Callable[[], Any],
            errors: tuple[type[BaseException], ...] = ()) -> None:
        n = self.counts.get(fn, 0) + 1
        self.counts[fn] = n
        case: dict[str, Any] = {"name": f"{fn}#{n}", "fn": fn, "args": args}
        try:
            case["expect"] = call()
        except errors as exc:
            case["error"] = str(exc)
        self.items.append(case)


def model_cases(c: Cases) -> None:
    for name in [" First Name ", "FIRST\tname", "To", "a\u00a0b", "\u3000x\u2003y\u205fz", "", *UNICODE]:
        c.add("normalise_name", {"name": name}, lambda name=name: normalise_name(name))
    for folder, text in [
        ("/wb", "t.oft"), ("/wb", "Templates\\a.oft"), ("/wb", "Templates/a.oft"),
        ("/wb", "/abs/a.oft"), ("/wb", "C:\\x\\a.oft"), ("/wb", "\\\\server\\share\\a.pdf"),
        ("/wb/sub", "./b.pdf"), ("/wb", "a\\..\\b.pdf"), ("/wb", "Jos\u00e9 \U0001F600.pdf"),
    ]:
        c.add("resolve_path", {"folder": folder, "text": text},
              lambda folder=folder, text=text: str(resolve_path(Path(folder), text)))


def override_cases(c: Cases) -> None:
    for text in [" a@x.com; ;b@x.com ;", "", "  ", "one", "a;b;;c", "Jos\u00e9@x.com;\u00a0b@x.com\u00a0"]:
        c.add("split_list", {"text": text}, lambda text=text: overrides.split_list(text))
    std = ["a@x.com", "b@x.com"]
    for cell in ["", "  ", "c@x.com", "c@x.com; d@x.com", "+c@x.com", "+ c@x.com;d@x.com", "+",
                 "(none)", " (NONE) ", "(none);x", "\u00a0c@x.com\u00a0"]:
        for allow_add in (True, False):
            for allow_none in (True, False):
                c.add("apply_list",
                      {"standard": std, "cell": cell, "allow_add": flag(allow_add),
                       "allow_none": flag(allow_none)},
                      lambda cell=cell, a=allow_add, n=allow_none: overrides.apply_list(
                          std, cell, allow_add=a, allow_none=n),
                      errors=(overrides.OverrideError,))
    for cell in ["", "  ", "(none)", "(None) ", "text", "\u00a0", "+more"]:
        c.add("section_action", {"cell": cell}, lambda cell=cell: overrides.section_action(cell))


def build_cases() -> list[dict]:
    c = Cases()
    model_cases(c)
    override_cases(c)
    return c.items


def main() -> None:
    OUT.parent.mkdir(parents=True, exist_ok=True)
    cases = build_cases()
    vba_cases.write_file(cases, OUT)
    print(f"Wrote {len(cases)} cases to {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
