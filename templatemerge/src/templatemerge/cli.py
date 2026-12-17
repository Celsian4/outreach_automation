"""Command line: ``templatemerge new-workbook | check | build``.

Exit codes: 0 = everything fine, 1 = errors (nothing or not everything built),
2 = couldn't run at all (Outlook unavailable, bad usage, workbook already exists).
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Callable

from .build import OutlookAdapter, Report, run_build, run_check
from .outlook import ClassicOutlook, OutlookNotAvailable
from .workbook import WorkbookError, write_starter


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="templatemerge",
        description="Build ready-to-send Outlook emails (.oft/.msg) from a template and a workbook.",
    )
    commands = parser.add_subparsers(dest="command", metavar="command")
    new = commands.add_parser("new-workbook", help="write a starter workbook and Build.bat")
    new.add_argument("workbook", nargs="?", default="Merge.xlsx", help="where to write it (default: Merge.xlsx)")
    check = commands.add_parser("check", help="list every problem without writing any files")
    check.add_argument("workbook", help="the workbook (.xlsx)")
    build = commands.add_parser("build", help="check, then write the emails into a new dated folder")
    build.add_argument("workbook", help="the workbook (.xlsx)")
    return parser


def _exit_code(report: Report) -> int:
    return 1 if report.stopped or report.has_errors else 0


def _new_workbook(path: Path) -> int:
    try:
        write_starter(path)
    except WorkbookError as exc:
        print(exc)
        return 2
    (path.parent / "Templates").mkdir(exist_ok=True)
    print(f"Wrote {path} and a Build.bat beside it.")
    print("Next: save your template in the Templates folder, fill in the workbook, then run Build.bat.")
    return 0


def main(argv: list[str] | None = None,
         adapter_factory: Callable[[], OutlookAdapter] = ClassicOutlook) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(errors="replace")
        except (ValueError, OSError):  # pragma: no cover - unusual consoles
            pass

    parser = _parser()
    args = parser.parse_args(argv)
    if not args.command:
        parser.print_help()
        return 2

    workbook = Path(args.workbook).expanduser().resolve()
    if args.command == "new-workbook":
        return _new_workbook(workbook)

    try:
        adapter = adapter_factory()
        if args.command == "check":
            report = run_check(workbook, adapter)
        else:
            report = run_build(workbook, adapter)
    except OutlookNotAvailable as exc:
        print(exc)
        return 2
    except Exception as exc:  # noqa: BLE001 - show a plain message, not a traceback
        print(f"Something went wrong: {exc}")
        return 1

    print(report.to_text(), end="")
    if report.folder is not None:
        print(f"\nReport saved to {report.folder / 'report.txt'}")
    return _exit_code(report)
