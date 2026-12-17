"""Read the control workbook, and write a starter one.

The workbook has three tabs:

* **Settings** - ``Setting`` / ``Value`` pairs.
* **Attachments** - one file path per row under a ``File`` header.
* **Recipients** - one row per email; row 1 holds the headers.

Paths are resolved against the workbook's own folder unless they're absolute.
"""

from __future__ import annotations

import re
import zipfile
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

from .fonts import FontError, parse_font
from .model import Batch, Resolver, Row, Settings, normalise_name, resolve_path


class WorkbookError(ValueError):
    """The workbook can't be used as it is."""


_SETTING_NAMES = {
    "template": "Template",
    "outputfolder": "Output folder",
    "outputformat": "Output format",
    "filename": "File name",
    "templateattachments": "Template attachments",
    "blankfields": "Blank fields",
    "font": "Font",
}

_STARTER_SETTINGS = [
    ("Template", r"Templates\Standard.oft", "The base email (.oft or .msg)"),
    ("Output folder", "Output", "Each build goes into a new dated subfolder here"),
    ("Output format", "same as template", "same as template (default: each email is saved as .oft or .msg like its template), oft or msg"),
    ("File name", "{To}", "Pattern for each email's file name; fields allowed"),
    ("Template attachments", "keep", "keep (default) adds the template's own attachments to every email; drop removes them"),
    ("Blank fields", "skip row", "skip row (default) doesn't build a row with an empty field; allow fills it with nothing"),
    ("Font", "same as template", "same as template (default) keeps the template's fonts; or one font for the whole email, "
                                 "such as Calibri, Arial or Times New Roman (a row's Font column overrides it)"),
]

_STARTER_HEADERS = ["To", "CC", "BCC", "Subject", "Attachments", "Template", "Font", "FirstName"]


# --------------------------------------------------------------------------
# Cell values as text
# --------------------------------------------------------------------------

_MONTHS = ["January", "February", "March", "April", "May", "June", "July",
           "August", "September", "October", "November", "December"]
_DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
_DATE_TOKEN = re.compile(r'yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|"[^"]*"|\\.|.', re.IGNORECASE)


def _clean_format(number_format: str) -> str:
    fmt = (number_format or "General").split(";")[0]
    return re.sub(r"\[[^\]]*\]", "", fmt).strip()


def _format_date(value: date, number_format: str) -> str:
    fmt = _clean_format(number_format)
    if fmt.casefold() in ("general", "@", "") or re.search(r"[hs]", fmt.replace('"', ""), re.IGNORECASE):
        if isinstance(value, datetime) and value.time() != time():
            return value.isoformat(sep=" ", timespec="minutes")
        return value.isoformat()[:10]
    out = []
    for token in _DATE_TOKEN.findall(fmt):
        low = token.lower()
        if low == "yyyy":
            out.append(f"{value.year:04d}")
        elif low == "yy":
            out.append(f"{value.year % 100:02d}")
        elif low == "mmmm":
            out.append(_MONTHS[value.month - 1])
        elif low == "mmm":
            out.append(_MONTHS[value.month - 1][:3])
        elif low == "mm":
            out.append(f"{value.month:02d}")
        elif low == "m":
            out.append(str(value.month))
        elif low == "dddd":
            out.append(_DAYS[value.weekday()])
        elif low == "ddd":
            out.append(_DAYS[value.weekday()][:3])
        elif low == "dd":
            out.append(f"{value.day:02d}")
        elif low == "d":
            out.append(str(value.day))
        elif token.startswith('"'):
            out.append(token[1:-1])
        elif token.startswith("\\"):
            out.append(token[1:])
        elif token == "@":
            continue
        else:
            out.append(token)
    return "".join(out)


def _format_number(value: float, number_format: str) -> str:
    fmt = _clean_format(number_format)
    if re.fullmatch(r"0+", fmt):
        return f"{int(round(value)):0{len(fmt)}d}"
    percent = fmt.endswith("%")
    core = fmt.rstrip("%")
    m = re.fullmatch(r"(#,##)?0(?:\.(0+))?", core)
    if m:
        decimals = len(m.group(2) or "")
        number = value * 100 if percent else value
        comma = "," if m.group(1) else ""
        return f"{number:{comma}.{decimals}f}" + ("%" if percent else "")
    if float(value).is_integer():
        return str(int(value))
    return f"{value:.15g}"  # Excel's General shows at most 15 significant digits


def is_error(cell: Any) -> bool:
    """True for a cell showing an Excel error such as #N/A or #REF!."""
    return getattr(cell, "data_type", None) == "e"


def cell_text(cell: Any) -> str:
    """The text a cell contributes, as close to what Excel shows as is practical."""
    value = cell.value
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (datetime, date)):
        return _format_date(value, cell.number_format)
    if isinstance(value, (int, float)):
        return _format_number(value, cell.number_format)
    return str(value).strip()


# --------------------------------------------------------------------------
# Reading
# --------------------------------------------------------------------------

_resolve = resolve_path  # old name


def _sheet(wb: Any, name: str) -> Any:
    for ws in wb.worksheets:
        if ws.title.strip().casefold() == name.casefold():
            return ws
    raise WorkbookError(f'The workbook has no "{name}" tab.')


def _choice(raw: dict[str, str], key: str, allowed: tuple[str, ...], default: str) -> str:
    text = " ".join(raw.get(key, "").split()).casefold()
    if not text:
        return default
    if text not in allowed:
        options = ", ".join(allowed[:-1]) + " or " + allowed[-1] if len(allowed) > 2 else " or ".join(allowed)
        raise WorkbookError(f'Setting "{_SETTING_NAMES[key]}" must be {options}, not "{raw[key]}".')
    return text


def _read_settings(ws: Any, folder: Path, resolve: Resolver) -> Settings:
    raw: dict[str, str] = {}
    for row in ws.iter_rows(min_row=2):
        if not row:
            continue
        name = cell_text(row[0])
        value = cell_text(row[1]) if len(row) > 1 else ""
        if not name:
            continue
        if len(row) > 1 and is_error(row[1]):
            raise WorkbookError(f'Setting "{name}" shows the Excel error {value}.')
        key = normalise_name(name)
        if key not in _SETTING_NAMES:
            raise WorkbookError(f'Unknown setting "{name}" on the Settings tab.')
        raw[key] = value
    for key in ("template", "outputfolder"):
        if not raw.get(key):
            raise WorkbookError(f'Setting "{_SETTING_NAMES[key]}" is missing on the Settings tab.')
    try:
        font = parse_font(raw.get("font", "")) or ""
    except FontError as exc:
        raise WorkbookError(f'Setting "Font": {exc}.') from None
    return Settings(
        template=resolve(folder, raw["template"]),
        output_folder=resolve_path(folder, raw["outputfolder"]),  # a folder, not a file to find
        output_format=_choice(raw, "outputformat", ("same as template", "oft", "msg"), "same as template"),  # type: ignore[arg-type]
        file_name=raw.get("filename") or "{To}",
        template_attachments=_choice(raw, "templateattachments", ("keep", "drop"), "keep"),  # type: ignore[arg-type]
        blank_fields=_choice(raw, "blankfields", ("skip row", "allow"), "skip row"),  # type: ignore[arg-type]
        font=font,
    )


def _read_attachments(ws: Any, folder: Path, resolve: Resolver) -> list[Path]:
    header = [normalise_name(cell_text(c)) for c in next(ws.iter_rows(min_row=1, max_row=1), [])]
    if "file" not in header:
        raise WorkbookError('The Attachments tab needs a "File" header in row 1.')
    col = header.index("file")
    files = []
    for row in ws.iter_rows(min_row=2):
        if len(row) > col:
            if is_error(row[col]):
                raise WorkbookError(f"The Attachments tab shows the Excel error {cell_text(row[col])}.")
            text = cell_text(row[col])
            if text:
                files.append(resolve(folder, text))
    return files


def _read_recipients(ws: Any) -> tuple[list[str], list[Row]]:
    rows = list(ws.iter_rows())
    if not rows:
        return [], []
    raw_headers = [cell_text(c) for c in rows[0]]
    width = max((len(r) for r in rows), default=0)
    raw_headers += [""] * (width - len(raw_headers))

    headers: list[str] = []
    columns: list[int] = []
    seen: dict[str, str] = {}
    for i, header in enumerate(raw_headers):
        if not header:
            if any(len(r) > i and cell_text(r[i]) for r in rows[1:]):
                raise WorkbookError(
                    f"Recipients column {get_column_letter(i + 1)} has values but no header."
                )
            continue
        key = normalise_name(header)
        if key in seen:
            raise WorkbookError(
                f'Recipients has two columns named "{seen[key]}" and "{header}"; '
                "headers must be different (case and spaces are ignored)."
            )
        seen[key] = header
        headers.append(key)
        columns.append(i)

    result: list[Row] = []
    for excel_row, row in enumerate(rows[1:], start=2):
        values = {key: (cell_text(row[i]) if i < len(row) else "") for key, i in zip(headers, columns)}
        cell_errors = {key: cell_text(row[i]) for key, i in zip(headers, columns) if i < len(row) and is_error(row[i])}
        if any(values.values()):
            result.append(Row(excel_row, values, cell_errors))
    return headers, result


def read_workbook(path: Path, resolve: Resolver = resolve_path) -> Batch:
    """Read the whole workbook into a ``Batch``. Raises ``WorkbookError``.

    ``resolve`` maps every file path written in the workbook to a file (see ``Resolver``); the
    Output folder is a folder and always resolves against the workbook folder (``resolve_path``).
    """
    path = Path(path)
    if not path.exists():
        raise WorkbookError(f"Can't find the workbook {path}.")
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except (zipfile.BadZipFile, OSError, KeyError, ValueError) as exc:
        raise WorkbookError(f"Can't open {path.name} as an Excel workbook (.xlsx): {exc}") from exc
    folder = path.parent
    settings = _read_settings(_sheet(wb, "Settings"), folder, resolve)
    attachments = _read_attachments(_sheet(wb, "Attachments"), folder, resolve)
    headers, rows = _read_recipients(_sheet(wb, "Recipients"))
    saved_at = datetime.fromtimestamp(path.stat().st_mtime)
    return Batch(path, saved_at, settings, attachments, headers, rows, resolve)


# --------------------------------------------------------------------------
# Starter workbook
# --------------------------------------------------------------------------

def write_starter(path: Path) -> None:
    """Write a starter workbook and a ``Build.bat`` beside it."""
    path = Path(path)
    if path.exists():
        raise WorkbookError(f"{path.name} already exists; choose another name or move it first.")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws = wb.create_sheet("Settings")
    ws.append(["Setting", "Value", "Notes"])
    for row in _STARTER_SETTINGS:
        ws.append(list(row))
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 90

    ws = wb.create_sheet("Attachments")
    ws.append(["File"])
    ws.column_dimensions["A"].width = 60

    ws = wb.create_sheet("Recipients")
    ws.append(_STARTER_HEADERS)
    for i in range(1, len(_STARTER_HEADERS) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 24
    ws.freeze_panes = "A2"

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)

    bat = path.parent / "Build.bat"
    if bat.exists():
        bat = path.parent / f"Build {path.stem}.bat"
    # cmd.exe reads batch files in the console code page: switch it to UTF-8 so
    # non-ASCII workbook names survive, and double any % so it isn't expanded.
    name = path.name.replace("%", "%%")
    lines = [
        "@echo off",
        "chcp 65001 >nul",
        'cd /d "%~dp0"',
        f'python -m templatemerge build "{name}"',
        "pause",
    ]
    bat.write_text("\r\n".join(lines) + "\r\n", encoding="utf-8", newline="")
