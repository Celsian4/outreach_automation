"""Shared test helpers."""

from pathlib import Path

import openpyxl

BASE_SETTINGS = {"Template": "t.oft", "Output folder": "Out", "Output format": "oft"}


def make_wb(tmp_path: Path, *, settings=None, files=(), headers=("To",), rows=(), name="Merge.xlsx",
            skip_tabs=()) -> Path:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    if "Settings" not in skip_tabs:
        ws = wb.create_sheet("Settings")
        ws.append(["Setting", "Value"])
        for key, value in (BASE_SETTINGS if settings is None else settings).items():
            ws.append([key, value])
    if "Attachments" not in skip_tabs:
        ws = wb.create_sheet("Attachments")
        ws.append(["File"])
        for f in files:
            ws.append([f])
    if "Recipients" not in skip_tabs:
        ws = wb.create_sheet("Recipients")
        ws.append(list(headers))
        for row in rows:
            ws.append(list(row))
    path = tmp_path / name
    wb.save(path)
    return path
