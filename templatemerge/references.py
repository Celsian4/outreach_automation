"""List the files a workbook names, so a caller can supply them (e.g. as uploads)."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Literal

from .model import resolve_path
from .overrides import is_none_token, split_list
from .workbook import read_workbook

Where = Literal["Template setting", "Attachments tab", "Template column", "Attachments column"]


@dataclass(frozen=True)
class FileRef:
    """A file path as written in the workbook; ``row`` is None outside the Recipients tab."""

    text: str
    where: Where
    row: int | None


def file_references(workbook: Path) -> list[FileRef]:
    """Every template and attachment path the workbook names, in reading order.

    Raises ``WorkbookError`` if the workbook can't be read. The Output folder setting
    is not a file reference.
    """
    written: list[str] = []

    def record(folder: Path, text: str) -> Path:
        written.append(text)
        return resolve_path(folder, text)

    batch = read_workbook(workbook, record)
    # The reader resolves the Template setting, then each Attachments-tab file (the Output
    # folder is a folder, resolved without the resolver).
    template, *tab = written
    refs = [FileRef(template, "Template setting", None)]
    refs += [FileRef(text, "Attachments tab", None) for text in tab]
    for row in batch.rows:
        text = row.values.get("template", "").strip()
        if text:
            refs.append(FileRef(text, "Template column", row.number))
        cell = row.values.get("attachments", "").strip()
        if not cell or is_none_token(cell):
            continue
        for item in split_list(cell[1:] if cell.startswith("+") else cell):
            refs.append(FileRef(item, "Attachments column", row.number))
    return refs

