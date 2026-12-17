"""Data shared by every part of the program.

Nothing here talks to Outlook or reads files; these are plain records that the
workbook reader fills in, the row planner turns into ``RowPlan`` objects, and the
Outlook adapter turns into email files.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path, PureWindowsPath
from typing import Callable, Literal

OutputFormat = Literal["same as template", "oft", "msg"]
TemplateAttachments = Literal["keep", "drop"]
BlankFields = Literal["skip row", "allow"]

#: Recipients columns with a fixed meaning (keys are already normalised).
RESERVED: frozenset[str] = frozenset({"to", "cc", "bcc", "subject", "template", "attachments", "font"})

#: Cell value meaning "remove this" (compared case-insensitively after stripping).
NONE_TOKEN = "(none)"


#: Turns a path written in the workbook into a real file path: ``(workbook folder, text)``.
Resolver = Callable[[Path, str], Path]


def resolve_path(folder: Path, text: str) -> Path:
    """The default Resolver: absolute paths stay, others are relative to ``folder``."""
    path = Path(text)
    if path.is_absolute() or PureWindowsPath(text).is_absolute():
        return path
    # Accept Windows-style separators on any platform (tests run on Linux).
    return folder.joinpath(*PureWindowsPath(text).parts)


def normalise_name(name: str) -> str:
    """Key used to match column headers with ``{Field}`` / ``[Section]`` names.

    All whitespace is removed and case is folded, so the header " First Name "
    matches ``{FirstName}``.
    """
    return "".join(str(name).split()).casefold()


@dataclass(frozen=True)
class Settings:
    template: Path
    output_folder: Path
    output_format: OutputFormat
    file_name: str = "{To}"
    template_attachments: TemplateAttachments = "keep"
    blank_fields: BlankFields = "skip row"
    font: str = ""  # "" keeps the template's fonts


@dataclass(frozen=True)
class Row:
    """One Recipients row.

    ``number`` is the Excel row number (headers are row 1). ``values`` maps the
    normalised header to the cell's text; blank cells are ``""``.
    """

    number: int
    values: dict[str, str]
    #: Columns whose cell shows an Excel error such as #N/A (normalised header -> error text).
    cell_errors: dict[str, str] = field(default_factory=dict)


@dataclass(frozen=True)
class Batch:
    workbook: Path
    saved_at: datetime
    settings: Settings
    attachments: list[Path]
    headers: list[str]
    rows: list[Row]
    #: Maps a path written in a later cell (row Template/Attachments) to a file.
    resolve: Resolver = field(default=resolve_path, compare=False, repr=False)


@dataclass(frozen=True)
class TemplateInfo:
    """What the program needs to know about a template (.oft/.msg).

    ``attachment_names`` lists regular attachments only, never inline images.
    """

    path: Path
    subject: str
    html: str
    is_html: bool
    to: list[str] = field(default_factory=list)
    cc: list[str] = field(default_factory=list)
    bcc: list[str] = field(default_factory=list)
    attachment_names: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class RecipientEdit:
    """How a row changes one recipient line (To, CC or BCC) of its template.

    ``add`` adds ``addresses`` to the template's recipients; ``replace`` removes the
    template's recipients of that kind and uses ``addresses`` (possibly none).
    """

    mode: Literal["add", "replace"]
    addresses: list[str]


@dataclass(frozen=True)
class RowPlan:
    """Everything needed to write one email file."""

    row: int
    template: Path
    to: list[str]
    cc: list[str]
    bcc: list[str]
    subject: str
    html: str
    attachments: list[Path]
    file_name: str
    #: True when the row's Attachments cell replaces or removes the standard set,
    #: so the template's own attachments must go too.
    drop_template_attachments: bool = False
    #: Recipient lines the row changes, keyed "to"/"cc"/"bcc". A missing key means
    #: the template's recipients are left exactly as they are (fully resolved).
    recipient_edits: dict[str, RecipientEdit] = field(default_factory=dict)


@dataclass(frozen=True)
class Problem:
    level: Literal["error", "warning"]
    message: str
    row: int | None = None
