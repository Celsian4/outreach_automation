"""Turn one Recipients row plus its template into a ``RowPlan`` (or problems).

Nothing here touches Outlook or the disk, apart from checking that attachment
files exist.
"""

from __future__ import annotations

import re

from .merge import (
    TemplateSyntaxError,
    apply_sections,
    field_spellings,
    LINK_SCHEMES,
    fill_fields,
    find_sections,
    find_unclosed,
    link_address_fields,
    section_markers_left,
    suspicious_markers,
)
from .fonts import FontError, apply_font, parse_font
from .model import RESERVED, Batch, Problem, RecipientEdit, Row, RowPlan, TemplateInfo
from .overrides import OverrideError, apply_list, split_list

_ILLEGAL_FILE_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_WINDOWS_RESERVED = {"con", "prn", "aux", "nul", *(f"com{i}" for i in range(1, 10)), *(f"lpt{i}" for i in range(1, 10))}
MAX_FILE_NAME = 120

_BOOK_COLUMNS = {"amicusid", "personid"}

_RESERVED_DISPLAY = {"to": "To", "cc": "CC", "bcc": "BCC", "subject": "Subject",
                     "template": "Template", "attachments": "Attachments", "font": "Font"}


def _template_fields(info: TemplateInfo) -> dict[str, str]:
    spellings = field_spellings(info.subject, is_html=False)
    for key, written in field_spellings(info.html, is_html=True).items():
        spellings.setdefault(key, written)
    return spellings


def template_problems(info: TemplateInfo, headers: list[str]) -> list[Problem]:
    """Problems with a template that stop the whole batch."""
    name = info.path.name
    if not info.is_html:
        return [Problem("error", f"{name} isn't in HTML format. Open it in Outlook, choose "
                                 "Format Text > HTML, and save it again.")]
    problems: list[Problem] = []
    try:
        sections = find_sections(info.html)
    except TemplateSyntaxError as exc:
        return [Problem("error", f"{name}: {exc}")]

    for token in suspicious_markers(info.subject, is_html=False) + suspicious_markers(info.html, is_html=True):
        problems.append(Problem(
            "error", f"{name} contains {token}, which looks like a field or section marker but isn't one. "
                     "Fields are written {Name}, section ends [/Name]; for literal braces type {{ and }}."))

    fields = _template_fields(info)
    header_set = set(headers)
    for key, written in fields.items():
        if key not in header_set:
            problems.append(Problem(
                "error", f"{name} uses {written}, but the Recipients tab has no {written[1:-1]} column."))
    for key in sorted(sections & fields.keys()):
        problems.append(Problem(
            "error", f"{name} uses {fields[key][1:-1]} as both a {{field}} and a [section]; "
                     "give one of them another name."))
    for key in sorted(sections & RESERVED):
        problems.append(Problem(
            "error", f"{name} has a [{_RESERVED_DISPLAY[key]}] section, but {_RESERVED_DISPLAY[key]} "
                     "is a reserved column; give the section another name."))
    for key in sorted(find_unclosed(info.html)):
        written = section_markers_left(info.html, {key})[0][1:-1]
        if key in header_set - RESERVED:
            problems.append(Problem(
                "error", f"{name} has [{written}] with no matching [/{written}] to end the section."))
        else:
            problems.append(Problem(
                "warning", f"{name} has [{written}] with no [/{written}], so it is left in the email as text."))
    return problems


def unused_columns(headers: list[str], infos: list[TemplateInfo], file_name: str = "") -> list[Problem]:
    """Warn about columns that neither a template nor the File name setting uses (probably typos).

    The contact book's own ID columns are left alone: it reads its sheets back by them.
    """
    used: set[str] = _BOOK_COLUMNS | field_spellings(file_name, is_html=False).keys()
    for info in infos:
        used |= _template_fields(info).keys()
        try:
            used |= find_sections(info.html)
        except TemplateSyntaxError:
            pass
    return [
        Problem("warning", f'Column "{h}" matches no field or section in the templates, so it is ignored.')
        for h in headers
        if h not in RESERVED and h not in used
    ]


def make_file_name(pattern: str, values: dict[str, str], taken: set[str]) -> tuple[str, Problem | None]:
    """A safe, unique file name (without extension) from ``pattern``.

    The chosen name is added to ``taken`` (compared case-insensitively). An
    empty result is returned as ``""`` and is not added.
    """
    name = fill_fields(pattern, values, is_html=False)
    name = _ILLEGAL_FILE_CHARS.sub("_", name)
    name = " ".join(name.split())
    name = name[:MAX_FILE_NAME].rstrip(" .")
    if not name:
        return "", None
    if name.split(".")[0].casefold() in _WINDOWS_RESERVED:
        name += "_"
    warning = None
    if name.casefold() in taken:
        n = 2
        while f"{name} ({n})".casefold() in taken:
            n += 1
        new = f"{name} ({n})"
        warning = Problem("warning", f'File name "{name}" used twice; saved as "{new}".')
        name = new
    taken.add(name.casefold())
    return name, warning


def leftover_markers(subject: str, html: str, sections: set[str]) -> list[str]:
    """Markers still present after merging (a last safety net)."""
    left = list(field_spellings(subject, is_html=False).values())
    left += [w for w in field_spellings(html, is_html=True).values() if w not in left]
    left += section_markers_left(html, sections)
    return left


def plan_row(batch: Batch, row: Row, info: TemplateInfo, *, taken: set[str],
             batch_sections: set[str] = frozenset()) -> tuple[RowPlan | None, list[Problem]]:
    """Work out one email. Returns ``(None, problems)`` if the row can't be built.

    ``batch_sections`` holds the section names of every template in the batch: text
    in one of those columns that this row's template can't use would be lost.
    """
    errors: list[str] = []
    warnings: list[Problem] = []
    v = row.values
    for key, shown in row.cell_errors.items():
        errors.append(f'Column "{key}" shows the Excel error {shown}; fix the formula or the cell.')
    folder = batch.workbook.parent

    def cell(key: str) -> str:
        return v.get(key, "")

    def list_override(key: str, standard: list[str], allow_none: bool) -> list[str]:
        try:
            return apply_list(standard, cell(key), allow_add=True, allow_none=allow_none)
        except OverrideError as exc:
            errors.append(f"{_RESERVED_DISPLAY[key]}: {exc}.")
            return list(standard)

    try:
        row_font = parse_font(cell("font"))
    except FontError as exc:
        errors.append(f"Font: {exc}.")
        row_font = None
    font = batch.settings.font if row_font is None else row_font

    to = list_override("to", info.to, allow_none=False)
    if not to and not errors:
        errors.append("To is empty: give this row a To address (the template has none).")
    cc = list_override("cc", info.cc, allow_none=True)
    bcc = list_override("bcc", info.bcc, allow_none=True)

    attachments = []
    for text in list_override("attachments", [str(p) for p in batch.attachments], allow_none=True):
        path = batch.resolve(folder, text)
        if path not in attachments:
            attachments.append(path)
    for path in attachments:
        if not path.is_file():
            errors.append(f"Attachment not found: {path}")

    # Sections first: override text may itself contain {Fields}.
    sections = find_sections(info.html)
    cells = {name: cell(name) for name in sections}
    html = apply_sections(info.html, cells)
    subject_source = " ".join(cell("subject").split()) or info.subject
    pattern = batch.settings.file_name

    used = field_spellings(subject_source, is_html=False)
    for source, is_html in ((html, True), (pattern, False)):
        for key, written in field_spellings(source, is_html=is_html).items():
            used.setdefault(key, written)

    # Tailored text for a section this row's template doesn't have would be lost.
    # (Other unused columns, like notes, only get the batch-level warning.)
    template_names = sections | _template_fields(info).keys() | used.keys()
    for key in batch.headers:
        if key in batch_sections and key not in template_names and cell(key).strip():
            errors.append(
                f'Column "{key}" has tailored text, but {info.path.name} has no [{key}] section, '
                "so it would be lost.")

    values = dict(v)
    values.update({"to": "; ".join(to), "cc": "; ".join(cc), "bcc": "; ".join(bcc)})

    missing = [written for key, written in used.items() if key not in values]
    if missing:
        errors.append(f"{', '.join(missing)} has no matching column on the Recipients tab.")
    blank = [
        written for key, written in used.items()
        if key in values and not values[key].strip() and not (key == "to" and not to)  # already reported
    ]
    if blank and batch.settings.blank_fields == "skip row":
        errors.append(f"Blank value for {', '.join(blank)} (set Blank fields to allow to build it anyway).")

    # A value that is a whole link address goes into the email as it is: it must be one.
    for key, written in link_address_fields(html).items():
        value = values.get(key, "").strip()
        if value and not value.lower().startswith(LINK_SCHEMES):
            errors.append(
                f"{written} is a link address in {info.path.name}, so its value must start with "
                f'http://, https:// or mailto: (this row has "{value}").')

    if errors:
        return None, [Problem("error", m, row.number) for m in errors]

    html = fill_fields(html, values, is_html=True)
    subject = " ".join(fill_fields(subject_source, values, is_html=False).split())

    near_misses = suspicious_markers(subject_source, is_html=False) + suspicious_markers(html, is_html=True)
    if near_misses:
        return None, [Problem(
            "error", f"{', '.join(near_misses)} looks like a field or section marker but isn't one.",
            row.number)]

    # A subject with literal {{braces}} legitimately keeps braces after filling.
    has_literals = "{{" in subject_source or "}}" in subject_source
    left = leftover_markers("" if has_literals else subject, html, sections)
    if left:
        return None, [Problem("error", f"Leftover marker {', '.join(left)} after merging.", row.number)]

    html = apply_font(html, font)  # after every check: only markup changes, never text
    file_name, warning = make_file_name(pattern, values, taken)
    if not file_name:
        file_name, warning = make_file_name(f"Row {row.number}", {}, taken)
    if warning:
        warnings.append(Problem(warning.level, warning.message, row.number))

    edits: dict[str, RecipientEdit] = {}
    for kind, final in (("to", to), ("cc", cc), ("bcc", bcc)):
        text = cell(kind).strip()
        if text.startswith("+"):
            edits[kind] = RecipientEdit("add", split_list(text[1:]))
        elif text:
            edits[kind] = RecipientEdit("replace", list(final))

    attachments_cell = cell("attachments").strip()
    drop_template = bool(attachments_cell) and not attachments_cell.startswith("+")
    plan = RowPlan(row.number, info.path, to, cc, bcc, subject, html, attachments, file_name,
                   drop_template_attachments=drop_template, recipient_edits=edits)
    return plan, warnings
