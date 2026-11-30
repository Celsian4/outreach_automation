"""The one override rule used by every per-row column.

* blank            -> keep the standard
* text             -> replace the standard
* text with ``+``  -> add to the standard (lists only)
* ``(none)``       -> remove it entirely
"""

from __future__ import annotations

from typing import Literal

from .model import NONE_TOKEN


class OverrideError(ValueError):
    """A cell uses ``+`` or ``(none)`` where that column doesn't allow it."""


def is_none_token(cell: str) -> bool:
    return cell.strip().casefold() == NONE_TOKEN


def split_list(text: str) -> list[str]:
    """Split a ``;``-separated cell into its non-empty, stripped parts."""
    return [part.strip() for part in text.split(";") if part.strip()]


def apply_list(standard: list[str], cell: str, *, allow_add: bool, allow_none: bool) -> list[str]:
    """Apply the override rule to a list value (To, CC, BCC, Attachments)."""
    text = cell.strip()
    if not text:
        return list(standard)
    if is_none_token(text):
        if not allow_none:
            raise OverrideError("(none) can't be used in this column")
        return []
    if text.startswith("+"):
        if not allow_add:
            raise OverrideError("'+' can't be used in this column")
        return list(standard) + split_list(text[1:])
    return split_list(text)


def section_action(cell: str) -> Literal["keep", "remove", "replace"]:
    """What a section cell asks for."""
    if not cell.strip():
        return "keep"
    if is_none_token(cell):
        return "remove"
    return "replace"
