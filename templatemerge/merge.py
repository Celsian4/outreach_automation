"""Fill ``{Field}`` placeholders and ``[Section]`` blocks in a template.

Outlook's HTML is messy: spell-check wraps words it doesn't know in
``<span class=SpellE>``, so ``{FirstName}`` often arrives as
``{<span class=SpellE>FirstName</span>}``. Every search here therefore runs on
the *visible text* of the HTML (tags removed), and each match is mapped back to
the HTML. When a match is replaced, any tags that sat inside it are kept right
after the new text so the HTML stays balanced.
"""

from __future__ import annotations

import html as html_lib
import re
from typing import Iterable

from .model import normalise_name

#: Hidden blocks and tags. Comments, <style> and <script> bodies count as tags.
TAG_RE = re.compile(
    r"<!--.*?-->|<(style|script)\b[^>]*>.*?</\1\s*>|<[^>]*>",
    re.DOTALL | re.IGNORECASE,
)

_FIELD_TOKEN = re.compile(r"\{\{|\}\}|\{([A-Za-z0-9_]+)\}")


class TemplateSyntaxError(ValueError):
    """The template's markers don't follow the rules."""


def visible_text(html: str) -> tuple[str, list[int]]:
    """Text of ``html`` with tags removed, and each character's index in ``html``."""
    chars: list[str] = []
    index: list[int] = []
    pos = 0
    for tag in TAG_RE.finditer(html):
        for i in range(pos, tag.start()):
            chars.append(html[i])
            index.append(i)
        pos = tag.end()
    for i in range(pos, len(html)):
        chars.append(html[i])
        index.append(i)
    return "".join(chars), index


def html_span(index: list[int], start: int, end: int) -> tuple[int, int]:
    """HTML offsets covering visible characters ``start``..``end`` (exclusive)."""
    return index[start], index[end - 1] + 1


def tags_in(fragment: str) -> str:
    """All tags (and hidden blocks) inside an HTML fragment, in order."""
    return "".join(m.group(0) for m in TAG_RE.finditer(fragment))


def replace_spans(html: str, index: list[int], spans: Iterable[tuple[int, int, str]]) -> str:
    """Replace visible-text spans with new HTML, keeping tags found inside them.

    ``spans`` holds ``(start, end, replacement)`` in visible-text offsets and must
    not overlap.
    """
    out = html
    for start, end, replacement in sorted(spans, key=lambda s: s[0], reverse=True):
        h_start, h_end = html_span(index, start, end)
        out = out[:h_start] + replacement + tags_in(out[h_start:h_end]) + out[h_end:]
    return out


def _escape_value(value: str) -> str:
    """Escape a field value for HTML so it can never be read as markup or a marker."""
    escaped = html_lib.escape(value, quote=False)
    return (
        escaped.replace("{", "&#123;")
        .replace("}", "&#125;")
        .replace("[", "&#91;")
        .replace("]", "&#93;")
        .replace("\r\n", "\n")
        .replace("\n", "<br>")
    )


def find_fields(text: str, *, is_html: bool) -> set[str]:
    """Normalised names of every ``{Field}`` in a subject or HTML body."""
    visible = visible_text(text)[0] if is_html else text
    return {normalise_name(m.group(1)) for m in _FIELD_TOKEN.finditer(visible) if m.group(1)}


def fill_fields(text: str, values: dict[str, str], *, is_html: bool) -> str:
    """Replace ``{Field}`` with ``values[normalised name]``.

    Names missing from ``values`` are left as they are. ``{{`` and ``}}`` become
    literal braces (as HTML entities in HTML, so they can't be mistaken for a
    leftover marker later).
    """
    if is_html:
        visible, index = visible_text(text)
    else:
        visible, index = text, list(range(len(text)))

    spans: list[tuple[int, int, str]] = []
    for match in _FIELD_TOKEN.finditer(visible):
        token = match.group(0)
        if token == "{{":
            new = "&#123;" if is_html else "{"
        elif token == "}}":
            new = "&#125;" if is_html else "}"
        else:
            key = normalise_name(match.group(1))
            if key not in values:
                continue
            new = _escape_value(values[key]) if is_html else values[key]
        spans.append((match.start(), match.end(), new))

    if not is_html:
        out = text
        for start, end, new in reversed(spans):
            out = out[:start] + new + out[end:]
        return out
    return replace_spans(text, index, spans)
