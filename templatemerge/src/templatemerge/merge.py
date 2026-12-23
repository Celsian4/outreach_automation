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
from urllib.parse import quote
from dataclasses import dataclass
from typing import Iterable

from .model import normalise_name

#: Hidden blocks and tags. Comments, <style> and <script> bodies count as tags.
TAG_RE = re.compile(
    r"<!--.*?-->|<(style|script)\b[^>]*>.*?</\1\s*>|<[^>]*>",
    re.DOTALL | re.IGNORECASE,
)

_GAP = r"(?:\s|&nbsp;)"
_FIELD_TOKEN = re.compile(
    r"\{\{|\}\}|\{" + _GAP + r"*([A-Za-z0-9_]+(?:" + _GAP + r"+[A-Za-z0-9_]+)*)" + _GAP + r"*\}"
)
_SUSPECT_FIELD = re.compile(r"(?<!\{)\{(?!\{)[^{}\n]{1,40}(?<!\})\}(?!\})")
_SUSPECT_CLOSER = re.compile(r"\[" + _GAP + r"*[/\\][^\[\]\n]{0,40}\]")
_VALID_CLOSER = re.compile(r"\[/[A-Za-z0-9_]+\]")


def _key(name: str) -> str:
    """Normalised field name; ``{First Name}`` and ``{FirstName}`` are the same field."""
    return normalise_name(name.replace("&nbsp;", " "))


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


_ATTRIBUTE = re.compile(r"""([A-Za-z_:][\w:.-]*)(\s*=\s*)("[^"]*"|'[^']*'|[^\s"'>]+)""")
_ATTRIBUTE_FIELD = re.compile(r"\{([A-Za-z0-9_]+)\}|%7b([A-Za-z0-9_]+)%7d", re.IGNORECASE)
_URL_ATTRIBUTES = {"href", "src", "action", "background"}


def _plain_tags(html: str):
    """Ordinary tags (not comments, <style> or <script> blocks)."""
    for m in TAG_RE.finditer(html):
        if m.group(1) is None and not m.group(0).startswith("<!"):
            yield m


def _attribute_fields(html: str) -> dict[str, str]:
    """Fields written inside tag attributes, e.g. a link ``href``: name -> as written."""
    out: dict[str, str] = {}
    for tag in _plain_tags(html):
        for attr in _ATTRIBUTE.finditer(tag.group(0)):
            for m in _ATTRIBUTE_FIELD.finditer(attr.group(3)):
                out.setdefault(normalise_name(m.group(1) or m.group(2)), "{" + (m.group(1) or m.group(2)) + "}")
    return out


#: What a value used as a whole link address must start with (compared case-insensitively).
LINK_SCHEMES = ("http://", "https://", "mailto:")


def _link_role(raw: str, start: int) -> str:
    """How a field at ``raw[start]`` of a link attribute's value is used.

    ``address``: the value starts with it (``href="{Website}"``), so the cell holds the whole
    address; ``mailto``: it comes right after ``mailto:``; ``part``: anywhere else.
    """
    before = raw[:start]
    if before[:1] in ('"', "'"):
        before = before[1:]
    if not before:
        return "address"
    return "mailto" if before.lower() == "mailto:" else "part"


def link_address_fields(html: str) -> dict[str, str]:
    """Fields that are a whole link address, e.g. ``href="{Website}"``: name -> as written."""
    out: dict[str, str] = {}
    for tag in _plain_tags(html):
        for attr in _ATTRIBUTE.finditer(tag.group(0)):
            if attr.group(1).lower() not in _URL_ATTRIBUTES:
                continue
            for m in _ATTRIBUTE_FIELD.finditer(attr.group(3)):
                if _link_role(attr.group(3), m.start()) == "address":
                    out.setdefault(normalise_name(m.group(1) or m.group(2)), "{" + (m.group(1) or m.group(2)) + "}")
    return out


def _fill_attributes(html: str, values: dict[str, str]) -> str:
    """Fill fields inside attributes.

    In a link address a value is URL-encoded, except where the field is the whole address
    (``href="{Website}"``: the value goes in as it is) and right after ``mailto:`` (``@`` is kept).
    """

    def fill_attr(attr: re.Match[str]) -> str:
        name, eq, raw = attr.group(1), attr.group(2), attr.group(3)
        is_url = name.lower() in _URL_ATTRIBUTES

        def fill(m: re.Match[str]) -> str:
            key = normalise_name(m.group(1) or m.group(2))
            if key not in values:
                return m.group(0)
            value = values[key]
            if is_url:
                role = _link_role(raw, m.start())
                if role == "mailto":
                    value = quote(value, safe="@")
                elif role == "part":
                    value = quote(value, safe="")
            return html_lib.escape(value, quote=True)

        return name + eq + _ATTRIBUTE_FIELD.sub(fill, raw)

    out, pos, parts = html, 0, []
    for tag in _plain_tags(html):
        if "{" in tag.group(0) or "%7" in tag.group(0).lower():
            parts.append(out[pos:tag.start()])
            parts.append(_ATTRIBUTE.sub(fill_attr, tag.group(0)))
            pos = tag.end()
    parts.append(out[pos:])
    return "".join(parts)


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
    found = {_key(m.group(1)) for m in _FIELD_TOKEN.finditer(visible) if m.group(1)}
    if is_html:
        found |= _attribute_fields(text).keys()
    return found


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
            key = _key(match.group(1))
            if key not in values:
                continue
            new = _escape_value(values[key]) if is_html else values[key]
        spans.append((match.start(), match.end(), new))

    if not is_html:
        out = text
        for start, end, new in reversed(spans):
            out = out[:start] + new + out[end:]
        return out
    return _fill_attributes(replace_spans(text, index, spans), values)


# --------------------------------------------------------------------------
# Sections: [Name] ... [/Name]
# --------------------------------------------------------------------------

_MARKER = re.compile(r"\[(/?)([A-Za-z0-9_]+)\]")
_BLOCK_TAG = re.compile(r"<(/?)(p|div|li|h[1-6]|td|blockquote)\b[^>]*>", re.IGNORECASE)
_BLANK_IN_LINE = re.compile(r"&nbsp;|&#160;|\s")


@dataclass(frozen=True)
class _Marker:
    start: int  # visible-text offsets
    end: int
    closing: bool
    name: str  # normalised
    text: str  # as written, e.g. "[Intro]"


@dataclass(frozen=True)
class _Block:
    open_start: int  # HTML offsets
    open_end: int
    close_start: int
    close_end: int
    tag: str  # lower-case tag name


@dataclass(frozen=True)
class _Pair:
    name: str
    opener: _Marker
    closer: _Marker
    paragraph_form: bool
    start_block: _Block | None
    end_block: _Block | None


def _block_tags(html: str, pos: int = 0):
    """Yield ``(match, is_closing, tag_name)`` for block-level tags from ``pos``."""
    for tag in TAG_RE.finditer(html, pos):
        m = _BLOCK_TAG.fullmatch(tag.group(0))
        if m:
            yield tag, bool(m.group(1)), m.group(2).lower()


def _enclosing_block(html: str, hpos: int) -> _Block | None:
    """The innermost p/div/li/... element containing HTML offset ``hpos``."""
    stack: list[tuple[str, int, int]] = []
    for tag, closing, name in _block_tags(html):
        if tag.start() >= hpos:
            break
        if not closing:
            stack.append((name, tag.start(), tag.end()))
            continue
        for i in range(len(stack) - 1, -1, -1):
            if stack[i][0] == name:
                del stack[i:]
                break
    if not stack:
        return None
    name, open_start, open_end = stack[-1]
    depth = 0
    for tag, closing, tag_name in _block_tags(html, hpos):
        if tag_name != name:
            continue
        if not closing:
            depth += 1
        elif depth == 0:
            return _Block(open_start, open_end, tag.start(), tag.end(), name)
        else:
            depth -= 1
    return None


def _alone_in_block(html: str, block: _Block, marker: _Marker) -> bool:
    inner = visible_text(html[block.open_end : block.close_start])[0]
    return _BLANK_IN_LINE.sub("", inner) == marker.text


def _parse_sections(html: str) -> tuple[str, list[int], list[_Pair], set[str]]:
    """Find section pairs. Returns visible text, its index, pairs (in order) and
    the names of openers that have no closer (treated as plain text)."""
    visible, index = visible_text(html)
    open_by_name: dict[str, list[_Marker]] = {}
    raw_pairs: list[tuple[_Marker, _Marker]] = []
    for m in _MARKER.finditer(visible):
        marker = _Marker(m.start(), m.end(), bool(m.group(1)), normalise_name(m.group(2)), m.group(0))
        if not marker.closing:
            open_by_name.setdefault(marker.name, []).append(marker)
            continue
        openers = open_by_name.get(marker.name)
        if not openers:
            raise TemplateSyntaxError(
                f"{marker.text} has no matching [{m.group(2)}] before it."
            )
        raw_pairs.append((openers.pop(), marker))

    unclosed = {name for name, openers in open_by_name.items() if openers}
    raw_pairs.sort(key=lambda p: p[0].start)

    pairs: list[_Pair] = []
    previous: tuple[_Marker, _Marker] | None = None
    for opener, closer in raw_pairs:
        if previous and opener.start < previous[1].end:
            raise TemplateSyntaxError(
                f"{opener.text} is inside {previous[0].text}; sections can't be nested."
            )
        previous = (opener, closer)

        start_block = _enclosing_block(html, index[opener.start])
        end_block = _enclosing_block(html, index[closer.start])
        same_block = start_block == end_block
        if same_block:
            paragraph_form = False
        elif (
            start_block is not None
            and end_block is not None
            and _alone_in_block(html, start_block, opener)
            and _alone_in_block(html, end_block, closer)
        ):
            paragraph_form = True
        else:
            raise TemplateSyntaxError(
                f"{opener.text} must either share a paragraph with {closer.text} "
                "or both must sit on their own lines."
            )
        pairs.append(_Pair(opener.name, opener, closer, paragraph_form, start_block, end_block))
    return visible, index, pairs, unclosed


def find_sections(html: str) -> set[str]:
    """Normalised names of every complete section. Raises ``TemplateSyntaxError``."""
    return {pair.name for pair in _parse_sections(html)[2]}


def find_unclosed(html: str) -> set[str]:
    """Names written like ``[Name]`` that have no ``[/Name]`` (left as plain text)."""
    return _parse_sections(html)[3]


_INLINE_WRAPPER = re.compile(r"\s*<(span|b|i|u|strong|em|font)\b[^>]*>", re.IGNORECASE)


def _leading_wrappers(html: str, pos: int) -> tuple[str, str]:
    """Inline tags (span, b, font...) that open a paragraph before its first text.

    Returns ``(opening tags, matching closing tags)`` so replacement text can be
    wrapped the same way and keep the paragraph's font.
    """
    opened: list[tuple[str, str]] = []
    while True:
        m = _INLINE_WRAPPER.match(html, pos)
        if not m:
            break
        opened.append((m.group(0).strip(), m.group(1).lower()))
        pos = m.end()
    return "".join(t for t, _ in opened), "".join(f"</{name}>" for _, name in reversed(opened))


def _first_block_between(html: str, start: int, end: int) -> tuple[str, str, int] | None:
    """Opening tag text, tag name and end offset of the first block element in ``html[start:end]``."""
    for tag, closing, name in _block_tags(html, start):
        if tag.start() >= end:
            return None
        if not closing:
            return tag.group(0), name, tag.end()
    return None


def _protect_brackets(fragment: str) -> str:
    """Inserted text can't contain section markers: encode square brackets."""
    return fragment.replace("[", "&#91;").replace("]", "&#93;")


def apply_sections(html: str, cells: dict[str, str]) -> str:
    """Fill every section from ``cells`` (normalised name -> raw cell text).

    Blank keeps the standard text, ``(none)`` removes the section, any other
    text replaces it. Markers are always removed.
    """
    from .celltext import cell_to_inline_html, cell_to_paragraphs
    from .overrides import section_action

    _, index, pairs, _ = _parse_sections(html)
    out = html
    for pair in reversed(pairs):
        cell = cells.get(pair.name, "")
        action = section_action(cell)
        if not pair.paragraph_form:
            if action == "keep":
                spans = [
                    (pair.opener.start, pair.opener.end, ""),
                    (pair.closer.start, pair.closer.end, ""),
                ]
            elif action == "remove":
                spans = [(pair.opener.start, pair.closer.end, "")]
            else:
                spans = [(pair.opener.start, pair.closer.end, _protect_brackets(cell_to_inline_html(cell)))]
            out = replace_spans(out, index, spans)
            continue

        sb, eb = pair.start_block, pair.end_block
        assert sb is not None and eb is not None
        if action == "keep":
            out = out[: eb.open_start] + out[eb.close_end :]
            out = out[: sb.open_start] + out[sb.close_end :]
        elif action == "remove":
            out = out[: sb.open_start] + out[eb.close_end :]
        else:
            model = _first_block_between(out, sb.close_end, eb.open_start)
            open_tag, tag, inner_start = model if model else (out[sb.open_start : sb.open_end], sb.tag, sb.open_end)
            wrap_open, wrap_close = _leading_wrappers(out, inner_start)
            new = "".join(
                f"{open_tag}{wrap_open}{_protect_brackets(inner)}{wrap_close}</{tag}>"
                for inner in cell_to_paragraphs(cell)
            )
            out = out[: sb.open_start] + new + out[eb.close_end :]
    return out


def field_spellings(text: str, *, is_html: bool) -> dict[str, str]:
    """Map each field's normalised name to how it is first written, e.g. ``{FirstName}``."""
    visible = visible_text(text)[0] if is_html else text
    out: dict[str, str] = {}
    for m in _FIELD_TOKEN.finditer(visible):
        if m.group(1):
            out.setdefault(_key(m.group(1)), m.group(0))
    if is_html:
        for key, written in _attribute_fields(text).items():
            out.setdefault(key, written)
    return out


def section_markers_left(html: str, names: set[str]) -> list[str]:
    """Any ``[Name]`` / ``[/Name]`` still visible for the given section names."""
    visible = visible_text(html)[0]
    return [m.group(0) for m in _MARKER.finditer(visible) if normalise_name(m.group(2)) in names]


def suspicious_markers(text: str, *, is_html: bool) -> list[str]:
    """Text that looks like a field or section marker but isn't valid, in order.

    For example ``{First-Name}``, ``[\\Intro]`` or ``[/ Intro]``: left alone, they
    would reach the reader as-is.
    """
    visible = visible_text(text)[0] if is_html else text
    found: list[tuple[int, str]] = []
    for m in _SUSPECT_FIELD.finditer(visible):
        if not _FIELD_TOKEN.fullmatch(m.group(0)):
            found.append((m.start(), m.group(0)))
    for m in _SUSPECT_CLOSER.finditer(visible):
        if not _VALID_CLOSER.fullmatch(m.group(0)):
            found.append((m.start(), m.group(0)))
    return [token for _, token in sorted(found)]
