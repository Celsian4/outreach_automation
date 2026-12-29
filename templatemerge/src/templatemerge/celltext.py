"""Turn text typed into a spreadsheet cell into safe HTML.

Everything is HTML-escaped. On top of that, three bits of light formatting are
recognised: ``**bold**``, ``*italic*`` and ``[link text](address)``, where the
address must start with ``http://``, ``https://`` or ``mailto:``.
"""

from __future__ import annotations

import html
import re

_LINK = re.compile(r"\[([^\[\]\n]+)\]\(([^()\s]+)\)")
_BOLD = re.compile(r"\*\*(?=\S)(.+?)(?<=\S)\*\*")
_ITALIC = re.compile(r"(?<!\*)\*(?=\S)([^*\n]+?)(?<=\S)\*(?!\*)")
_SAFE_SCHEMES = ("http://", "https://", "mailto:")
_PARAGRAPH_BREAK = re.compile(r"\n[ \t]*\n")


def _link(match: re.Match[str]) -> str:
    text, url = match.group(1), match.group(2)
    if not url.casefold().startswith(_SAFE_SCHEMES):
        return match.group(0)
    return f'<a href="{url}">{text}</a>'


def cell_to_inline_html(text: str) -> str:
    """Escaped, lightly formatted HTML for use inside a paragraph."""
    text = text.replace("\r\n", "\n").replace("\r", "\n").strip()
    out = html.escape(text, quote=True)

    # Links first, kept out of the way of the bold/italic patterns.
    links: list[str] = []

    def stash(match: re.Match[str]) -> str:
        rendered = _link(match)
        if rendered == match.group(0):
            return rendered
        links.append(rendered)
        return f"\x00{len(links) - 1}\x00"

    out = _LINK.sub(stash, out)
    out = _BOLD.sub(r"<b>\1</b>", out)
    out = _ITALIC.sub(r"<i>\1</i>", out)
    out = re.sub(r"\x00(\d+)\x00", lambda m: links[int(m.group(1))], out)
    return out.replace("\n", "<br>")


def cell_to_paragraphs(text: str) -> list[str]:
    """Split on blank lines; each paragraph's inner HTML."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    parts = (part.strip() for part in _PARAGRAPH_BREAK.split(text))
    return [cell_to_inline_html(part) for part in parts if part]
