"""Citations, built only from a unit's stored metadata and the passage's page markers."""
from __future__ import annotations

import re

from crecsearch.model import Unit

# Bluebook month abbreviations (T12)
MONTHS = ("Jan.", "Feb.", "Mar.", "Apr.", "May", "June", "July", "Aug.", "Sept.", "Oct.", "Nov.",
          "Dec.")
_PAGE = re.compile(r"([A-Za-z]*)(\d+)$")   # a page with its H/S/E/D letter, if it has one


def cite(unit: Unit, page_start: str, page_end: str) -> str:
    """Bound: `151 Cong. Rec. 1234-1236 (2005)`. Daily: `171 Cong. Rec. S7609-S7610 (daily ed.
    Sept. 3, 2025)`. The bound year is the volume's (`unit.year`). Daily pages carry their H/S/E/D prefix already; the end page is shown only
    when it differs from the start."""
    if not page_start or not page_end:
        raise ValueError(f"no page for a citation in {unit.unit_id}")
    pages = page_start if page_end == page_start else f"{page_start}-{page_end}"
    if unit.edition == "daily":
        d = unit.date
        return f"{unit.volume} Cong. Rec. {pages} (daily ed. {MONTHS[d.month - 1]} {d.day}, {d.year})"
    return f"{unit.volume} Cong. Rec. {pages} ({unit.year})"


def _frames(citation: str, pages: str) -> list[str]:
    """`citation` with `{}` where its pages stand: one for each place `pages` is written whole."""
    out, at = [], citation.find(pages) if pages else -1
    while at >= 0:
        end = at + len(pages)
        if not (at and (citation[at - 1].isalnum() or citation[at - 1] == "-")) and \
                not (end < len(citation) and (citation[end].isalnum() or citation[end] == "-")):
            out.append(citation[:at].replace("{", "{{").replace("}", "}}") + "{}"
                       + citation[end:].replace("{", "{{").replace("}", "}}"))
        at = citation.find(pages, at + 1)
    return out


def _backwards(first: str, last: str) -> bool:
    a, b = _PAGE.match(first), _PAGE.match(last)
    return bool(a and b and a.group(1) == b.group(1) and int(b.group(2)) < int(a.group(2)))


def span(first, last) -> str | None:
    """One citation for everything from the passage `first` to the passage `last` (anything with a
    `citation`, a `page_start` and a `page_end`): the first one's citation with the pages from its
    first to the other's last, `Cong. Globe, 34th Cong., 1st Sess. 734-735 (1856)`.

    Works on the stored citations alone, whichever source wrote them: the two must read the same
    but for their pages. None when they don't (another volume, session or section of a statute,
    an appendix), when a citation doesn't show its pages, or when the pages run backwards.
    A statute that names its first page before the page meant (`18 Stat. 470, 471`) keeps it."""
    start, end = first.page_start, last.page_end
    if not start or not end or _backwards(start, end):
        return None
    pages = start if start == end else f"{start}-{end}"
    mine = _frames(first.citation, _written(first))
    theirs = _frames(last.citation, _written(last))
    for frame in mine:
        if frame in theirs:
            return frame.format(pages)
    for frame in mine:      # `18 Stat. 470` and `18 Stat. 470, 471`: the first is on the statute's first page
        if first.page_start == first.page_end and frame.replace("{}", f"{start}, {{}}") in theirs:
            return frame.format(f"{start}, {pages}")
    return None


def _written(passage) -> str:
    """A passage's pages as its citation writes them."""
    return passage.page_start if passage.page_end == passage.page_start else f"{passage.page_start}-{passage.page_end}"
