"""Paragraphs (with the page each is on) from govinfo htm bodies, and passages cut from them.

A govinfo granule body is `<html>...<body><pre>` text: a header block (`[Congressional Record
Volume 171, ...]`, `[Senate]`, `[Pages S6512-S6532]`, a "From ... www.gpo.gov" line), then the
text, with page markers (`[[Page S6513]]`) on lines of their own, often in mid-sentence.
Paragraphs start with a first-line indent (two spaces for speech, seven for quoted matter, more
for centred headings) or after a blank line; a page marker between two lines of one paragraph
does not end it.
"""
from __future__ import annotations

import re
from bisect import bisect_left
from dataclasses import dataclass, field
from html.parser import HTMLParser
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from crecsearch.config import Config

__all__ = ["Para", "Header", "clean_text", "html_to_paragraphs", "make_passages",
           "parse_page_range", "read_header"]

# C0 control characters except \t (09) and \n (0a); \r is turned into \n first
_C0 = re.compile(r"[\x00-\x08\x0b-\x1f]")
_MARKER = re.compile(r"^\s*\[\[Page ([A-Z]?\d+)\]\]\s*$")
_TERMINAL = re.compile(r"(?:[.?!:;]|--|;\s+(?:and|or))[\"'`)\]]*$")  # ends a sentence or clause
_SEPARATOR = re.compile(r"^\s*_{3,}\s*$")
_PAGE_RANGE = re.compile(r"^\s*([A-Z]?)(\d+)\s*(?:-\s*([A-Z]?)(\d+))?\s*$")
_HEADER_PAGES = re.compile(r"^\[Pages? ([^\]]+)\]$")
_VOLUME = re.compile(r"\bVolume (\d+)\b(?: \((\d{4})\))?")  # bound: `Volume 151 (2005)`
_CHAMBERS = {"[senate]": "senate", "[house]": "house", "[house of representatives]": "house",
             "[extensions of remarks]": "extensions", "[extensions]": "extensions",
             "[daily digest]": "digest"}
CONTINUE_INDENT = 7  # a line before a page marker indented more than this is a heading or list


def clean_text(text: str) -> str:
    """Line ends to \\n; C0 control characters other than \\t and \\n removed."""
    return _C0.sub("", text.replace("\r\n", "\n").replace("\r", "\n"))


@dataclass(frozen=True)
class Para:
    """A paragraph. `page` is the page in force where it starts (None if unknown); `breaks`
    lists (character offset, page) where a later page begins inside it."""
    text: str
    page: str | None
    breaks: tuple[tuple[int, str], ...] = ()

    @property
    def page_end(self) -> str | None:
        return self.breaks[-1][1] if self.breaks else self.page


@dataclass(frozen=True)
class Header:
    volume: int | None = None
    chamber: str | None = None
    pages: tuple[str, str] | None = None
    year: int | None = None  # the bound volume's year (`Volume 151 (2005)`); daily has none


def parse_page_range(value: str | int | None) -> tuple[str, str] | None:
    """`S7609-S7610`, `S7609 - S7610`, `S7609-10`, `2899-2965` or `S7609` to (first, last);
    None if it isn't a page range. An end before the start is dropped."""
    m = _PAGE_RANGE.match("" if value is None else str(value))
    if not m:
        return None
    p1, n1, p2, n2 = m.groups()
    first = p1 + n1
    if n2 is None or (p2 and p2 != p1):
        return (first, first) if n2 is None else (first, p2 + n2)
    if len(n2) < len(n1):
        n2 = n1[:len(n1) - len(n2)] + n2
    if int(n2) < int(n1):
        return (first, first)
    return (first, p1 + n2)


# ---- reading the htm -----------------------------------------------------------------------
class _Text(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.pre: list[str] = []
        self.other: list[str] = []
        self.title: list[str] = []
        self.depth = 0
        self.in_title = False
        self.seen_pre = False

    def handle_starttag(self, tag, attrs):
        if tag == "pre":
            self.depth += 1
            self.seen_pre = True
        elif tag == "title":
            self.in_title = True

    def handle_endtag(self, tag):
        if tag == "pre" and self.depth:
            self.depth -= 1
        elif tag == "title":
            self.in_title = False

    def handle_data(self, data):
        if self.in_title:
            self.title.append(data)
        elif self.depth:
            self.pre.append(data)
        else:
            self.other.append(data)


def _decode(html: bytes) -> str:
    try:
        return html.decode("utf-8")
    except UnicodeDecodeError:
        return html.decode("latin-1")


def _read(html: bytes) -> tuple[str, list[str], list[str]]:
    """(title, header lines, body lines) of an htm body, text cleaned of control characters."""
    parser = _Text()
    parser.feed(_decode(html))
    parser.close()
    text = "".join(parser.pre if parser.seen_pre else parser.other)
    lines = clean_text(text).split("\n")
    while lines and not lines[0].strip():
        lines.pop(0)
    header: list[str] = []
    if lines and lines[0].lstrip().startswith("[") and "Congressional Record" in lines[0]:
        while lines and lines[0].strip():
            header.append(lines.pop(0).strip())
    return clean_text("".join(parser.title)).strip(), header, lines


def _header(title: str, lines: list[str]) -> Header:
    volume = chamber = pages = year = None
    for line in lines:
        m = _VOLUME.search(line)
        if m and volume is None:
            volume, year = int(m.group(1)), (int(m.group(2)) if m.group(2) else None)
        chamber = chamber or _CHAMBERS.get(line.lower())
        m = _HEADER_PAGES.match(line)
        if m and pages is None:
            pages = parse_page_range(m.group(1))
    if volume is None:
        m = _VOLUME.search(title)
        if m:
            volume, year = int(m.group(1)), (int(m.group(2)) if m.group(2) else None)
    return Header(volume, chamber, pages, year)


def read_header(html: bytes) -> Header:
    """Volume (with a bound volume's year), chamber and page range from the body's header block
    (volume and year also from <title>)."""
    title, header, _ = _read(html)
    return _header(title, header)


def html_to_paragraphs(html: bytes) -> list[Para]:
    """The body's paragraphs, words verbatim, each line's indentation and line break replaced by
    one space (none after a line-end hyphen). The header block, page markers and `____`
    separator lines are left out. The first page is the header's start page (None without it)."""
    title, header, lines = _read(html)
    hdr = _header(title, header)
    page = hdr.pages[0] if hdr.pages else None
    paras: list[Para] = []
    parts: list[str] = []  # the current paragraph's text, in pieces (joined on close)
    size = 0               # its length so far
    start_page: str | None = None
    breaks: list[tuple[int, str]] = []
    first = indent = 0  # indentation of the current paragraph's first and last lines
    cur_page: str | None = None
    blank = marker = False

    def close() -> None:
        nonlocal size
        if parts:
            paras.append(Para("".join(parts), start_page, tuple(breaks)))
        parts.clear()
        size = 0

    for line in lines:
        m = _MARKER.match(line)
        if m:
            page, marker = m.group(1), True
            continue
        if not line.strip() or _SEPARATOR.match(line):
            if _SEPARATOR.match(line):
                close()
            blank = True
            continue
        ind = len(line) - len(line.lstrip(" "))
        words = line.strip()
        # A line continues the paragraph when it is a continuation line (indented two less
        # than the paragraph's first line, as 0 under 2 for speech and 5 under 7 for quoted
        # matter, or as much as the line before), or when it is indented at least as much as
        # the first line while the text so far doesn't end a sentence (hanging indents, lists
        # of names, unindented quoted matter). A blank line ends the paragraph, unless a page
        # marker stands in it and the line before was not a heading.
        if ind < first:
            goes_on = ind in (first - 2, indent)
        else:
            goes_on = bool(parts) and _TERMINAL.search(parts[-1]) is None
        if blank:
            new = not marker or indent > CONTINUE_INDENT or not goes_on
        else:
            new = not goes_on
        if not parts or new:
            close()
            parts.append(words)
            size, start_page, breaks, cur_page, first = len(words), page, [], page, ind
        else:
            last = parts[-1]
            joint = "" if last.endswith("-") and len(last) > 1 and last[-2] != " " else " "
            if page != cur_page:
                breaks.append((size + len(joint), page))
                cur_page = page
            parts.append(joint + words)
            size += len(joint) + len(words)
        indent, blank, marker = ind, False, False
    close()
    return paras


# ---- passages ------------------------------------------------------------------------------
_ABBREV = frozenset("""
mr mrs ms messrs dr no nos sec secs st jr sr gen lt col maj sgt capt adm cmdr rev hon rep reps
sen sens gov pres inc co corp ltd bros vs v stat art arts ch cl cls p pp par para pars subpar
subsec subsecs vol vols fig esq jan feb mar apr jun jul aug sept sep oct nov dec amdt amdts res
con doc docs rept ed eds al etc e.g i.e u.s u.s.c u.s.a h.r h.res h.j h.con s.res s.j s.con
a.m p.m d.c n.y
""".split())
_SENTENCE_END = re.compile(r"[.!?][\"')\]]*\s+(?=[A-Z0-9\"'`(\[])")
_TOKEN_LEAD = re.compile(r"^[\"'`(\[]+")


def _sentence_starts(text: str) -> list[int]:
    """Offsets where a sentence after the first begins (abbreviations and initials skipped)."""
    out = []
    for m in _SENTENCE_END.finditer(text):
        end = m.start()
        if text[end] == ".":
            begin = end
            while begin > 0 and not text[begin - 1].isspace():
                begin -= 1
            token = _TOKEN_LEAD.sub("", text[begin:end])
            if (token.lower() in _ABBREV or re.fullmatch(r"[A-Za-z]", token)
                    or re.fullmatch(r"(?:[A-Za-z]\.)+[A-Za-z]", token)):
                continue
        out.append(m.end())
    return out


def _page_at(page: str, breaks: tuple[tuple[int, str], ...], offset: int) -> str:
    """The page in force at character `offset` of a text that starts on `page` and has a
    later page beginning at each (offset, page) of `breaks` (sorted)."""
    for off, pg in breaks:
        if off > offset:
            break
        page = pg
    return page


@dataclass(frozen=True)
class _Piece:
    text: str
    page: str
    breaks: tuple[tuple[int, str], ...]
    joins_next: bool  # the next piece is the rest of the same paragraph
    words: int = field(init=False, compare=False)

    def __post_init__(self) -> None:
        object.__setattr__(self, "words", len(self.text.split()))

    @property
    def page_end(self) -> str:
        return self.breaks[-1][1] if self.breaks else self.page

    def cut(self, at: int) -> tuple["_Piece", "_Piece"]:
        """Split at character offset `at` (the start of the tail's first word)."""
        head = self.text[:at].rstrip()
        page = _page_at(self.page, self.breaks, at)
        return (_Piece(head, self.page, tuple(b for b in self.breaks if b[0] < len(head)), True),
                _Piece(self.text[at:], page, tuple((o - at, pg) for o, pg in self.breaks if o > at),
                       self.joins_next))


def _word_starts(text: str) -> list[int]:
    return [m.start() for m in re.finditer(r"\S+", text)]


def _split(piece: _Piece, want: int, limit: int) -> tuple[_Piece, _Piece] | None:
    """Cut `piece` after whole sentences: the shortest head of at least `want` words, else the
    longest of at most `limit`; None if no sentence end gives a head within `limit` words."""
    starts = _word_starts(piece.text)
    best = None
    for at in _sentence_starts(piece.text):
        n = bisect_left(starts, at)
        if n > limit or n >= len(starts):
            break
        best = at
        if n >= want:
            break
    return piece.cut(best) if best is not None else None


def _chunks(piece: _Piece, target: int, hi: int) -> list[_Piece]:
    """A paragraph longer than `hi` words cut at sentence ends into pieces of about `target`
    words (the first sentence end at or past `target`, else the last within `hi`); a single
    sentence longer than `hi` is cut after `hi` words. One pass over the text."""
    if piece.words <= hi:
        return [piece]
    text = piece.text
    starts = _word_starts(text)
    ends = [bisect_left(starts, at) for at in _sentence_starts(text)]  # word index of each
    cuts, base, k = [], 0, 0
    while len(starts) - base > hi:
        while k < len(ends) and ends[k] <= base:
            k += 1
        best = None
        while k < len(ends) and ends[k] - base <= hi:
            best = ends[k]
            k += 1
            if best - base >= target:
                break
        base = best if best is not None else base + hi
        cuts.append(starts[base])
    out = []
    bounds = [0] + cuts + [len(text)]
    for n, (a, b) in enumerate(zip(bounds, bounds[1:])):
        seg = text[a:b].rstrip()
        page = _page_at(piece.page, piece.breaks, a)
        last = n == len(bounds) - 2
        out.append(_Piece(seg, page, tuple((o - a, pg) for o, pg in piece.breaks if a < o < a + len(seg)),
                          piece.joins_next if last else True))
    return out


def _join(pieces: list[_Piece]) -> str:
    text = pieces[0].text
    for prev, p in zip(pieces, pieces[1:]):
        text += (" " if prev.joins_next else "\n\n") + p.text
    return text


def make_passages(paras: list[Para], cfg: "Config") -> list[tuple[str, str, str]]:
    """Cut paragraphs into passages: (text, page_start, page_end). Greedy by paragraph up to
    `passage_words`, never above `passage_max_words` (a longer paragraph is cut at sentence
    ends). A passage ends where a sentence or clause ends if one lies between
    `passage_min_words` and the maximum, else it takes whole sentences from the next paragraph
    (a run with no sentence end at all is cut where the maximum is reached). A remainder below
    the minimum joins the last passage if that stays within the maximum.
    Consecutive passages share `overlap_paragraphs` paragraphs, fewer when those would be over
    half of `passage_words`. Paragraphs are separated by a blank line in the text."""
    target, lo, hi = (cfg.int("passage_words"), cfg.int("passage_min_words"),
                      cfg.int("passage_max_words"))
    pieces: list[_Piece] = []
    for p in paras:
        if p.page is None:
            raise ValueError("a paragraph has no page")
        if p.text.strip():
            pieces.extend(_chunks(_Piece(p.text, p.page, p.breaks, False), target, hi))
    return [(_join(chosen), chosen[0].page, chosen[-1].page_end)
            for chosen in _cut(pieces, target, lo, hi, cfg.int("overlap_paragraphs"))]


def _cut(pieces: list[_Piece], target: int, lo: int, hi: int, overlap: int, *, lead: int = 0,
         more_words: int = 0):
    """The passages `make_passages` makes of `pieces`, one after the other, each as the pieces it
    is made of. `lead`: how many of the first pieces are the overlap with a passage before them
    (to go on from the middle of a debate); `more_words`: words that follow `pieces` unseen.
    `crecsearch.joined` cuts a stretch of a debate again with this, to see how its passages met."""
    pieces = list(pieces)
    total = sum(p.words for p in pieces) + more_words
    start = done = 0  # done: words in pieces[:start]; lead: overlap pieces at start
    while start < len(pieces):
        j, words = start, 0
        best = None  # the last cut at a sentence end with at least `lo` words, past the overlap
        while j < len(pieces):
            w = pieces[j].words
            if j > start and words + w > hi:
                break
            words += w
            j += 1
            if j > start + lead and words >= lo and _TERMINAL.search(pieces[j - 1].text):
                best = (j, words)
                if words >= target:
                    break
        if j < len(pieces) and (best is None or best[0] != j):
            if best is not None:
                j, words = best
            else:  # no sentence end in reach: end on a whole sentence of the next paragraph
                parts = _split(pieces[j], max(1, target - words), hi - words)
                if parts is not None:
                    pieces[j:j + 1] = list(parts)
                    words += parts[0].words
                    j += 1
        if lead and j <= start + lead:  # nothing fits after the overlap: start afresh without it
            done += sum(p.words for p in pieces[start:start + lead])
            start, lead = start + lead, 0
            continue
        rest = total - done - words
        if 0 < rest < lo and words + rest <= hi:
            j = len(pieces)
        yield pieces[start:j]
        if j >= len(pieces):
            break
        k = min(overlap, j - start - 1)
        while k > 0 and sum(p.words for p in pieces[j - k:j]) > target // 2:
            k -= 1
        done += words - sum(p.words for p in pieces[j - k:j])
        start, lead = j - k, k
