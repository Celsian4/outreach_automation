"""Where a passage sits on its scanned page.

GovInfo's PDFs of the bound Record carry the position of every word. `page_words` reads them;
`place` lines a stored passage up with them and answers with boxes to draw over the page image:
one per printed line of the passage, and one per word the searcher asked for. All positions are
fractions of the page, measured from its top-left corner.

The passage in the index and the words in the PDF come from two different readings of the same
scan, so they never agree letter for letter. A passage is placed only when enough of it is found
in runs of words that agree: half of the whole passage, or a part of it that opens or closes the
page (the rest being on the page before or after). When unsure, `place` answers None and no
highlight is drawn: a stock phrase found on some other page is not a placement.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from difflib import SequenceMatcher
from typing import Sequence

from crecsearch.pagecache import PDFIUM, RendererMissing, can_render

__all__ = ["EDGE", "MIN_RUN", "MIN_SHARE", "MIN_WORDS", "WHOLE_SHARE", "Box", "Placement", "Word", "page_count",
           "page_words", "place"]

MIN_SHARE = 0.6   # of the passage's words inside the placed stretch that must be found on the page
MIN_WORDS = 8     # a shorter placed stretch is not trusted (a shorter passage must be found whole)
MIN_RUN = 3       # words in a row that must agree before a match counts
WHOLE_SHARE = 0.5 # of the whole passage found: enough to believe the placement wherever it is on the page
EDGE = 12         # page words from the page's first or last word that still count as its top or foot

_FILL = 5          # at most this many words between two matched runs are lit with them
_BAND_GAP = 0.04   # of the page's width: a wider jump along a line starts a new box (the gutter)
_FLAT = 0.0005     # of the page: a letter box thinner than this has no shape to measure
_BREAK_MARKS = "\ufffe\x02"                  # what PDFium puts where a word was broken at a line end
_HYPHENS = "-\u00ad\u2010" + _BREAK_MARKS
_TOKEN = re.compile(r"[^\W_]+")


@dataclass(frozen=True)
class Word:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float


@dataclass(frozen=True)
class Box:
    x0: float
    y0: float
    x1: float
    y1: float


@dataclass(frozen=True)
class Placement:
    bands: tuple[Box, ...]     # the passage: one box per printed line, never across the gutter
    marks: tuple[Box, ...]     # the searcher's words inside it
    starts_before: bool        # the passage began on an earlier page
    continues: bool            # the passage runs on past this page


# ---- reading a page -------------------------------------------------------------------------

def _open(pdf: bytes):
    if not can_render():
        raise RendererMissing("pypdfium2 is needed to read word positions: pip install 'crecsearch[viewer]'")
    import pypdfium2 as pdfium
    return pdfium.PdfDocument(pdf)


def page_count(pdf: bytes) -> int:
    with PDFIUM:
        doc = _open(pdf)
        try:
            return len(doc)
        finally:
            doc.close()


def page_words(pdf: bytes, page: int) -> list[Word]:
    """The words of one page (counted from 0) in the PDF's reading order, with their boxes."""
    with PDFIUM:   # one thread at a time inside PDFium, until everything opened here is closed
        doc = _open(pdf)
        try:
            if not 0 <= page < len(doc):
                raise IndexError(f"page {page} of a {len(doc)}-page PDF")
            sheet = doc[page]
            try:
                chars = sheet.get_textpage()
                try:
                    return _words(sheet, chars)
                finally:
                    chars.close()
            finally:
                sheet.close()
        finally:
            doc.close()


def _words(sheet, chars) -> list[Word]:
    if sheet.get_rotation():
        # shown turned, measured unturned: boxes would light the wrong part of the picture, and no
        # highlight is better than a wrong one
        return []
    width, height = sheet.get_width(), sheet.get_height()
    # The picture shows the page's crop box, and a letter's box is measured from the corner of the
    # whole scan: many bound-Record PDFs are trimmed a few points in from each edge.
    shown_left, shown_bottom = sheet.get_bbox()[:2]
    count = chars.count_chars()
    text = chars.get_text_range(0, count) if count else ""
    if len(text) != count:      # the two disagree on some PDFs: ask for each character by itself
        text = "".join((chars.get_text_range(i, 1) or " ")[:1] for i in range(count))
    words: list[Word] = []
    letters: list[str] = []
    box: list[float] = []

    def close() -> None:
        if letters and box and box[0] < box[2] and box[1] < box[3]:
            words.append(Word("".join(letters), *(round(min(max(v, 0.0), 1.0), 4) for v in box)))
        letters.clear()
        box.clear()

    for i, ch in enumerate(text):
        if ch.isspace() or ch == "\x00":
            close()
            continue
        letters.append(ch)
        if ch in _BREAK_MARKS:      # the rest of the word is on the next line: a word of its own
            close()
            continue
        left, bottom, right, top = chars.get_charbox(i)
        if right - left < width * _FLAT or top - bottom < height * _FLAT:
            # a letter with no drawn shape (the hidden text layer of a scan): the font's own box
            left, bottom, right, top = chars.get_charbox(i, loose=True)
        if right > left and top > bottom and width > 0 and height > 0:
            left, right, bottom, top = left - shown_left, right - shown_left, bottom - shown_bottom, top - shown_bottom
            x0, y0, x1, y1 = left / width, 1 - top / height, right / width, 1 - bottom / height
            box[:] = [min(box[0], x0), min(box[1], y0), max(box[2], x1), max(box[3], y1)] if box else [x0, y0, x1, y1]
    close()
    return words


# ---- placing a passage ----------------------------------------------------------------------

def _tokens(text: str) -> list[tuple[str, int, int]]:
    """[(token, start, end)]: letters and digits only, lower-cased."""
    return [(m.group().lower(), m.start(), m.end()) for m in _TOKEN.finditer(text)]


def _line_ends_after(word: Word, nxt: Word) -> bool:
    return nxt.x0 < word.x0 or not word.y0 <= (nxt.y0 + nxt.y1) / 2 <= word.y1


def _page_tokens(words: Sequence[Word]) -> tuple[list[str], list[tuple[int, ...]]]:
    """The page as tokens, and for each token the words it came from. A word broken at a line end
    ("contin-" / "ued") is one token that belongs to both halves."""
    tokens: list[str] = []
    owners: list[tuple[int, ...]] = []
    carry: tuple[str, int] | None = None      # the first half of a broken word, waiting for the rest
    for i, word in enumerate(words):
        found = [t for t, _, _ in _tokens(word.text)]
        if carry and found:
            tokens.append(carry[0] + found[0])
            owners.append((carry[1], i))
            found = found[1:]
        elif carry:
            tokens.append(carry[0])
            owners.append((carry[1],))
        carry = None
        text = word.text.rstrip()
        broken = found and text[-1:] in _HYPHENS and i + 1 < len(words) and (
            text[-1] in _BREAK_MARKS or _line_ends_after(word, words[i + 1]))
        if broken:
            carry = (found.pop(), i)
        tokens.extend(found)
        owners.extend((i,) for _ in found)
    if carry:
        tokens.append(carry[0])
        owners.append((carry[1],))
    return tokens, owners


def _free(blocks: list[tuple[int, int, int]], side: int, length: int) -> list[tuple[int, int]]:
    """The stretches of one side (0 the passage, 1 the page) that no block uses yet."""
    out, at = [], 0
    for block in sorted(blocks, key=lambda b: b[side]):
        if block[side] > at:
            out.append((at, block[side]))
        at = max(at, block[side] + block[2])
    if at < length:
        out.append((at, length))
    return out


def _blocks(passage: list[str], page: list[str]) -> list[tuple[int, int, int]]:
    """Runs of MIN_RUN or more tokens found in both: [(start in passage, start on page, length)],
    in passage order.

    First in reading order on both sides, which settles which of several places on the page a
    common phrase belongs to. Then whatever long stretch of the passage is still unplaced is
    looked for anywhere else on the page: on a page whose PDF text runs straight across both
    columns, the top of the right column comes before the bottom of the left one."""
    matcher = SequenceMatcher(None, passage, page, autojunk=False)
    blocks = [(b.a, b.b, b.size) for b in matcher.get_matching_blocks() if b.size >= MIN_RUN]
    while True:
        best = None
        for alo, ahi in _free(blocks, 0, len(passage)):
            if ahi - alo < MIN_WORDS:
                continue
            for blo, bhi in _free(blocks, 1, len(page)):
                if bhi - blo < MIN_WORDS:
                    continue
                m = matcher.find_longest_match(alo, ahi, blo, bhi)
                if m.size >= MIN_WORDS and (best is None or m.size > best[2]):
                    best = (m.a, m.b, m.size)
        if best is None:
            return sorted(blocks)
        blocks.append(best)


def _stretch(blocks: list[tuple[int, int, int]]) -> list[tuple[int, int, int]]:
    """The neighbouring blocks that place the most of the passage. A block joins its neighbours
    only when it adds more than the unplaced words between them take away, which keeps at least
    MIN_SHARE of the stretch found and leaves out a stock phrase that turns up far from the rest."""
    cost = MIN_SHARE / (1 - MIN_SHARE)
    best: tuple[float, int, int] | None = None      # score, first block, last block
    score, first = 0.0, 0
    for i, (a, _, size) in enumerate(blocks):
        joined = score + size - cost * (a - (blocks[i - 1][0] + blocks[i - 1][2])) if i else -1.0
        if joined >= size:
            score = joined
        else:
            score, first = float(size), i
        if best is None or score > best[0]:
            best = (score, first, i)
    return blocks[best[1]:best[2] + 1] if best else []


def _bands(words: Sequence[Word], lit: list[int]) -> tuple[Box, ...]:
    bands: list[list[float]] = []
    for i in lit:
        w = words[i]
        band = bands[-1] if bands else None
        middle = (w.y0 + w.y1) / 2
        if band and band[1] <= middle <= band[3] and w.x0 <= band[2] + _BAND_GAP and w.x1 >= band[0] - _BAND_GAP:
            band[:] = [min(band[0], w.x0), min(band[1], w.y0), max(band[2], w.x1), max(band[3], w.y1)]
        else:
            bands.append([w.x0, w.y0, w.x1, w.y1])
    return tuple(Box(*b) for b in bands)


def place(text: str, spans: Sequence[tuple[int, int]], words: Sequence[Word]) -> Placement | None:
    """Where `text` sits among a page's `words`, or None when it cannot be placed with confidence.
    `spans` are (start, end) character positions in `text` of the words to mark."""
    passage = _tokens(text)
    page, owners = _page_tokens(words)
    if not passage or not page:
        return None
    kept = _stretch(_blocks([t for t, _, _ in passage], page))
    if not kept:
        return None
    start, end = kept[0][0], kept[-1][0] + kept[-1][2]
    placed = sum(size for _, _, size in kept)
    if end - start < min(MIN_WORDS, len(passage)) or placed / (end - start) < MIN_SHARE:
        return None
    # A part of the passage is believed only where a page break explains the rest: what comes
    # before the part must be on the page before (so the part opens this page), what comes after
    # it on the next (so the part closes this page). A stock phrase that turns up in the middle
    # of some other page is neither. With half of the whole passage found, it is here regardless
    # (the rest was read differently by the two readings of the scan).
    at_top = min(b for _, b, _ in kept) <= EDGE
    at_foot = len(page) - max(b + size for _, b, size in kept) <= EDGE
    cut_before, cut_after = start >= MIN_WORDS, len(passage) - end >= MIN_WORDS
    if placed / len(passage) < WHOLE_SHARE and ((cut_before and not at_top) or (cut_after and not at_foot)):
        return None

    lit: set[int] = set()
    on_page: dict[int, int] = {}      # passage token -> page token
    for n, (a, b, size) in enumerate(kept):
        for k in range(size):
            on_page[a + k] = b + k
            lit.update(owners[b + k])
        if n:      # the misread word or two between this run and the one before it
            before = kept[n - 1]
            gap_from, gap_to = before[1] + before[2], b
            if a > before[0] + before[2] and 0 < gap_to - gap_from <= _FILL:
                for t in range(gap_from, gap_to):
                    lit.update(owners[t])

    marked: set[int] = set()
    for lo, hi in spans:
        for n, (_, s, e) in enumerate(passage):
            if s < hi and e > lo and n in on_page:
                marked.update(owners[on_page[n]])
    return Placement(
        bands=_bands(words, sorted(lit)),
        marks=tuple(Box(w.x0, w.y0, w.x1, w.y1) for w in (words[i] for i in sorted(marked))),
        starts_before=cut_before and at_top,
        continues=cut_after and at_foot,
    )
