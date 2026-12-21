"""How one unit goes from its PDF's text layer to the passages the index holds, page by page.

For a scanned bound unit (CRECB-scanned) each PDF page shows:

- every line of the text layer as kept, with what happened to it: cut before the unit's own
  opening or from the next unit's opening on (`ocr.trim`), dropped as a running head, page
  number, signature mark or debris (`ocr.edge_marks`), or kept; a line-end hyphen joined or kept
  (Ruling I); words that look garbled;
- the paragraphs `ocr.clean` makes of it (a paragraph running over a page break is shown on both
  pages, its second piece marked as continued);
- the passages starting on it, as the index stores them (or, for a unit not in the index, as the
  current code would cut them), each with the paragraphs it repeats from the passage before;
- quality flags: lines that look like two columns joined, the share of garbled words, the
  hyphens kept, a page with little or no text.

Other sources (text from govinfo, not OCR) get the raw text split at form feeds and the passages
only. Nothing here touches the network, the index or the raw files: the caller passes them in.
"""
from __future__ import annotations

import re
import statistics
from dataclasses import asdict, dataclass, field
from datetime import date
from typing import TYPE_CHECKING, Collection, Iterable, Sequence

from crecsearch import ocr
from crecsearch.model import Debate, Passage
from crecsearch.passages import Para, make_passages
from crecsearch.sources import RawUnit
from crecsearch.sources.govinfo_articles import PUBLIC

if TYPE_CHECKING:
    from crecsearch.config import Config

__all__ = ["Chunk", "Line", "PageTrace", "UnitTrace", "WordCheck", "joined_columns", "trace"]

# a page counts as two columns read across when more than JOINED_SHARE of its lines (of more than
# JOINED_MIN_CHARS characters) are longer than JOINED_FACTOR x the page's median line length;
# pages of fewer than JOINED_MIN_LINES such lines are not judged (the to-do list's heuristic)
JOINED_SHARE = 0.2
JOINED_FACTOR = 1.6
JOINED_MIN_LINES = 20
JOINED_MIN_CHARS = 5
SHORT_PAGE_LINES = 5      # a page with fewer kept lines than this is flagged
REPEATED_WORD = 3         # a word seen this often in the unit is taken as a real word
# a word: no whitespace and no run of leader characters (`Grant _______ ------Iberia`)
_TOKEN = re.compile(r"(?:(?![_\-.•·~]{2})[^\s_])+")
_EDGE = "\"'“”‘’()[]{}.,;:!?*—–-"
_ORDINAL = re.compile(r"^\d+(?:st|nd|rd|th|d)$", re.IGNORECASE)
_BILL = re.compile(r"^(?:[A-Z]{1,6}\.?)+-?\d+[A-Za-z]?$")  # H.R.1234, S.5, J.Res.2, 18a
_MIXED = re.compile(r"[A-Za-z]\d|\d[A-Za-z]")
_ODD = re.compile(r"[^A-Za-z0-9.,;:'\"!?()\[\]\-$%&/§*“”‘’—–]")
_LOWER = re.compile(r"^[a-z]+$")
_SUFFIXES = ("ing", "ed", "es", "s", "ly", "er", "est", "d", "ment", "ness")


class WordCheck:
    """Which words look garbled: letters and digits mixed (`req11`, `1l`), odd characters
    (`·man's`), or (with a word list) a lower-case word in neither the list, nor the list after
    common endings are taken off, nor repeated REPEATED_WORD times in the unit."""

    def __init__(self, words: Collection[str] | None = None):
        self.words = {w.lower() for w in words} if words else set()
        self.extra: set[str] = set()

    @property
    def has_list(self) -> bool:
        return bool(self.words)

    def known(self, word: str) -> bool:
        if word in self.words or word in self.extra:
            return True
        for suf in _SUFFIXES:
            if word.endswith(suf) and len(word) - len(suf) >= 2:
                stem = word[:-len(suf)]
                if stem in self.words or stem + "e" in self.words:
                    return True
                if len(stem) > 2 and stem[-1] == stem[-2] and stem[:-1] in self.words:
                    return True  # stopped, admitted
                if stem.endswith("i") and stem[:-1] + "y" in self.words:
                    return True  # carried, studies
        return False

    def suspicious(self, token: str) -> bool:
        core = token.strip(_EDGE)
        if not core or not any(c.isalpha() for c in core):
            return False
        if _ODD.search(core):
            return True
        if _MIXED.search(core):
            return not (_ORDINAL.match(core) or _BILL.match(core))
        if self.words and _LOWER.match(core) and len(core) >= 3:
            return not self.known(core)
        return False


@dataclass
class Line:
    text: str
    status: str                 # kept, dropped, cut-before, cut-after
    note: str = ""              # why it was dropped or cut
    hyphen: str = ""            # "joined", "kept" (a line-end hyphen), "soft"
    bad: list[tuple[int, int]] = field(default_factory=list)  # garbled words: (start, end)


@dataclass
class Piece:
    """A paragraph's text on one page."""
    text: str
    paragraph: int              # the paragraph's number in the unit (from 0)
    continued: bool             # the paragraph began on an earlier page
    heading: bool


@dataclass
class Chunk:
    passage_id: str
    ordinal: int                # in its debate
    number: int                 # in the unit (from 0)
    debate_id: str
    heading: str
    text: str
    words: int
    page_start: str
    page_end: str
    citation: str
    pdf_start: int | None       # PDF page (from 0) it starts on; None if not found
    pdf_end: int | None
    overlap: int = 0            # characters at its start repeated from the passage before
    context: str = ""


@dataclass
class PageTrace:
    index: int                  # PDF page, from 0
    printed: str | None         # the printed page read from its running header
    lines: list[Line]
    pieces: list[Piece]
    chunks: list[int]           # numbers of the chunks starting on it
    flags: dict


@dataclass
class UnitTrace:
    source: str
    unit_id: str
    package_id: str
    title: str
    date: str | None
    chamber: str | None
    volume: str | None
    pdf_url: str | None
    scanned: bool
    stage: str | None           # the unit's stage in the progress file
    error: str | None           # its last error (refused, failed)
    refused: str | None         # why its page numbers were refused
    chunks_from: str            # "index", "current code", "none"
    drift: str | None           # how the index differs from what the current code makes
    notes: list[str]
    pages: list[PageTrace]
    chunks: list[Chunk]
    summary: dict
    word_list: bool

    def to_json(self) -> dict:
        return asdict(self)


# ---- per-page checks ---------------------------------------------------------------------------
def joined_columns(lines: Sequence[str]) -> tuple[bool, float]:
    """(looks joined, share of long lines) for a page's lines (see JOINED_*)."""
    lengths = [len(x.strip()) for x in lines if len(x.strip()) > JOINED_MIN_CHARS]
    if len(lengths) < JOINED_MIN_LINES:
        return False, 0.0
    med = statistics.median(lengths)
    share = sum(1 for n in lengths if n > JOINED_FACTOR * med) / len(lengths)
    return share > JOINED_SHARE, round(share, 3)


def _bad_spans(text: str, check: WordCheck) -> list[tuple[int, int]]:
    return [(m.start(), m.end()) for m in _TOKEN.finditer(text) if check.suspicious(m.group(0))]


def _flags(page: PageTrace, raw_lines: Sequence[str]) -> dict:
    kept = [ln for ln in page.lines if ln.status == "kept"]
    tokens = sum(sum(1 for m in _TOKEN.finditer(ln.text) if any(c.isalpha() for c in m.group(0)))
                 for ln in kept)
    bad = sum(len(ln.bad) for ln in kept)
    joined, share = joined_columns(raw_lines)
    return {
        "joined_columns": joined, "long_line_share": share,
        "words": tokens, "garbled": bad,
        "garbled_share": round(bad / tokens, 3) if tokens else 0.0,
        "hyphens_kept": sum(1 for ln in kept if ln.hyphen == "kept"),
        "hyphens_joined": sum(1 for ln in kept if ln.hyphen in ("joined", "soft")),
        "kept_lines": len(kept),
        "dropped_lines": sum(1 for ln in page.lines if ln.status == "dropped"),
        "cut_lines": sum(1 for ln in page.lines if ln.status.startswith("cut")),
        "short": len(kept) < SHORT_PAGE_LINES,
    }


# ---- chunks ------------------------------------------------------------------------------------
def _overlap(prev: str, cur: str) -> int:
    """Characters at the start of `cur` that are whole paragraphs ending `prev`."""
    a, b = prev.split("\n\n"), cur.split("\n\n")
    for k in range(min(len(a), len(b)) - 1, 0, -1):
        if a[-k:] == b[:k]:
            return len("\n\n".join(b[:k]))
    return 0


def _chunks(debates: Iterable[tuple[Debate, Sequence[Passage]]], where: dict[str, int]) -> list[Chunk]:
    out: list[Chunk] = []
    for d, ps in debates:
        prev = None
        for p in ps:
            out.append(Chunk(
                passage_id=p.passage_id, ordinal=p.ordinal, number=len(out), debate_id=d.debate_id,
                heading=d.heading, text=p.text, words=len(p.text.split()), page_start=p.page_start,
                page_end=p.page_end, citation=p.citation, pdf_start=where.get(p.page_start),
                pdf_end=where.get(p.page_end), overlap=_overlap(prev, p.text) if prev else 0,
                context=p.context))
            prev = p.text
    return out


def _draft_debates(unit_id: str, source: str, day: date | None, paras: list[Para],
                   cfg: "Config") -> list[tuple[Debate, list[Passage]]]:
    """Passages as `split` would cut these paragraphs, without a unit (one that can't be parsed:
    refused page numbers)."""
    out = []
    for heading, group in ocr.split_debates(paras):
        if not group:
            continue
        n = len(out)
        d = Debate(source=source, debate_id=f"{unit_id}-d{n}", unit_id=unit_id,
                   heading=heading or f"(page {group[0].page})", date=day or date(1, 1, 1),
                   chamber="", ordinal=n)
        ps = [Passage(source=source, passage_id=f"{d.debate_id}-p{i}", debate_id=d.debate_id,
                      ordinal=i, text=text, page_start=a, page_end=b, citation="", pdf_url="",
                      scanned=True)
              for i, (text, a, b) in enumerate(make_passages(group, cfg))]
        out.append((d, ps))
    return out


def _drift(stored: list[tuple[Debate, Sequence[Passage]]],
           current: list[tuple[Debate, Sequence[Passage]]]) -> str | None:
    a = [p.text for _, ps in stored for p in ps]
    b = [p.text for _, ps in current for p in ps]
    if a == b:
        return None
    same = sum(1 for x, y in zip(a, b) if x == y)
    return (f"The index holds {len(a)} passages for this unit; the current code would make "
            f"{len(b)} ({same} identical). The index was built with older code or settings.")


# ---- the trace -------------------------------------------------------------------------------
def trace(raw: RawUnit, src, cfg: "Config", *,
          stored: list[tuple[Debate, Sequence[Passage]]] | None = None,
          check: WordCheck | None = None, stage: str | None = None,
          error: str | None = None) -> UnitTrace:
    """The trace of `raw` read by source `src`; `stored`: its debates and passages in the index
    (None: not indexed)."""
    check = check or WordCheck()
    from crecsearch.sources.crecb_scanned import ScannedSource

    if isinstance(src, ScannedSource):
        return _trace_scanned(raw, src, cfg, stored, check, stage, error)
    return _trace_text(raw, src, cfg, stored, check, stage, error)


def _parse(src, raw: RawUnit, cfg: "Config"):
    """(unit, current debates, error)."""
    try:
        unit = src.parse(raw)
    except Exception as e:  # refused or broken: shown, not raised
        return None, None, str(e) if isinstance(e, ValueError) else f"{type(e).__name__}: {e}"
    try:
        return unit, src.split(unit, raw, cfg), None
    except Exception as e:
        return unit, None, str(e)


def _finish(t: UnitTrace) -> UnitTrace:
    pages = t.pages
    t.summary = {
        "pages": len(pages),
        "passages": len(t.chunks),
        "words": sum(c.words for c in t.chunks),
        "joined_pages": [p.index for p in pages if p.flags.get("joined_columns")],
        "worst_pages": [p.index for p in sorted(pages, key=lambda p: -p.flags.get("garbled_share", 0))
                        if p.flags.get("garbled_share", 0) > 0][:5],
        "short_pages": [p.index for p in pages if p.flags.get("short")],
        "garbled_share": round(sum(p.flags.get("garbled", 0) for p in pages)
                               / max(1, sum(p.flags.get("words", 0) for p in pages)), 3),
        "passage_words": {"min": min((c.words for c in t.chunks), default=0),
                          "max": max((c.words for c in t.chunks), default=0),
                          "median": statistics.median([c.words for c in t.chunks]) if t.chunks else 0},
    }
    return t


def _trace_scanned(raw, src, cfg, stored, check, stage, error) -> UnitTrace:
    s = raw.summary
    title, given = src._title_and_chamber(s)
    from crecsearch.sources.crecb_scanned import title_date

    day = title_date(title)
    notes: list[str] = []
    if day is None:
        notes.append(f"No date in the title {title!r}; read as a plain text unit.")
        return _trace_text(raw, src, cfg, stored, check, stage, error, notes=notes)
    own = src._read(raw, given, day)
    cut, numbers = own.cut, own.numbers
    text = ocr._strip_controls(own.text)
    raw_pages = [ocr._lines(p) for p in text.split("\f")]

    # words seen often in the unit count as real (names, terms of art)
    counts: dict[str, int] = {}
    for m in re.finditer(r"[a-z]+", text):
        counts[m.group(0)] = counts.get(m.group(0), 0) + 1
    check.extra = {w for w, n in counts.items() if n >= REPEATED_WORD}

    words = ocr.vocabulary(cut.text, numbers)
    stop = cut.stop or (len(raw_pages), 0)
    pages: list[PageTrace] = []
    kept_seq: list[Line] = []
    for p, lines in enumerate(raw_pages):
        out: list[Line] = []
        lo = cut.begin[1] if p == cut.begin[0] else (0 if p > cut.begin[0] else len(lines))
        hi = stop[1] if p == stop[0] else (len(lines) if p < stop[0] else 0)
        hi = max(lo, hi)
        marks = ocr.edge_marks(lines[lo:hi], numbers[p])
        for i, line in enumerate(lines):
            if i < lo:
                out.append(Line(line, "cut-before", "before this unit's opening"))
            elif i >= hi:
                out.append(Line(line, "cut-after", "the next unit's text"))
            elif (i - lo) in marks:
                out.append(Line(line, "dropped", marks[i - lo]))
            else:
                ln = Line(line, "kept", bad=_bad_spans(line, check))
                out.append(ln)
                if line.strip():
                    kept_seq.append(ln)
        pages.append(PageTrace(p, numbers[p], out, [], [], {}))
    for ln, nxt in zip(kept_seq, kept_seq[1:]):
        body, after = ln.text.strip(), nxt.text.strip()
        if body.endswith(ocr.SOFT_HYPHEN):
            ln.hyphen = "soft"
        elif body.endswith("-") and len(body) > 1 and body[-2].isalpha() and after[:1].islower():
            left = re.search(r"[A-Za-z]*-$", body).group(0)[:-1]
            right = re.match(r"[A-Za-z]*", after).group(0)
            ln.hyphen = "kept" if ocr._keep_hyphen(left, right, words) else "joined"

    # paragraphs, placed on PDF pages through their printed page (or a PDF label if refused)
    labels = list(numbers) if own.refused is None else [f"PDF {i + 1}" for i in range(len(raw_pages))]
    where: dict[str, int] = {}
    for i, lab in enumerate(labels):
        if lab is not None:
            where.setdefault(lab, i)
    vocab = ocr.vocabulary(cut.text, labels)
    paras: list[Para] = []
    for ch, seg in cut.segments:
        if own.refused is None:
            paras += ocr.clean(seg, numbers, words=vocab)
        else:
            paras += ocr.clean(seg, labels, words=vocab)
    last = 0
    for n, para in enumerate(paras):
        for k, piece in enumerate(ocr._split_at_pages(para)):
            idx = where.get(piece.page, last) if piece.page is not None else last
            last = idx
            pages[idx].pieces.append(Piece(piece.text, n, k > 0, ocr.is_heading(para.text)))

    unit, current, why = _parse(src, raw, cfg)
    if why and not error:
        error = why
    if stored:
        chunks_from, debates = "index", stored
    elif current is not None:
        chunks_from, debates = "current code", current
    elif paras:
        chunks_from = "current code (draft: not indexable)"
        debates = _draft_debates(raw.ref.granule_id, raw.ref.source, day, paras, cfg)
    else:
        chunks_from, debates = "none", []
    chunks = _chunks(debates, where)
    for c in chunks:
        if c.pdf_start is not None:
            pages[c.pdf_start].chunks.append(c.number)
    for p in pages:
        p.flags = _flags(p, raw_pages[p.index])

    notes += list(cut.notes) + list(own.page_notes)
    if not cut.start_found:
        notes.append("Its opening was not found on the first two PDF pages, so all text before "
                     "is kept.")
    if not cut.end_found:
        notes.append("No next unit's opening on its last pages, so all text to the end is kept.")
    package = s.get("_package") or {}
    t = UnitTrace(
        source=raw.ref.source, unit_id=raw.ref.granule_id, package_id=raw.ref.package_id,
        title=title, date=day.isoformat(), chamber=given or cut.chamber,
        volume=str(package.get("volume")) if package.get("volume") else None,
        pdf_url=f"{PUBLIC}/content/pkg/{raw.ref.package_id}/pdf/{raw.ref.granule_id}.pdf",
        scanned=True, stage=stage, error=error, refused=own.refused, chunks_from=chunks_from,
        drift=_drift(stored, current) if stored and current is not None else None,
        notes=notes, pages=pages, chunks=chunks, summary={}, word_list=check.has_list)
    return _finish(t)


def _trace_text(raw, src, cfg, stored, check, stage, error, *, notes=None) -> UnitTrace:
    """A unit whose text came from govinfo as text (no OCR): its body split at form feeds, the
    passages placed by their page labels where those can be found, else on the first page."""
    body = raw.html.decode("utf-8", errors="replace")
    chunks_pages = body.split("\f")
    unit, current, why = _parse(src, raw, cfg)
    if why and not error:
        error = why
    debates = stored or current or []
    chunks = _chunks(debates, {})
    pages = []
    for i, page in enumerate(chunks_pages):
        lines = [Line(x, "kept") for x in page.split("\n")]
        pages.append(PageTrace(i, None, lines, [], [], {}))
    for c in chunks:
        c.pdf_start = c.pdf_end = 0
        pages[0].chunks.append(c.number)
    for p in pages:
        p.flags = _flags(p, [ln.text for ln in p.lines])
    s = raw.summary
    t = UnitTrace(
        source=raw.ref.source, unit_id=raw.ref.granule_id, package_id=raw.ref.package_id,
        title=(unit.title if unit else str(s.get("title") or raw.ref.granule_id)),
        date=unit.date.isoformat() if unit else None, chamber=unit.chamber if unit else None,
        volume=str(unit.volume) if unit else None,
        pdf_url=unit.pdf_url if unit and unit.pdf_url.startswith(PUBLIC) else None,
        scanned=False, stage=stage, error=error, refused=None,
        chunks_from="index" if stored else ("current code" if current else "none"),
        drift=_drift(stored, current) if stored and current is not None else None,
        notes=list(notes or []), pages=pages, chunks=chunks, summary={}, word_list=check.has_list)
    return _finish(t)
