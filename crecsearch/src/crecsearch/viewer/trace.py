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

The Globe (Internet Archive scans) gets the same, page by page (leaf by leaf): the running head
the word boxes gave, the head lines dropped from the text, leaves left out (no agreed page number
or session), and each leaf's printed page, date and session.

Passages are placed by matching their words against the kept OCR lines (`_align`), so each page
shows the part of every passage that lies on it, and each kept line knows its passages. Other
sources (text from govinfo, not OCR) get the raw text split at form feeds and the passages only. Nothing here touches the network, the index or the raw files: the caller passes them in.
"""
from __future__ import annotations

import bisect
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
    chunks: list[int] = field(default_factory=list)  # passages holding words of this line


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
    aligned: bool = False       # its words were found in the OCR lines
    parts: list[dict] = field(default_factory=list)  # [{page, text, first, last}] per PDF page


@dataclass
class PageTrace:
    index: int                  # PDF page, from 0
    printed: str | None         # the printed page read from its running header
    lines: list[Line]
    pieces: list[Piece]
    chunks: list[int]           # numbers of the chunks with words on it, in order
    flags: dict
    label: str = ""             # what else is known of the page (Globe: session, date)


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
    scan: str | None = None     # "pdf" (govinfo PDF pages), "archive" (Internet Archive leaves)
    #                             or "local" (an imported unit's PDF, from inspect --pdfs DIR)

    def to_json(self) -> dict:
        return asdict(self)

    def head_json(self) -> dict:
        """The unit without its lines, paragraphs and passage texts (a reel holds 1,300 pages:
        the page asks for one page at a time, `page_json`)."""
        out = {k: v for k, v in asdict(self).items() if k not in ("pages", "chunks")}
        out["pages"] = [{"index": p.index, "printed": p.printed, "label": p.label,
                         "flags": p.flags, "chunks": p.chunks} for p in self.pages]
        out["chunks"] = [{**{k: v for k, v in asdict(c).items() if k not in ("text", "parts")},
                          "overlap_words": len(c.text[:c.overlap].split())} for c in self.chunks]
        return out

    def page_json(self, index: int) -> dict:
        p = self.pages[index]
        parts = []
        for n in p.chunks:
            c = self.chunks[n]
            for part in c.parts:
                if part["page"] == index:
                    parts.append({"chunk": n, **part})
        return {"index": index, "lines": [asdict(ln) for ln in p.lines],
                "pieces": [asdict(x) for x in p.pieces], "parts": parts}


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


# ---- placing passages on the OCR lines -------------------------------------------------------
ALIGN_GRAM = 5     # words matched to find where a passage starts and ends
ALIGN_TRIES = 40   # word positions tried at each end of a passage
ALIGN_CHECK = 30   # words compared to confirm a match ...
ALIGN_SHARE = 0.9  # ... of which this share must agree (OCR and passage text differ a little)
ALIGN_CANDIDATES = 400  # matches of one opening tried before giving up


_TOK = re.compile(r"[0-9a-z]+")
_TOK_ANY = re.compile(r"[0-9A-Za-z]+")


def _norm(token: str) -> str:
    return re.sub(r"[^0-9a-z]", "", token.lower())


def _stream(pages: list["PageTrace"]) -> list[tuple[str, int, int]]:
    """The kept lines' words (runs of letters and digits, lower case) in reading order, as
    (word, page, line); a word broken at a line end and joined is one word, on the line it
    starts on."""
    out: list[tuple[str, int, int]] = []
    carry: tuple[str, int, int] | None = None
    for p in pages:
        for i, ln in enumerate(p.lines):
            if ln.status != "kept" or not ln.text.strip():
                continue
            toks = _TOK.findall(ln.text.lower())
            if carry is not None and toks:
                toks[0] = carry[0] + toks[0]
                out.append((toks.pop(0), carry[1], carry[2]))
                carry = None
            elif carry is not None:
                out.append(carry)
                carry = None
            out += [(t, p.index, i) for t in toks]
            if ln.hyphen in ("joined", "soft") and out and out[-1][1:] == (p.index, i):
                carry = out.pop()
    if carry is not None:
        out.append(carry)
    return out


def _align(pages: list["PageTrace"], chunks: list["Chunk"]) -> None:
    """Find each passage's words among the kept OCR lines: its parts per page (the passage's
    words split where its matched span crosses a page) and, on each line, its passages. A
    passage not found keeps one part, on the page its first printed page maps to."""
    stream = _stream(pages)
    if not stream or not chunks:
        for c in chunks:
            c.parts = [{"page": c.pdf_start, "text": c.text, "first": None, "last": None}] \
                if c.pdf_start is not None else []
        return
    flat = " " + " ".join(w for w, _, _ in stream) + " "
    starts, at = [], 1
    for w, _, _ in stream:
        starts.append(at)
        at += len(w) + 1

    seq = [w for w, _, _ in stream]

    def find(toks: list[str], k: int, frm: int, back: bool = False) -> int | None:
        """Where toks[k:k+g] is in the stream at or after `frm`, checked against the ALIGN_CHECK
        words after it (or before it, `back`), so a common opening (`Mr. SMITH said that`) is
        not taken for the passage."""
        gram = " " + " ".join(toks[k:k + g]) + " "
        at = starts[frm] - 1 if frm < len(starts) else len(flat)
        for _ in range(ALIGN_CANDIDATES):
            pos = flat.find(gram, at)
            if pos < 0:
                return None
            hit = bisect.bisect_left(starts, pos + 1)
            if back:
                a, b = max(0, k + g - ALIGN_CHECK), k + g
                mine, theirs = toks[a:b], seq[max(0, hit + g - (b - a)):hit + g]
            else:
                mine, theirs = toks[k:k + ALIGN_CHECK], seq[hit:hit + ALIGN_CHECK]
            same = sum(x == y for x, y in zip(mine, theirs))
            if same >= ALIGN_SHARE * len(mine):
                return hit
            at = pos + 1
        return None

    cursor = 0
    for c in chunks:
        words = [(m.start(), m.end(), m.group(0).lower()) for m in _TOK_ANY.finditer(c.text)]
        toks = [w[2] for w in words]
        g = min(ALIGN_GRAM, len(toks))
        begin = end = None
        for k in range(0, min(ALIGN_TRIES, len(toks) - g + 1)):
            hit = find(toks, k, cursor)
            if hit is not None:
                begin = max(0, hit - k)
                break
        if begin is not None:
            for k in range(len(toks) - g, max(-1, len(toks) - g - ALIGN_TRIES), -1):
                hit = find(toks, k, begin, back=True)
                if hit is not None:
                    end = min(len(stream), hit + (len(toks) - k))
                    break
        if begin is None or end is None or end <= begin:
            c.parts = [{"page": c.pdf_start, "text": c.text, "first": None, "last": None}] \
                if c.pdf_start is not None else []
            continue
        c.aligned = True
        cursor = begin
        span = stream[begin:end]
        by_page: list[list] = []  # [page, first line, last line, words]
        for _, pg, ln in span:
            if by_page and by_page[-1][0] == pg:
                by_page[-1][2] = ln
                by_page[-1][3] += 1
            else:
                by_page.append([pg, ln, ln, 1])
            line = pages[pg].lines[ln]
            if not line.chunks or line.chunks[-1] != c.number:
                line.chunks.append(c.number)
        total, done, parts = len(span), 0, []
        for pg, first, last, n in by_page:
            a = round(done / total * len(words))
            done += n
            b = round(done / total * len(words))
            if b <= a and pg != by_page[-1][0]:
                continue
            lo = words[a][0] if a < len(words) else len(c.text)
            hi = words[b - 1][1] if b >= 1 and b <= len(words) else len(c.text)
            parts.append({"page": pg, "text": c.text[lo:hi], "first": first, "last": last})
        parts[-1]["text"] = c.text[(words[round((total - by_page[-1][3]) / total * len(words))][0]
                                    if len(by_page) > 1 else 0):]
        c.parts = parts
        c.pdf_start, c.pdf_end = by_page[0][0], by_page[-1][0]


def _place(pages: list["PageTrace"], chunks: list["Chunk"]) -> None:
    """Align, then list on each page the passages with words on it."""
    _align(pages, chunks)
    for p in pages:
        p.chunks = []
    for c in chunks:
        for part in c.parts:
            if part["page"] is not None and c.number not in pages[part["page"]].chunks:
                pages[part["page"]].chunks.append(c.number)


def _mark_hyphens(kept: list["Line"], words: Collection[str]) -> None:
    """A kept line ending in a hyphen before a lower-case word: joined or kept (Ruling I)."""
    for ln, nxt in zip(kept, kept[1:]):
        body, after = ln.text.strip(), nxt.text.strip()
        if body.endswith(ocr.SOFT_HYPHEN):
            ln.hyphen = "soft"
        elif body.endswith("-") and len(body) > 1 and body[-2].isalpha() and after[:1].islower():
            left = re.search(r"[A-Za-z]*-$", body).group(0)[:-1]
            right = re.match(r"[A-Za-z]*", after).group(0)
            ln.hyphen = "kept" if ocr._keep_hyphen(left, right, words) else "joined"


def _repeated(text: str) -> set[str]:
    """Words seen often in the unit (names, terms of art): taken as real words."""
    counts: dict[str, int] = {}
    for m in re.finditer(r"[a-z]+", text):
        counts[m.group(0)] = counts.get(m.group(0), 0) + 1
    return {w for w, n in counts.items() if n >= REPEATED_WORD}


# ---- the trace -------------------------------------------------------------------------------
def trace(raw: RawUnit, src, cfg: "Config", *,
          stored: list[tuple[Debate, Sequence[Passage]]] | None = None,
          check: WordCheck | None = None, stage: str | None = None,
          error: str | None = None) -> UnitTrace:
    """The trace of `raw` read by source `src`; `stored`: its debates and passages in the index
    (None: not indexed)."""
    check = check or WordCheck()
    from crecsearch.sources.crecb_scanned import ScannedSource
    from crecsearch.sources.globe import GlobeSource

    if isinstance(src, ScannedSource):
        return _trace_scanned(raw, src, cfg, stored, check, stage, error)
    if isinstance(src, GlobeSource):
        return _trace_globe(raw, src, cfg, stored, check, stage, error)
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

    check.extra = _repeated(text)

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
    _mark_hyphens(kept_seq, words)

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
    _place(pages, chunks)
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
        notes=notes, pages=pages, chunks=chunks, summary={}, word_list=check.has_list, scan="pdf")
    return _finish(t)


def _trace_text(raw, src, cfg, stored, check, stage, error, *, notes=None) -> UnitTrace:
    """A unit whose text came from govinfo as text (no OCR): its body (tags removed) split at
    form feeds, every passage on the first page."""
    body = raw.html.decode("utf-8", errors="replace")
    if body.lstrip().startswith("<"):  # XML (Statutes) or HTML (daily Record): its text only
        import html as _html

        body = re.sub(r"<(?:br|p|section|paragraph|subsection|heading|num|pre|/pre)\b[^>]*>", "\n", body)
        body = _html.unescape(re.sub(r"<[^>]+>", "", body))
        body = re.sub(r"\n\s*\n+", "\n\n", body).strip()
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
        c.parts = [{"page": 0, "text": c.text, "first": None, "last": None}]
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
        notes=list(notes or []), pages=pages, chunks=chunks, summary={}, word_list=check.has_list,
        scan="pdf" if t_pdf(unit) else None)
    return _finish(t)


def t_pdf(unit) -> bool:
    return bool(unit and unit.pdf_url.startswith(PUBLIC))


_LEAF_LINK = re.compile(r"/page/n(\d+)\b|#page=(\d+)$")  # an IA leaf, or an imported PDF's page


def _trace_globe(raw, src, cfg, stored, check, stage, error) -> UnitTrace:
    """A Globe item, leaf by leaf (see the module's docstring)."""
    from crecsearch.sessions import session_label
    from crecsearch.sources.globe import head_line_marks

    s = raw.summary
    info = s.get("pages") or []
    texts = ocr._strip_controls(raw.html.decode("utf-8", errors="replace")).split("\f")
    notes: list[str] = []
    try:
        kept = {p["leaf"]: p for p in src._pages(raw, front=src.imported)}
    except Exception as e:
        kept = {}
        notes.append(f"Its leaves could not be read: {e}")
    check.extra = _repeated("\n".join(texts))
    pages: list[PageTrace] = []
    for i, text in enumerate(texts):
        meta = info[i] if i < len(info) else {}
        why = "running head (header blocks)" if s.get("pdf_url") else "running head (word boxes)"
        lines = [Line(h, "dropped", why) for h in meta.get("head") or []]
        body = ocr._lines(text)
        leaf = kept.get(i)
        label = ""
        if leaf is None:
            lines += [Line(x, "cut-before", "leaf left out: no agreed page number or session")
                      for x in body]
            printed = None
            label = "left out"
        else:
            heads = head_line_marks(text, leaf["page"], leaf["appendix"])
            rest = [k for k in range(len(body)) if k not in heads]
            edges = ocr.edge_marks([body[k] for k in rest], str(i))
            edge_at = {rest[j]: why for j, why in edges.items()}
            for k, x in enumerate(body):
                if k in heads:
                    lines.append(Line(x, "dropped", "running head line"))
                elif k in edge_at:
                    lines.append(Line(x, "dropped", edge_at[k]))
                else:
                    lines.append(Line(x, "kept", bad=_bad_spans(x, check)))
            printed = str(leaf["page"])
            c, n = leaf["session"]
            label = (f"{session_label(c, n)}{' Appendix' if leaf['appendix'] else ''} · "
                     f"{leaf['date'].isoformat()} · {leaf['chamber'] or 'chamber unknown'}")
            if leaf["kind"]:
                label += " · index and front matter" if leaf["kind"] == "index" else " · unnumbered"
            if meta.get("dropped"):
                label += f" · {meta['dropped']} sliver words dropped"
        pages.append(PageTrace(i, printed, lines, [], [], {}, label))
    kept_lines = [ln for p in pages for ln in p.lines if ln.status == "kept" and ln.text.strip()]
    labels = [str(p["leaf"]) for p in kept.values()]
    from crecsearch.sources.globe import _drop_head_lines

    joined = "\f".join(_drop_head_lines(p["text"], p["page"], p["appendix"]) for p in kept.values())
    words = ocr.vocabulary(joined, labels) if kept else set()
    _mark_hyphens(kept_lines, words)
    paras = ocr.clean(joined, labels, words=words) if kept else []
    for n, para in enumerate(paras):
        for k, piece in enumerate(ocr._split_at_pages(para)):
            idx = int(piece.page) if piece.page is not None and piece.page.isdigit() else 0
            pages[idx].pieces.append(Piece(piece.text, n, k > 0, ocr.is_heading(para.text)))

    unit, current, why = _parse(src, raw, cfg)
    if why and not error:
        error = why
    debates = stored or current or []
    chunks = _chunks(debates, {})
    own = {f"{p['link']}/mode/1up": i for i, p in enumerate(info) if p.get("link")}  # other scans' pages
    for c in chunks:
        link = next((p.pdf_url for _, ps in debates for p in ps if p.passage_id == c.passage_id), "") or ""
        m = _LEAF_LINK.search(link)
        leaf = (own.get(link) if own else int(m.group(1)) if m.group(1) else int(m.group(2)) - 1) if m else None
        c.pdf_start = c.pdf_end = leaf if leaf is not None and 0 <= leaf < len(pages) else None
    _place(pages, chunks)
    for p in pages:
        p.flags = _flags(p, [ln.text for ln in p.lines if ln.status != "dropped"])
    days = sorted(p["date"] for p in kept.values())
    left_out = [i for i in range(len(pages)) if i not in kept and texts[i].strip()]
    if left_out:
        notes.append(f"{len(left_out)} of {len(pages)} leaves left out (no agreed page number or "
                     f"session); they are greyed out.")
    t = UnitTrace(
        source=raw.ref.source, unit_id=raw.ref.granule_id, package_id=raw.ref.package_id,
        title=str(s.get("title") or raw.ref.granule_id),
        date=(days[0].isoformat() if days and days[0] == days[-1]
              else f"{days[0].isoformat()} to {days[-1].isoformat()}" if days else None),
        chamber=unit.chamber if unit else None, volume=str(s.get("volume") or "") or None,
        pdf_url=s.get("pdf_url") or f"https://archive.org/details/{raw.ref.granule_id}",
        scanned=True, stage=stage, error=error, refused=None,
        chunks_from="index" if stored else ("current code" if current else "none"),
        drift=_drift(stored, current) if stored and current is not None else None,
        notes=notes, pages=pages, chunks=chunks, summary={}, word_list=check.has_list,
        scan="local" if s.get("pdf_url") else "archive")
    return _finish(t)
