"""Reading order for scanned multi-column pages, from OCR word boxes (hOCR / Internet Archive chOCR).

Tesseract's own lines often run straight across a gutter, so plain OCR text mixes the columns
line by line. Here each page is rebuilt from its word boxes:

- column margins are the peaks of where lines start (justified text starts every line of a column
  at the same x), so no column count or equal width is assumed;
- a line is split where it crosses a margin at a gutter-sized gap, or at a printed column rule
  (a "|" / "||" glyph, or a word ending in ! ) ] } just before the margin);
- a piece that still spans a margin (a heading across the page) is a full-width row: it ends the
  band above it, and the band below starts again with the first column;
- words left of the first margin, or right of the text block, are slivers of the facing page and
  are dropped, unless that would drop more than a tenth of the page (then it is a real column);
- lines in the top strip of the page (the running head) come first.

The text is verbatim: rule glyphs are removed, nothing else is changed.
"""
from __future__ import annotations

import html as _html
import re
from dataclasses import dataclass

_TOKEN = re.compile(r"<(/?)([A-Za-z][\w:-]*)([^>]*)>|([^<]+)")
_CLASS = re.compile(r"""class\s*=\s*['"]([^'"]+)['"]""")
_TITLE = re.compile(r"""title\s*=\s*['"]([^'"]+)['"]""")
_BBOX = re.compile(r"bbox\s+(-?\d+)\s+(-?\d+)\s+(-?\d+)\s+(-?\d+)")
_LINE_CLASSES = ("ocr_line", "ocr_caption", "ocr_textfloat", "ocr_header")
RULES = "|¦"
RULE_ENDS = "!)]}"
HEAD_STRIP = 0.02     # of the text height: the running head
SLIVER_LIMIT = 0.10   # never drop more of a page's words than this as slivers


@dataclass(frozen=True)
class Word:
    x0: int
    y0: int
    x1: int
    y1: int
    text: str
    rule_after: bool = False  # a column rule printed right after this word


@dataclass(frozen=True)
class Page:
    bbox: tuple[int, int, int, int] | None
    lines: tuple[tuple[Word, ...], ...]


@dataclass(frozen=True)
class PageText:
    text: str              # body lines in reading order, "\n" between them
    head: tuple[str, ...]  # running-head lines (page number, date, title), top to bottom
    columns: int
    words: int
    dropped: int           # words dropped as facing-page slivers


def parse_hocr(text: str) -> list[Page]:
    """Pages of an hOCR or chOCR document. In chOCR every character is its own span inside the
    word, with layout whitespace between the spans; that whitespace is not part of the word."""
    pages: list[Page] = []
    stack: list[str] = []
    page_bbox = None
    lines: list[tuple[Word, ...]] | None = None
    line: list[Word] | None = None
    word: list | None = None

    def end_page():
        if lines is not None:
            pages.append(Page(page_bbox, tuple(lines)))

    for m in _TOKEN.finditer(text):
        close, name, attrs, data = m.groups()
        if data is not None:
            if word is not None:
                word[4].append(re.sub(r"\s+", "", _html.unescape(data)))
            continue
        if close:
            if not stack:
                continue
            kind = stack.pop()
            if kind == "ocrx_word" and word is not None:
                t = "".join(word[4])
                if t and line is not None:
                    line.append(Word(word[0], word[1], word[2], word[3], t))
                word = None
            elif kind == "ocr_line" and line is not None:
                if line and lines is not None:
                    lines.append(tuple(line))
                line = None
            continue
        if attrs.rstrip().endswith("/"):
            continue
        c = _CLASS.search(attrs or "")
        cls = c.group(1).split()[0] if c else ""
        t = _TITLE.search(attrs or "")
        b = _BBOX.search(t.group(1)) if t else None
        bb = tuple(int(v) for v in b.groups()) if b else None
        if cls == "ocr_page":
            end_page()
            page_bbox, lines = bb, []
        elif cls in _LINE_CLASSES and lines is not None:
            line, cls = [], "ocr_line"
        elif cls == "ocrx_word" and bb is not None:
            word = [*bb, []]
        stack.append(cls if cls in ("ocrx_word", "ocr_line") else name)
    end_page()
    return pages


def _pct(vals: list[float], q: float) -> float:
    vals = sorted(vals)
    return vals[min(len(vals) - 1, max(0, int(len(vals) * q)))]


def _strip_rules(line: tuple[Word, ...]) -> list[Word]:
    """Drop rule glyphs from a line, marking the word before each as followed by a rule."""
    out: list[Word] = []
    for w in line:
        core = w.text.strip(RULES)
        lead = core != w.text and w.text[0] in RULES
        trail = core != w.text and w.text[-1] in RULES
        if lead and out:
            out[-1] = Word(out[-1].x0, out[-1].y0, out[-1].x1, out[-1].y1, out[-1].text, True)
        if not core:
            continue
        ends = len(core) > 1 and core[-1] in RULE_ENDS and "(" not in core and "[" not in core
        out.append(Word(w.x0, w.y0, w.x1, w.y1, core, trail or ends))
    return out


def margins(starts: list[float], left: float, width: float) -> list[float]:
    """Column left margins: peaks of the line starts (1% bins, smoothed), merged when closer than
    15% of the text width; the leftmost always counts."""
    if len(starts) < 10 or width <= 0:
        return [left]
    bins = 100
    counts = [0] * (bins + 1)
    for x in starts:
        i = int((x - left) / width * bins)
        if 0 <= i <= bins:
            counts[i] += 1
    smooth = [sum(counts[max(0, i - 1):i + 2]) for i in range(bins + 1)]
    need = max(4, 0.06 * len(starts))
    peaks = [i for i in range(bins + 1) if smooth[i] >= need
             and smooth[i] >= max(smooth[max(0, i - 1):i + 2])]
    merged: list[int] = []
    for i in peaks:
        if merged and i - merged[-1] < 15:
            if smooth[i] > smooth[merged[-1]]:
                merged[-1] = i
            continue
        merged.append(i)
    out = []
    for i in merged:
        lo, hi = left + (i - 2) / bins * width, left + (i + 3) / bins * width
        near = [x for x in starts if lo <= x <= hi]
        out.append(_pct(near, 0.2) if near else left + i / bins * width)
    return out or [left]


def _segment_starts(lines: list[list[Word]], gap: float) -> list[float]:
    """Where runs of 3 or more words start, a run ending at a gap wider than `gap` (a gutter,
    or the space between a fused facing-page sliver and the text)."""
    out = []
    for ws in lines:
        run = [ws[0]]
        for a, b in zip(ws, ws[1:]):
            if b.x0 - a.x1 > gap:
                if len(run) >= 3:
                    out.append(run[0].x0)
                run = []
            run.append(b)
        if len(run) >= 3:
            out.append(run[0].x0)
    return out


def rebuild(page: Page) -> PageText:
    """The page's text in reading order (see the module docstring)."""
    raw = [ws for ws in (_strip_rules(line) for line in page.lines) if ws]
    raw = [sorted(ws, key=lambda w: w.x0) for ws in raw]
    total = sum(len(ws) for ws in raw)
    if not raw:
        return PageText("", (), 0, 0, 0)
    solid = [ws for ws in raw if len(ws) >= 4] or raw
    lo = _pct([ws[0].x0 for ws in solid], 0.01)
    hi = _pct([max(w.x1 for w in ws) for ws in solid], 0.99)
    W = max(hi - lo, 1)
    ms = margins(_segment_starts(raw, 0.015 * W), lo, W)

    def trim(first: float) -> tuple[list[list[Word]], int]:
        kept, dropped = [], 0
        for ws in raw:
            # leading words ending before the first margin are a sliver only if a gap follows them
            k = 0
            while k < len(ws) and ws[k].x1 <= first - 0.004 * W:
                k += 1
            if 0 < k < len(ws) and ws[k].x0 - ws[k - 1].x1 <= 0.015 * W:
                k = 0
            inside = [w for w in ws[k:] if w.x0 < hi + 0.004 * W]
            dropped += len(ws) - len(inside)
            if inside:
                kept.append(inside)
        return kept, dropped

    kept, dropped = trim(ms[0])
    if dropped > SLIVER_LIMIT * total:
        kept, dropped = trim(lo)
    if not kept:
        return PageText("", (), len(ms), total, dropped)
    bounds = ms[1:]
    ytop = min(w.y0 for ws in kept for w in ws)
    ybot = max(w.y1 for ws in kept for w in ws)
    H = max(ybot - ytop, 1)
    head: list[tuple[float, str]] = []
    pieces: list[tuple[str, int, float, str]] = []  # ("F" full width | "C" column, col, y, text)
    for ws in kept:
        y = sum((w.y0 + w.y1) / 2 for w in ws) / len(ws)
        if y < ytop + HEAD_STRIP * H:
            head.append((y, " ".join(w.text for w in ws)))
            continue
        groups, cur = [], [ws[0]]
        for a, b in zip(ws, ws[1:]):
            gap = any(a.x1 < m + 0.01 * W and b.x0 > m - 0.015 * W and a.x0 < m - 0.02 * W
                      for m in bounds) and b.x0 - a.x1 > 0.012 * W
            ruled = a.rule_after and any(a.x1 < m + 0.06 * W and b.x0 > m - 0.06 * W for m in bounds)
            if gap or ruled:
                groups.append(cur)
                cur = []
            cur.append(b)
        groups.append(cur)
        for g in groups:
            gx0, gx1 = g[0].x0, max(w.x1 for w in g)
            text = " ".join(w.text for w in g)
            if any(gx0 < m - 0.03 * W and gx1 > m + 0.03 * W for m in bounds):
                pieces.append(("F", -1, y, text))
            else:
                pieces.append(("C", sum(1 for m in bounds if gx0 >= m - 0.03 * W), y, text))
    full = sorted(p[2] for p in pieces if p[0] == "F")

    def key(p):
        kind, col, y, _ = p
        above = sum(1 for f in full if f < y)
        return (above + 1, -1, y) if kind == "F" else (above, col, y)

    pieces.sort(key=key)
    head.sort()
    return PageText("\n".join(p[3] for p in pieces), tuple(t for _, t in head), len(ms), total,
                    dropped)
