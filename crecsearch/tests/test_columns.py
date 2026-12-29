import random

import pytest

from crecsearch.columns import Page, Word, margins, parse_hocr, rebuild


def _col(rnd, x0, x1, y, tag):
    out, x, j = [], x0, 0
    while True:
        w = rnd.randint(20, 90)
        if x + w > x1:
            return out
        out.append(Word(x, y, x + w, y + 20, f"{tag}w{j}"))
        x += w + rnd.randint(8, 16)
        j += 1


def _page(seed, ncol, *, joined=True, ruled=True, slivers=True, heading_at=None, rows=80):
    """A synthetic page: a running head, `ncol` justified columns of `rows` lines (some
    indented), Tesseract-style lines joined across the first gutter (plain, with a "||" glyph
    bridging it, or with a word ending in "!"), ragged facing-page sliver words fused onto
    the first column, and optionally a full-width heading after row `heading_at`."""
    rnd = random.Random(seed)
    W, cw = 1600, 1600 // ncol
    lines = [(Word(300, 10, 600, 30, "THE"), Word(700, 10, 760, 30, "633"),
              Word(900, 10, 1200, 30, "GLOBE"))]
    for i in range(rows):
        y = 100 + i * 30 + (40 if heading_at is not None and i > heading_at else 0)
        cols = [_col(rnd, 100 + c * cw + (25 if (i + c) % 4 == 0 else 0), 100 + (c + 1) * cw - 40, y,
                     f"{'LMR'[c]}{i}") for c in range(ncol)]
        rest = cols
        if ncol > 1 and joined and i % 3 == 0:
            a, b = cols[0][-1], cols[1][0]
            bridge = [Word(a.x1 + 3, y, b.x0 - 3, y + 20, "||")] if ruled and i % 2 else []
            lines.append(tuple(cols[0] + bridge + cols[1]))
            rest = cols[2:]
        elif ncol > 1 and ruled and i % 3 == 1:
            a = cols[0][-1]
            cols[0][-1] = Word(a.x0, a.y0, a.x1, a.y1, a.text + "!")
            lines.append(tuple(cols[0] + cols[1]))
            rest = cols[2:]
        for c in rest:
            lines.append(tuple(c))
        if slivers and i < 40:
            k = len(lines) - len(rest) if rest else len(lines) - 1
            sl = Word(rnd.randint(5, 40), y, rnd.randint(50, 65), y + 20, "sl")
            lines[k] = (sl,) + lines[k]
        if heading_at is not None and i == heading_at:
            lines.append((Word(400, y + 35, 1200, y + 55, "HEADING"),))
    return Page((0, 0, 1800, 3000), tuple(lines))


def _firsts(text):
    return [line.split()[0].split("w")[0] for line in text.split("\n")]


@pytest.mark.parametrize("ncol", [1, 2, 3])
@pytest.mark.parametrize("seed", range(8))
def test_columns_read_in_order(seed, ncol):
    out = rebuild(_page(seed, ncol))
    assert out.columns == ncol
    assert _firsts(out.text) == [f"{c}{i}" for c in "LMR"[:ncol] for i in range(80)]
    assert "sl" not in out.text.split() and "||" not in out.text
    assert out.head == ("THE 633 GLOBE",)


def test_words_after_a_rule_keep_their_text():
    out = rebuild(_page(1, 2))
    assert any(t.endswith("!") for t in out.text.split())  # the "!" is kept verbatim


def test_full_width_heading_starts_a_new_band():
    out = rebuild(_page(3, 3, heading_at=39))
    firsts = _firsts(out.text)
    k = firsts.index("HEADING")
    assert firsts[:k] == [f"{c}{i}" for c in "LMR" for i in range(40)]
    assert firsts[k + 1:] == [f"{c}{i}" for c in "LMR" for i in range(40, 80)]


def test_a_real_first_column_is_never_dropped_as_a_sliver():
    # the first column's lines start ragged (no peak): trimming to the second column's margin
    # would drop a third of the page, so nothing is dropped
    rnd = random.Random(5)
    lines = []
    for i in range(60):
        y = 100 + i * 30
        lines.append(tuple(_col(rnd, 100 + rnd.randint(0, 200), 700, y, f"L{i}")))
        lines.append(tuple(_col(rnd, 800, 1500, y, f"M{i}")))
    out = rebuild(Page(None, tuple(lines)))
    assert out.dropped == 0
    assert all(f"L{i}w0" in out.text + " ".join(out.head) for i in range(60))


def test_margins_need_support_and_merge_indents():
    starts = [100] * 30 + [125] * 10 + [600] * 30 + [1100] * 30 + [350, 820, 1400]
    assert margins(starts, 100, 1500) == [100, 600, 1100]
    assert margins([100] * 5, 100, 1500) == [100]


def test_empty_page():
    out = rebuild(Page(None, ()))
    assert (out.text, out.columns, out.words) == ("", 0, 0)


CHOCR = """<html><body>
<div class="ocr_page" title="bbox 0 0 100 100">
 <span class="ocr_line" title="bbox 1 1 50 10">
  <span class="ocrx_word" title="bbox 1 1 20 10">
   <span class="ocrx_cinfo" title="x_bboxes 1 1 5 10">M</span>
   <span class="ocrx_cinfo" title="x_bboxes 5 1 10 10">r</span>
   <span class="ocrx_cinfo" title="x_bboxes 10 1 12 10">.</span>
  </span>
  <span class="ocrx_word" title="bbox 25 1 50 10"><span class="ocrx_cinfo">J</span><span>&amp;</span><span>B</span></span>
 </span>
 <span class="ocr_line" title="bbox 1 20 50 30"></span>
</div>
<div class="ocr_page" title="bbox 0 0 100 100"><span class="ocr_line"><span class="ocrx_word" title="bbox 2 2 3 3">x</span></span></div>
</body></html>"""


def test_parse_chocr_joins_character_spans():
    pages = parse_hocr(CHOCR)
    assert len(pages) == 2
    assert pages[0].bbox == (0, 0, 100, 100)
    assert [[w.text for w in line] for line in pages[0].lines] == [["Mr.", "J&B"]]
    assert pages[0].lines[0][0] == Word(1, 1, 20, 10, "Mr.")
    assert [[w.text for w in line] for line in pages[1].lines] == [["x"]]
