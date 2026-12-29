"""Placing a passage on its scanned page from the page's word positions."""
from __future__ import annotations

from pathlib import Path

import pytest

from crecsearch.locate import (EDGE, MIN_RUN, MIN_SHARE, MIN_WORDS, WHOLE_SHARE, Box, Placement, Word, page_count,
                               page_words, place)
from crecsearch.pagecache import can_render
from crecsearch.testing.fakes import make_pdf

FIXTURES = Path(__file__).parent / "fixtures"
HEAD = ["1873.", "CONGRESSIONAL", "RECORD.", "5"]
LINE1 = "The tariff on imported wool was debated at length".split()
LINE2 = "by Senators from the manufacturing States who favored protection".split()
LINE3 = "while members representing farming districts urged lower duties instead".split()
LINE4 = "and the question was finally referred to committee yesterday".split()
LINE5 = "it was again referred to committee without objection".split()


def layout(lines: list[list[str]], x: float = 0.08, top: int = 0) -> list[Word]:
    """One Word per token: lines 0.02 apart from line number `top`, 0.005 of the page per
    character, 0.005 between words."""
    out = []
    for k, line in enumerate(lines):
        at = x
        for text in line:
            width = 0.005 * len(text)
            out.append(Word(text, round(at, 4), round(0.02 * (top + k), 4), round(at + width, 4),
                            round(0.02 * (top + k) + 0.014, 4)))
            at += width + 0.005
    return out


def box_of(words: list[Word], text: str) -> Box:
    (w,) = [w for w in words if w.text == text]
    return Box(w.x0, w.y0, w.x1, w.y1)


def test_constants():
    assert (MIN_SHARE, MIN_WORDS, MIN_RUN) == (0.6, 8, 3)
    assert (WHOLE_SHARE, EDGE) == (0.5, 12)


def test_places_a_passage_and_marks_the_searchers_words():
    words = layout([HEAD, LINE1, LINE2, LINE3])
    text = " ".join(LINE1 + LINE2 + LINE3)
    at = text.index("wool")
    got = place(text, [(at, at + 4)], words)
    assert isinstance(got, Placement) and len(got.bands) == 3
    assert not got.starts_before and not got.continues
    assert [b.y0 for b in got.bands] == [0.02, 0.04, 0.06]  # the head line is not in it
    assert got.bands[0] == Box(0.08, 0.02, words[4 + len(LINE1) - 1].x1, 0.034)  # the whole first line
    assert got.marks == (box_of(words, "wool"),)


def test_punctuation_and_case_do_not_matter():
    words = layout([LINE1, LINE2])
    text = "the TARIFF, on imported wool; was debated at length by senators from the manufacturing states"
    assert len(place(text, [], words).bands) == 2


def test_a_word_broken_at_a_line_end_still_matches():
    for hyphen in ("-", "\ufffe"):
        words = layout([LINE1 + ["contin" + hyphen], ["ued"] + LINE2])
        got = place(" ".join(LINE1 + ["continued"] + LINE2), [(0, 3)], words)
        assert len(got.bands) == 2
        assert got.bands[0].x1 == words[len(LINE1)].x1 and got.bands[1].x0 == 0.08  # both halves are in


def test_a_hyphen_inside_a_line_is_not_joined():
    words = layout([["a", "well-", "known", "rule"] + LINE1])
    got = place(" ".join(["a", "well", "known", "rule"] + LINE1), [], words)
    assert got.bands == (Box(0.08, 0.0, words[-1].x1, 0.014),)  # from "a": "well" and "known" stay two words


def test_a_passage_that_runs_onto_the_next_page():
    first, second = layout([LINE1, LINE2]), layout([HEAD, LINE3, LINE4])
    text = " ".join(LINE1 + LINE2 + LINE3 + LINE4)
    on_first, on_second = place(text, [], first), place(text, [], second)
    assert on_first.continues and not on_first.starts_before and len(on_first.bands) == 2
    assert on_second.starts_before and not on_second.continues and len(on_second.bands) == 2


def test_columns_are_never_joined_across_the_gutter():
    words = layout([LINE1, LINE2], x=0.08) + layout([LINE3, LINE4], x=0.55)  # same heights, two columns
    got = place(" ".join(LINE1 + LINE2 + LINE3 + LINE4), [], words)
    assert len(got.bands) == 4 and all(b.x1 < 0.5 or b.x0 > 0.5 for b in got.bands)
    assert not got.continues and not got.starts_before


def test_a_page_whose_text_runs_across_both_columns_line_by_line():
    left, right = layout([LINE1, LINE2], x=0.08), layout([LINE3, LINE4], x=0.55)
    n1, n3 = len(LINE1), len(LINE3)
    words = left[:n1] + right[:n3] + left[n1:] + right[n3:]  # line 1 left, line 1 right, line 2 left, ...
    got = place(" ".join(LINE1 + LINE2 + LINE3 + LINE4), [], words)  # the passage reads down each column
    assert len(got.bands) == 4 and all(b.x1 < 0.5 or b.x0 > 0.5 for b in got.bands)
    assert not got.continues and not got.starts_before


def test_a_passage_that_is_not_on_the_page_is_not_placed():
    assert place("entirely different words about another subject altogether here", [], layout([LINE1, LINE2])) is None
    assert place("", [], layout([LINE1])) is None and place(" ".join(LINE1), [], []) is None


def test_scattered_single_words_are_not_a_placement():
    scattered = "the length was who by from wool at on protection States tariff debated favored"
    assert place(scattered, [], layout([LINE1, LINE2, LINE3])) is None


def test_a_few_stock_phrases_are_not_a_placement():
    # two three-word runs of the page inside forty other words: far too little of the passage
    other = [f"other{i}" for i in range(40)]
    text = " ".join(other[:15] + ["referred", "to", "committee"] + other[15:30] + ["the", "tariff", "on"] + other[30:])
    assert place(text, [], layout([LINE1, LINE4])) is None


def test_a_phrase_repeated_later_in_the_passage_does_not_stretch_the_placement():
    words = layout([LINE1, LINE2, LINE3, LINE4, LINE5])
    later = [f"later{i}" for i in range(30)] + ["again", "referred", "to", "committee"] + [f"after{i}" for i in range(10)]
    got = place(" ".join(LINE1 + LINE2 + LINE3 + LINE4 + later), [], words)
    assert len(got.bands) == 4 and got.continues and not got.starts_before  # LINE5 is not lit


def test_a_misread_word_or_two_does_not_stop_it():
    words = layout([LINE1, LINE2, LINE3, LINE4])
    tokens = LINE1 + LINE2 + LINE3 + LINE4
    tokens[10], tokens[25] = "Senat0rs", "dnties"
    got = place(" ".join(tokens), [], words)
    assert got is not None and len(got.bands) == 4
    assert got.bands[1].x1 == words[len(LINE1) + len(LINE2) - 1].x1  # the misread word's line is lit whole


def test_a_short_passage_must_be_found_whole():
    words = layout([LINE1, LINE2])
    assert place("tariff on imported wool", [], words) is not None
    assert place("tariff on imported silk", [], words) is None


def test_marks_follow_the_words_wherever_they_are():
    words = layout([LINE1, LINE2])
    text = " ".join(LINE1 + LINE2)
    a, b = text.index("tariff"), text.index("Senators")
    got = place(text, [(a, a + 6), (b, b + 8), (10 ** 6, 10 ** 6 + 3)], words)
    assert got.marks == (box_of(words, "tariff"), box_of(words, "Senators"))


@pytest.mark.skipif(not can_render(), reason="needs pypdfium2")
def test_real_page_words_and_placement():
    pdf = (FIXTURES / "CRECB-1873" / "GPO-CRECB-1873-pt1-v1-2-1.page3.pdf").read_bytes()
    assert page_count(pdf) == 1
    words = page_words(pdf, 0)
    assert len(words) > 1500
    assert all(0 <= w.x0 < w.x1 <= 1 and 0 <= w.y0 < w.y1 <= 1 for w in words)
    assert words[1].text == "CONGRESSIONAL" and words[1].y0 < 0.1  # the running head, at the top
    stretch = words[400:520]  # 120 words of the page itself, line-end hyphens joined as the index joins them
    passage = " ".join(w.text for w in stretch).replace("\ufffe ", "")
    at = passage.index("Senate")
    got = place(passage, [(at, at + 6)], words)
    assert got and len(got.bands) >= 8 and len(got.marks) == 1
    assert all(b.x1 < 0.52 or b.x0 > 0.48 for b in got.bands)
    assert not got.starts_before and not got.continues
    lit = sum((b.x1 - b.x0) * (b.y1 - b.y0) for b in got.bands)
    assert 0.01 < lit < 0.12  # about ten lines of one column, not the page
    assert place(passage, [], page_words(pdf, 0)[:300]) is None  # the top of the page alone: not there
    with pytest.raises(IndexError):
        page_words(pdf, 1)


def _ink_inside(pdf: bytes, tmp_path, words: list[Word], points: float = 612) -> tuple[float, float]:
    """(share of the page's ink that lies inside the words' boxes, share of the boxes' left and
    right edges that touch ink), on the picture the site draws of a page `points` wide."""
    import io

    import numpy as np
    from PIL import Image

    from crecsearch.pagecache import PdfCache

    (tmp_path / "pdfs").mkdir(exist_ok=True)
    (tmp_path / "pdfs" / "page.pdf").write_bytes(pdf)
    png = PdfCache(tmp_path / "cache", local=tmp_path / "pdfs").local_png("page", 0, width=1100)
    dark = np.asarray(Image.open(io.BytesIO(png)).convert("L")) < 128
    high, wide = dark.shape
    inside = np.zeros_like(dark)
    edges = 0
    slack = int(np.ceil(1.2 * wide / points))    # a letter's ink starts within 1.2 points of its box's edge
    for w in words:
        x0, x1 = int(w.x0 * wide), int(np.ceil(w.x1 * wide))
        y0, y1 = int(w.y0 * high), int(np.ceil(w.y1 * high))
        inside[y0:y1, x0:x1] = True
        ink = dark[y0:y1, x0:x1]
        edges += bool(ink[:, :slack].any()) + bool(ink[:, -slack:].any())
    return float((dark & inside).sum() / dark.sum()), edges / (2 * len(words))


PRINTED = "The tariff on imported wool\nwas debated at length by Senators\nfrom the manufacturing States"


@pytest.mark.skipif(not can_render(), reason="needs pypdfium2 and pillow")
def test_words_sit_on_their_ink_in_the_picture_of_the_page(tmp_path):
    words = page_words(make_pdf([PRINTED]), 0)
    assert [w.text for w in words][:5] == ["The", "tariff", "on", "imported", "wool"]
    covered, edges = _ink_inside(make_pdf([PRINTED]), tmp_path, words)
    assert covered > 0.99 and edges > 0.9


@pytest.mark.skipif(not can_render(), reason="needs pypdfium2 and pillow")
def test_words_sit_on_their_ink_when_the_page_was_trimmed_after_scanning(tmp_path):
    """Many bound-Record PDFs show a little less than the whole scan (a crop box a few points in
    from each edge: 4.1 and 3.2 points on a 1933 page). The picture is of the part shown, so the
    words are measured from its corner, not from the corner of the whole scan: without that the
    highlight sat to the right of and above the passage."""
    pdf = make_pdf([PRINTED], crop=(60, 100, 500, 760))     # far more than a real one, to be plain
    words = page_words(pdf, 0)
    covered, edges = _ink_inside(pdf, tmp_path, words, points=440)
    assert covered > 0.99 and edges > 0.9
    plain = {w.text: w for w in page_words(make_pdf([PRINTED]), 0)}
    the = words[0]
    assert the.x0 == pytest.approx((plain["The"].x0 * 612 - 60) / 440, abs=0.0002)
    assert the.y0 == pytest.approx((plain["The"].y0 * 792 - (792 - 760)) / 660, abs=0.0002)


@pytest.mark.skipif(not can_render(), reason="needs pypdfium2 and pillow")
@pytest.mark.parametrize("turn", [90, 180, 270])
def test_a_page_stored_turned_gets_no_highlight(turn):
    """A page stored on its side is shown upright, but its letters are still measured on the
    unturned sheet: boxes from them would light the wrong part of the picture. No words are read
    from such a page, so the passage is not placed and the page is shown without a highlight."""
    pdf = make_pdf([PRINTED], rotate=turn)
    assert page_count(pdf) == 1
    assert page_words(pdf, 0) == []
    assert place(PRINTED.replace("\n", " "), [], page_words(pdf, 0)) is None


# ---- a part of a passage is believed only where a page break explains the rest ----------------

FILL = [[f"fill{line}x{n}" for n in range(9)] for line in range(8)]   # lines of words found nowhere else


def test_a_stock_phrase_of_a_long_passage_is_not_a_placement():
    # nine words of a hundred-word passage turn up in the middle of some other page
    words = layout(FILL[:3] + [LINE3] + FILL[3:6])
    other = [f"other{i}" for i in range(90)]
    assert place(" ".join(other[:50] + LINE3 + other[50:]), [], words) is None
    assert place(" ".join(LINE3 + other), [], words) is None          # nor at the passage's start
    assert place(" ".join(other + LINE3), [], words) is None          # nor at its end


def test_the_end_of_a_passage_at_the_top_of_the_page_is_placed():
    # the passage began on the page before: its last lines open this page, under the running head
    words = layout([HEAD, LINE3, LINE4] + FILL[:4])
    earlier = [f"earlier{i}" for i in range(80)]
    got = place(" ".join(earlier + LINE3 + LINE4), [], words)
    assert got is not None and len(got.bands) == 2 and got.starts_before and not got.continues
    assert place(" ".join(earlier + LINE3 + LINE4), [], layout(FILL[:3] + [LINE3, LINE4] + FILL[3:6])) is None


def test_the_start_of_a_passage_at_the_foot_of_the_page_is_placed():
    words = layout([HEAD] + FILL[:4] + [LINE1, LINE2])
    later = [f"later{i}" for i in range(80)]
    got = place(" ".join(LINE1 + LINE2 + later), [], words)
    assert got is not None and len(got.bands) == 2 and got.continues and not got.starts_before
    assert place(" ".join(LINE1 + LINE2 + later), [], layout(FILL[:3] + [LINE1, LINE2] + FILL[3:6])) is None


def test_a_part_cut_off_at_both_ends_must_fill_the_page():
    # more of the passage before and after: only a page that is all passage can be it
    before, after = [f"before{i}" for i in range(40)], [f"after{i}" for i in range(40)]
    text = " ".join(before + LINE1 + LINE2 + after)
    assert place(text, [], layout([HEAD, LINE1, LINE2])) is not None
    assert place(text, [], layout([HEAD, LINE1, LINE2] + FILL[:3])) is None      # the page goes on to something else


def test_a_passage_with_a_misread_opening_is_placed_where_it_is():
    # most of the passage is here, in the middle of the page; its first ten words were read differently
    words = layout(FILL[:3] + [LINE1, LINE2, LINE3, LINE4] + FILL[3:6])
    garbled = [f"garbled{i}" for i in range(10)]
    got = place(" ".join(garbled + LINE2 + LINE3 + LINE4), [], words)
    assert got is not None and len(got.bands) == 3
    assert not got.starts_before and not got.continues   # nothing says it came from another page


def _section() -> list[list[str]]:
    """The 1873 section's text as the index's source has it, a list of words for each page."""
    text = (FIXTURES / "CRECB-1873" / "GPO-CRECB-1873-pt1-v1-2-1.pdf.txt").read_text()
    return [page.split() for page in text.split("\f")]


HERE = 2   # the fixture PDF page is this page of the section


@pytest.mark.skipif(not can_render(), reason="needs pypdfium2")
def test_real_page_passages_printed_on_other_pages_get_no_highlight():
    words = page_words((FIXTURES / "CRECB-1873" / "GPO-CRECB-1873-pt1-v1-2-1.page3.pdf").read_bytes(), 0)
    tried, placed = 0, []
    for n, page in enumerate(_section()):
        if abs(n - HERE) < 2:
            continue                                  # the pages on either side share a sentence with this one
        for size in (300, 150, 60):
            for at in range(0, max(1, len(page) - size + 1), size):
                tried += 1
                if place(" ".join(page[at:at + size]), [], words) is not None:
                    placed.append((n, size, at))
    assert tried > 400 and placed == []


@pytest.mark.skipif(not can_render(), reason="needs pypdfium2")
def test_real_page_passages_on_the_page_and_over_its_edges_are_placed():
    words = page_words((FIXTURES / "CRECB-1873" / "GPO-CRECB-1873-pt1-v1-2-1.page3.pdf").read_bytes(), 0)
    section = _section()
    here = section[HERE][len(HEAD):]                  # without the running head, as the index stores a page
    for size in (300, 150, 60):
        for at in range(0, len(here) - size + 1, size):
            got = place(" ".join(here[at:at + size]), [], words)
            assert got is not None and not got.starts_before and not got.continues, (size, at)
    for away in (20, 100, 250):                       # words of a 300-word passage that are on the neighbouring page
        got = place(" ".join(section[HERE - 1][-away:] + here[:300 - away]), [], words)
        assert got is not None and got.starts_before and not got.continues, away
        assert min(b.y0 for b in got.bands) < 0.12 and all(b.x1 < 0.52 for b in got.bands)     # top of the left column
        got = place(" ".join(here[-(300 - away):] + section[HERE + 1][len(HEAD):len(HEAD) + away]), [], words)
        assert got is not None and got.continues and not got.starts_before, away
        assert max(b.y1 for b in got.bands) > 0.9 and all(b.x0 > 0.48 for b in got.bands)      # foot of the right column
