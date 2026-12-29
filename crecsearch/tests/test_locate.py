"""Placing a passage on its scanned page from the page's word positions."""
from __future__ import annotations

from pathlib import Path

import pytest

from crecsearch.locate import MIN_RUN, MIN_SHARE, MIN_WORDS, Box, Placement, Word, page_count, page_words, place
from crecsearch.pagecache import can_render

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
