"""Passages that follow each other, read as one text: what they share, how they meet, the join."""
from __future__ import annotations

import sqlite3
from dataclasses import replace
from datetime import date
from types import SimpleNamespace

import pytest

from crecsearch.citations import cite, span
from crecsearch.config import Config
from crecsearch.joined import Cutting, Meeting, join, meet, runs, shared
from crecsearch.passages import Para, make_passages
from crecsearch.sources import globe, statutes
from crecsearch.testing.factories import debate, passage, unit


def sentences(n_words: int, start: int = 0, per: int = 12) -> str:
    """`n_words` words in sentences of `per` words, each ending with a period."""
    out, i = [], 0
    while i < n_words:
        k = min(per, n_words - i)
        out.append(" ".join(f"{'W' if j == 0 else 'w'}{start + i + j}" for j in range(k)) + ".")
        i += k
    return " ".join(out)


def cut(*paragraphs: str) -> list[str]:
    """The passages the index cuts these paragraphs into, with its standard settings."""
    return [text for text, _first, _last in
            make_passages([Para(p, "1") for p in paragraphs], Config(sqlite3.connect(":memory:")))]


def how(texts: list[str], i: int) -> tuple[str, int, bool]:
    """How passage `i` and the one after it meet, told what the search site knows."""
    m = meet(texts[i], texts[i + 1], before=texts[i - 1] if i else "", last=i + 2 == len(texts))
    return m.kind, m.chars, m.sure


def passages_of(texts: list[str], pages: list[tuple[str, str]] | None = None, **kw):
    u = unit("U1", source="CRECB-scanned", edition="bound", volume=40, day=date(1906, 5, 1), scanned=True)
    d = debate(u)
    out = []
    for i, text in enumerate(texts):
        first, last = pages[i] if pages else ("7", "7")
        out.append(replace(passage(d, i, text, scanned=True), page_start=first, page_end=last,
                           citation=cite(u, first, last), **kw))
    return out


# ---- what two passages share ------------------------------------------------------------------

def test_shared_is_the_end_of_the_first_that_opens_the_second():
    assert shared("one two three. Four five six.", "Four five six. Seven eight.") == len("Four five six.")
    assert shared("one two three.", "Four five six.") == 0


def test_shared_counts_whole_words_only():
    assert shared("the cat", "at the door") == 0            # "at" ends "cat" but is not a word of it
    assert shared("look at", "attic") == 0                  # nor is "at" a word of "attic"
    assert shared("look at", "at the door") == 2


def test_shared_takes_the_longest_and_however_short():
    assert shared("a b. Mr. STEWART.", "Mr. STEWART. I rise") == len("Mr. STEWART.")
    assert shared("x y y", "y y z") == 3


def test_shared_of_nothing():
    assert shared("", "abc") == 0 and shared("abc", "") == 0


def test_shared_ends_where_the_second_has_a_space():
    assert shared("in all 010.", "010.12 and 261") == 0     # figures that happen to agree
    assert shared("in all 010.", "010. 12 and 261") == 4


# ---- how two passages meet --------------------------------------------------------------------

def test_passages_that_share_a_paragraph():
    texts = cut(sentences(120, 0), sentences(120, 200), sentences(100, 400), sentences(120, 600),
                sentences(120, 800), sentences(100, 1000))
    assert len(texts) > 1
    kind, chars, sure = how(texts, 0)
    assert (kind, sure) == ("shared", True)
    assert texts[0].endswith(texts[1][:chars]) and texts[1][:chars].endswith(".")
    assert texts[1][chars:].startswith("\n\n")


def test_a_long_paragraph_cut_in_pieces_goes_on_in_the_same_paragraph():
    texts = cut(sentences(1000))
    assert len(texts) >= 3 and shared(texts[0], texts[1]) == 0
    assert [how(texts, i)[0] for i in range(len(texts) - 1)] == ["same"] * (len(texts) - 1)


def test_two_paragraphs_too_long_to_repeat_meet_at_a_break_for_sure():
    texts = cut(sentences(250, 0), sentences(250, 1000))
    assert texts == [sentences(250, 0), sentences(250, 1000)]
    assert how(texts, 0) == ("break", 0, True)


def test_a_short_shared_opening_is_found_by_cutting_again():
    """No sentence ends within reach, so the passage ends on the first sentence of the next
    paragraph ("Mr. STEWART."), and the next passage opens with those two words."""
    run_on = " ".join(f"w{i}" for i in range(299)) + ","
    after = "Mr. STEWART. " + sentences(280, 5000)
    texts = cut(run_on, after, sentences(250, 9000))
    assert texts[0] == run_on + "\n\nMr. STEWART." and texts[1].startswith("Mr. STEWART. W5000")
    kind, chars, _sure = how(texts, 0)
    assert (kind, chars) == ("shared", len("Mr. STEWART."))


def test_a_passage_that_opens_with_a_repeated_sentence_of_its_own_long_paragraph():
    """The paragraph was cut by its length first, and its opening sentence then went to the
    passage before as well: the next cut is counted from the paragraph's start, not from where
    the repeat ends."""
    run_on = " ".join(f"w{i}" for i in range(299)) + ","
    opening = "Mr. STEWART rose and said that he had a few words to say now."
    texts = cut(run_on, opening + " " + sentences(700, 5000))
    assert texts[0] == run_on + "\n\n" + opening and texts[1].startswith(opening + " W5000")
    assert shared(texts[1], texts[2]) == 0 and len(texts[1].split()) == 14 + 288
    assert how(texts, 0) == ("shared", len(opening), True)
    assert how(texts, 1)[0] == "same"


def test_a_repeat_by_chance_is_not_taken_for_a_shared_paragraph():
    first = sentences(250, 0) + " Yes."
    second = "Yes. " + sentences(250, 1000)
    texts = cut(first, second)
    assert texts == [first, second]             # two paragraphs, nothing repeated by the cutting
    assert how(texts, 0)[0] == "break"


def test_meeting_reads_the_cutting_settings():
    small = Cutting(words=100, min_words=50, max_words=150, overlap=1)
    c = Config(sqlite3.connect(":memory:"))
    for name, value in (("passage_min_words", 50), ("passage_words", 100), ("passage_max_words", 150)):
        c.set(name, value)
    assert Cutting.of(c.get) == small and Cutting() == Cutting(300, 200, 400, 1)
    texts = [t for t, _a, _b in make_passages([Para(sentences(500), "1")], c)]
    assert len(texts) >= 3
    assert meet(texts[0], texts[1], cutting=small).kind == "same"
    assert meet(texts[0], texts[1]) == Meeting("break", 0, False)      # cut by other rules: a guess


# ---- the joined text ---------------------------------------------------------------------------

def test_join_shows_the_shared_paragraph_once_and_keeps_the_breaks():
    paragraphs = [sentences(120, 0), sentences(120, 200), sentences(100, 400), sentences(120, 600),
                  sentences(120, 800), sentences(100, 1000)]
    texts = cut(*paragraphs)
    one = join(passages_of(texts), last=True)
    assert one.text == "\n\n".join(paragraphs)
    for p, at in zip(one.passages, one.offsets):
        assert one.text[at:at + len(p.text)] == p.text
    assert one.ids == tuple(p.passage_id for p in one.passages)


def test_join_of_a_long_paragraph_is_that_paragraph():
    paragraph = sentences(1000)
    assert join(passages_of(cut(paragraph)), last=True).text == paragraph


def test_join_gives_one_citation_over_all_the_pages():
    texts = cut(sentences(250, 0), sentences(250, 1000), sentences(250, 2000))
    one = join(passages_of(texts, [("7", "7"), ("7", "8"), ("8", "9")]), last=True)
    assert one.citation == "40 Cong. Rec. 7-9 (1906)"
    assert (one.page_start, one.page_end) == ("7", "9")
    whole = one.as_passage()
    assert (whole.passage_id, whole.text, whole.citation, whole.page_end) == (
        one.passages[0].passage_id, one.text, one.citation, "9")


def test_join_of_one_passage_is_that_passage():
    only = passages_of(["Just this."])
    one = join(only)
    assert (one.text, one.citation, one.offsets) == ("Just this.", only[0].citation, (0,))


def test_join_refuses_passages_that_do_not_follow_each_other():
    ps = passages_of(cut(sentences(250, 0), sentences(250, 1000), sentences(250, 2000)))
    with pytest.raises(ValueError):
        join([ps[0], ps[2]])
    with pytest.raises(ValueError):
        join([ps[1], ps[0]])
    with pytest.raises(ValueError):
        join([ps[0], replace(ps[1], debate_id="another")])
    with pytest.raises(ValueError):
        join([])


def test_marks_move_with_their_passages_and_merge_where_they_repeat():
    texts = cut(sentences(120, 0), sentences(120, 200), sentences(100, 400), sentences(120, 600),
                sentences(120, 800), sentences(100, 1000))
    one = join(passages_of(texts[:2]))
    word = "W400"                                    # opens the paragraph both passages hold
    spots = [[(t.index(word), t.index(word) + len(word))] for t in texts[:2]]
    at = one.text.index(word)
    assert one.marks(spots) == [(at, at + len(word))]


def test_a_shared_paragraph_corrected_in_one_passage_only_is_still_shown_once():
    """A correction that reached only the second passage: its opening no longer repeats the
    first one's end letter for letter. The texts as first read say where the repeat ends."""
    paragraphs = [sentences(120, 0), sentences(120, 200), sentences(100, 400), sentences(120, 600),
                  sentences(120, 800), sentences(100, 1000)]
    was = passages_of(cut(*paragraphs))[:2]
    now = [was[0], replace(was[1], text=was[1].text.replace("W400 w401", "W400 w4O1", 1))]
    one = join(now, originals={p.passage_id: p.text for p in was})
    assert one.text.count("W400") == 1 and one.text.count("w413") == 1 and "w4O1" not in one.text
    assert one.text.startswith(was[0].text) and one.text.endswith(was[1].text[-200:])
    k = one.skips[1]
    assert k > 0 and now[1].text[k:] == one.text[one.offsets[1]:]


# ---- which passages go together ----------------------------------------------------------------

def test_runs_are_passages_in_a_row():
    ps = passages_of([f"Text {i}." for i in range(6)])
    assert runs([ps[4], ps[0], ps[1], ps[3]]) == [[ps[3], ps[4]], [ps[0], ps[1]]]      # the best one's run first
    assert runs([ps[1], ps[1], ps[0]]) == [[ps[0], ps[1]]]
    assert runs([ps[2]]) == [[ps[2]]] and runs([]) == []


def test_runs_keep_debates_apart_and_end_where_no_citation_covers_both():
    ps = passages_of([f"Text {i}." for i in range(3)])
    other = replace(ps[1], debate_id="another")
    assert runs([ps[0], other]) == [[ps[0]], [other]]
    odd = replace(ps[1], citation="Something else entirely")
    assert runs([ps[0], odd, ps[2]]) == [[ps[0]], [odd], [ps[2]]]


# ---- one citation for two ----------------------------------------------------------------------

def cited(citation: str, first: str, last: str) -> SimpleNamespace:
    return SimpleNamespace(citation=citation, page_start=first, page_end=last)


def test_span_of_the_record():
    bound = unit("B", source="CRECB", edition="bound", volume=151, day=date(2005, 2, 28))
    daily = unit("D", source="CREC", edition="daily", volume=171, day=date(2025, 9, 3))
    for u, pages in ((bound, ("1234", "1234", "1235", "1236")), (bound, ("1234", "1235", "1235", "1235")),
                     (bound, ("2005", "2005", "2005", "2006")), (bound, ("151", "151", "152", "152")),
                     (daily, ("S7609", "S7609", "S7610", "S7610")), (daily, ("S3", "S3", "S3", "S4"))):
        a, b, c, d = pages
        assert span(cited(cite(u, a, b), a, b), cited(cite(u, c, d), c, d)) == cite(u, a, d), pages
    same = cited(cite(bound, "1234", "1234"), "1234", "1234")
    assert span(same, same) == "151 Cong. Rec. 1234 (2005)"


def test_span_of_the_globe_even_on_a_page_numbered_like_the_year():
    day = date(1856, 3, 25)
    for a, b, c, d in (("734", "734", "734", "735"), ("1856", "1856", "1857", "1857"), ("1855", "1856", "1856", "1856"),
                       ("34", "34", "35", "35"), ("1", "1", "1", "2")):
        for kw in ({}, {"appendix": True}, {"supplement": True}):
            assert span(cited(globe.cite(day, a, b, **kw), a, b), cited(globe.cite(day, c, d, **kw), c, d)) == \
                globe.cite(day, a, d, **kw), (a, b, c, d, kw)


def test_span_refuses_what_one_citation_cannot_cover():
    day = date(1856, 3, 25)
    plain = cited(globe.cite(day, "73", "73"), "73", "73")
    assert span(plain, cited(globe.cite(day, "74", "74", appendix=True), "74", "74")) is None
    assert span(plain, cited("No pages here", "74", "74")) is None
    assert span(plain, cited(globe.cite(date(1857, 1, 5), "74", "74"), "74", "74")) is None
    assert span(plain, cited(globe.cite(day, "73", "73", session=(34, 3)), "73", "73")) is None
    assert span(cited("151 Cong. Rec. (2005)", "", ""), cited("151 Cong. Rec. (2005)", "", "")) is None


ACT = {"kind": "public-law", "tag": "pLaw", "date": "1875-03-03", "page": "470",
       "meta": {"type": "Chap.", "docNumber": "137", "title": ""}}
LAW = {"kind": "public-law", "tag": "pLaw", "date": "1976-10-19", "page": "2541",
       "meta": {"type": "Public Law", "docNumber": "94-553", "title": "", "_cites": "Public Law 94-553"}}


@pytest.mark.parametrize("statute, volume, start", [(ACT, 18, 470), (LAW, 90, 2541), (dict(ACT, page="3"), 18, 3)])
def test_span_of_a_statute_keeps_its_first_page(statute, volume, start):
    def one(first: int, last: int, section=("2", "")):
        return cited(statutes.cite(statute, volume, (), section, str(first), str(last)), str(first), str(last))

    for a, b, c, d in ((0, 0, 0, 1), (0, 0, 1, 1), (1, 1, 1, 2), (0, 1, 1, 2), (0, 0, 0, 0), (2, 2, 2, 2), (1, 1, 3, 3)):
        a, b, c, d = (start + n for n in (a, b, c, d))
        assert span(one(a, b), one(c, d)) == one(a, d).citation, (a, b, c, d)
    assert span(one(start, start), one(start, start + 1, ("3", ""))) is None      # another section
