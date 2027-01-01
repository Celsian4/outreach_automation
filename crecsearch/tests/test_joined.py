"""Passages that follow each other, read as one text: what they share, how they meet, the join."""
from __future__ import annotations

import sqlite3
from dataclasses import replace
from datetime import date
from types import SimpleNamespace

import pytest

from crecsearch import corrections, edits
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


def test_a_word_or_two_repeated_is_read_as_the_repeat_when_no_reading_cuts_the_same():
    """Review: nothing gave these two passages back when it was cut again, so the two words they
    share were taken for chance and shown twice."""
    paragraphs = [sentences(109), sentences(400, 1000, per=200) + " [Applause.]", sentences(299, 2000)]
    texts = cut(*paragraphs)
    assert texts[1].endswith(" [Applause.]") and texts[2].startswith("[Applause.]\n\n")
    assert how(texts, 1) == ("shared", len("[Applause.]"), False)
    assert join(passages_of(texts), last=True).text == "\n\n".join(paragraphs)
    assert join(passages_of(texts)[1:], before=texts[0], last=True).text.count("[Applause.]") == 1


def test_text_that_repeats_itself_is_not_taken_for_a_repeated_paragraph():
    """A list or a table says the same words over and over: the end of one passage opens the
    next without the index having repeated anything. Cutting it again tells the two apart."""
    said = " ".join(["The same ten words are said here again and again today."] * 80)
    texts = cut(said)
    assert len(texts) == 3 and shared(texts[0], texts[1]) > 1000
    assert [how(texts, i)[:2] for i in range(2)] == [("same", 0), ("same", 0)]
    assert join(passages_of(texts), last=True).text == said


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


HEADER = "6131 CONGRESSIONAL RECORD - HOUSE."


def header_passages():
    """Two passages that both hold a page header, a paragraph of its own, and the one after them."""
    return passages_of(cut(sentences(250, 0), HEADER, "sylvama " + sentences(249, 1000), sentences(250, 2000)))


def as_now(was, **texts: str):
    """`was` with passage 0 or 1 saying something else now (first=, second=), joined as the site
    does: told what each said when it was first read."""
    now = [replace(p, text=texts.get(name, p.text)) for p, name in zip(was, ("first", "second"))]
    return now, join(now, originals={p.passage_id: p.text for p in was[:2]})


def test_a_correction_across_the_end_of_a_repeated_paragraph_hides_none_of_it():
    """Review: the header was taken off the second passage and the word after it put right in
    one go, and the joined text then left that word out."""
    was = header_passages()
    assert was[0].text.endswith("\n\n" + HEADER) and was[1].text.startswith(HEADER + "\n\nsylvama W1000")
    now, one = as_now(was, second=was[1].text.replace(HEADER + "\n\nsylvama", "sylvania"))
    assert one.text == was[0].text + "\n\n" + now[1].text
    assert one.skips == (0, 0) and one.text[one.offsets[1]:] == now[1].text


OPENING = "Mr. STEWART rose and said that he came here from Penn."


def opening_passages():
    was = passages_of(cut(sentences(250, 0), OPENING, "sylvama aud " + sentences(248, 1000), sentences(250, 2000)))
    assert was[0].text.endswith("\n\n" + OPENING) and was[1].text.startswith(OPENING + "\n\nsylvama aud W1000")
    return was


def test_a_correction_that_runs_on_from_a_repeated_paragraph_is_shown():
    """The scan broke a word in two paragraphs, and the second passage was put right across that
    break. Its copy of the paragraph is left out only up to where the correction begins."""
    was = opening_passages()
    now, one = as_now(was, second=was[1].text.replace("Penn.\n\nsylvama", "Pennsylvania"))
    assert one.text == was[0].text + " Pennsylvania aud " + sentences(248, 1000)
    assert one.text.count("Mr. STEWART rose") == 1 and now[1].text[one.skips[1]:] == one.text[one.offsets[1]:]


def test_what_follows_a_repeated_paragraph_follows_it_as_the_second_passage_has_it():
    """The first passage's wording of the paragraph, then the second passage from the end of its
    own copy on, as it stands there: here the break after it was taken out."""
    was = opening_passages()
    now, one = as_now(was, first=was[0].text.replace("STEWART", "STEWARD"),
                      second=was[1].text.replace("Penn.\n\nsylvama aud", "Penn. sylvama and"))
    assert one.text == now[0].text + " sylvama and " + sentences(248, 1000) and "STEWART" not in one.text


def test_a_repeated_paragraph_taken_out_of_the_first_passage_only_is_still_shown():
    """Nothing of the second passage is left out unless the first one still says it."""
    was = header_passages()
    now, one = as_now(was, first=was[0].text[:-len("\n\n" + HEADER)])
    assert one.text == now[0].text + "\n\n" + was[1].text and one.skips == (0, 0)


def test_a_word_in_common_by_chance_is_not_the_repeat_once_the_copies_differ():
    """Review: the two copies of a repeated paragraph were corrected differently and still end
    and begin with the same word. That word is not the whole repeat."""
    said = "Yes. I do say Yes."
    was = passages_of(cut(sentences(250, 0), said, sentences(250, 1000), sentences(250, 2000)))
    assert was[0].text.endswith("\n\n" + said) and was[1].text.startswith(said + "\n\n")
    now, one = as_now(was, second=was[1].text.replace(said, "Yes. I did say so.", 1))
    assert shared(now[0].text, now[1].text) == len("Yes.")
    assert one.text == was[0].text + "\n\n" + sentences(250, 1000)      # the first one's wording, once
    assert one.skips == (0, len("Yes. I did say so."))


def test_a_repeat_of_a_word_or_two_corrected_alike_in_both_is_still_the_repeat():
    run_on = " ".join(f"w{i}" for i in range(299)) + ","
    was = passages_of(cut(run_on, "Mr. STEWAET. " + sentences(280, 5000), sentences(250, 9000)))
    assert was[0].text.endswith("\n\nMr. STEWAET.") and was[1].text.startswith("Mr. STEWAET. W5000")
    now, one = as_now(was, first=was[0].text.replace("STEWAET", "STEWART"), second=was[1].text.replace("STEWAET", "STEWART"))
    assert one.text == run_on + "\n\nMr. STEWART. " + sentences(280, 5000) and one.skips == (0, 0)
    assert one.meetings[0].kind == "shared" and one.meetings[0].chars == len("Mr. STEWART.")


def test_passages_that_only_met_share_nothing_whatever_a_correction_makes_them_say():
    was = passages_of(cut(sentences(250, 0), sentences(250, 1000)))
    ending = "Then he said it once more."
    now, one = as_now(was, first=was[0].text + " " + ending, second=ending + " " + was[1].text)
    assert one.text == now[0].text + "\n\n" + now[1].text


# ---- a joined text corrected ---------------------------------------------------------------------

def four_passages():
    return passages_of(cut(*(sentences(n, 1000 * i) for i, n in enumerate([120, 120, 100, 120, 120, 100, 120, 120, 100]))))[:4]


def test_a_corrected_joined_text_is_lined_up_with_the_old_one_once(monkeypatch):
    """Review: the two texts were compared again for every place two passages meet."""
    one = join(four_passages())
    made, steps = [], edits._steps
    monkeypatch.setattr(edits, "_steps", lambda *words: made.append(1) or steps(*words))
    new = "Wo" + one.text[2:-2] + "g."                 # a letter put right at each end
    assert new != one.text
    parts = corrections.split(one, new)
    assert len(made) == 1
    assert [a == b.text for a, b in zip(parts, one.passages)] == [False, True, True, False]


def test_a_joined_text_typed_anew_is_split_in_good_time():
    """Review: a few hundred words typed anew took seconds to line up, inside the save: with no
    word in common, every space of the one was tried against every space of the other."""
    import time
    one = join(four_passages()[:3])
    words = one.text.split()
    typed = " ".join(f"{'New' if i % 12 == 0 else 'new'}{i}{'.' if i % 12 == 11 else ''}" for i in range(740))
    new = " ".join(words[:20]) + " " + typed + " " + " ".join(words[-20:])
    start = time.monotonic()
    parts = corrections.split(one, new)
    assert time.monotonic() - start < 1
    assert parts[0].startswith(" ".join(words[:20])) and parts[2].endswith(" ".join(words[-20:]))
    assert all(typed in part for part in parts)             # nothing typed is left out


def test_a_paragraph_taken_out_after_a_repeated_one_leaves_that_one_whole():
    """A misread table that follows the paragraph two passages share is taken out, and a word
    far before it put right in the same save. Both paragraphs end with a period, so the
    comparing can as well say that the first period went: the repeated paragraph must not lose
    its own in the first passage."""
    said, table = "Mr. STEWART. I yield.", " ".join(f"x{i}" for i in range(160)) + "."
    ps = passages_of(cut(sentences(250, 0), said, table, sentences(250, 1000), sentences(250, 2000)))[:2]
    assert ps[0].text.endswith("\n\n" + said) and ps[1].text.startswith(said + "\n\n" + table + "\n\nW1000")
    one = join(ps)
    new = one.text.replace("w200", "w2OO").replace("\n\n" + table, "")
    parts = corrections.split(one, new)
    assert parts == [ps[0].text.replace("w200", "w2OO"), ps[1].text.replace("\n\n" + table, "")]
    again = join([replace(p, text=part) for p, part in zip(ps, parts)], originals={p.passage_id: p.text for p in ps})
    assert again.text == new and again.skips == (0, 0)


def test_a_joined_text_far_too_long_is_refused_before_it_is_compared(tmp_path, monkeypatch):
    ps = four_passages()
    found = corrections.Row(tuple(ps[:2]), None, ps[2], Cutting())
    store = corrections.Store(tmp_path / "corrections.db")
    base = corrections.fingerprint(found.joined().text)
    monkeypatch.setattr(corrections, "split", lambda *a, **kw: pytest.fail("compared all the same"))
    with pytest.raises(corrections.TooLong):
        store.save_joined(found, base, "word " * (corrections.MAX_TEXT * 2 // 5 + 1), who="ann", at=1.0)
    assert store.listing() == []


# ---- which passages go together ----------------------------------------------------------------

def test_runs_are_passages_in_a_row():
    ps = passages_of([f"Text {i}." for i in range(6)])
    assert runs([ps[4], ps[0], ps[1], ps[3]]) == [[ps[3], ps[4]], [ps[0], ps[1]]]      # the best one's run first
    assert runs([ps[1], ps[1], ps[0]]) == [[ps[0], ps[1]]]
    assert runs([ps[2]]) == [[ps[2]]] and runs([]) == []


def test_runs_take_passages_that_can_be_read_only_once():
    ps = passages_of([f"Text {i}." for i in range(3)])
    assert runs(p for p in (ps[1], ps[0])) == [[ps[0], ps[1]]]


def test_settings_no_index_could_have_been_cut_with_are_not_followed():
    """A passage of no words at all can never be filled: such settings would cut for ever."""
    nonsense = {"passage_words": "0", "passage_min_words": "0", "passage_max_words": "0", "overlap_paragraphs": "1"}
    assert Cutting.of(nonsense.__getitem__) == Cutting()
    assert Cutting.of({**nonsense, "passage_words": "many"}.__getitem__) == Cutting()
    with pytest.raises(ValueError):
        Cutting(words=0, min_words=0, max_words=0)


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
