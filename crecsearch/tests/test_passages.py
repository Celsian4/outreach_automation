from __future__ import annotations

import html as htmlmod
import re
import sqlite3
from pathlib import Path

import pytest

from crecsearch.config import Config
from crecsearch.passages import (Para, _page_at, html_to_paragraphs, make_passages, parse_page_range,
                                 read_header)

FIX = Path(__file__).parent / "fixtures"
CREC_HTM = FIX / "CREC-2025" / "CREC-2025-09-10-pt1-PgS6512-3.htm"
CRECB_HTM = FIX / "CRECB-2005" / "CRECB-2005-pt3-Pg2899-7.htm"


def cfg(**settings) -> Config:
    c = Config(sqlite3.connect(":memory:"))
    for k, v in settings.items():
        c.set(k, v)
    return c


def words(text: str) -> int:
    return len(text.split())


def sentences(n_words: int, start: int = 0, per: int = 12) -> str:
    """`n_words` words in sentences of `per` words, each ending with a period."""
    out, i = [], 0
    while i < n_words:
        k = min(per, n_words - i)
        out.append(" ".join(f"{'W' if j == 0 else 'w'}{start + i + j}" for j in range(k)) + ".")
        i += k
    return " ".join(out)


def html(body: str, header: str = "[Congressional Record Volume 171, Number 148 (Wednesday, "
         "September 10, 2025)]\n[Senate]\n[Pages S100-S102]\nFrom the Congressional Record Online "
         "through the Government Publishing Office [<a href=\"https://www.gpo.gov\">www.gpo.gov</a>]"
         ) -> bytes:
    return (f"<html>\n<head>\n<title>Congressional Record</title>\n</head>\n<body><pre>\n"
            f"{header}\n\n\n{body}\n</pre></body>\n</html>\n").encode()


# ---- paragraphs ----------------------------------------------------------------------------
def test_paragraphs_split_on_first_line_indent_and_blank_lines():
    body = ("                          A HEADING\n\n"
            "  The PRESIDING OFFICER. The clerk will \nreport the bill.\n"
            "  Mr. THUNE. Mr. President, I \nsuggest the absence of a quorum.\n\n"
            "       A bill (S. 2296) to authorize \n     appropriations for fiscal year.\n"
            "       Second quoted paragraph \n     goes on here.\n")
    paras = html_to_paragraphs(html(body))
    assert [p.text for p in paras] == [
        "A HEADING",
        "The PRESIDING OFFICER. The clerk will report the bill.",
        "Mr. THUNE. Mr. President, I suggest the absence of a quorum.",
        "A bill (S. 2296) to authorize appropriations for fiscal year.",
        "Second quoted paragraph goes on here.",
    ]
    assert all(p.page == "S100" for p in paras)


def test_speech_after_unterminated_quote_starts_a_paragraph():
    body = ("       Strike ``5 days'' and insert ``6 days''\n"
            "  Mr. THUNE. Mr. President, I ask consent that the reading be waived.\n"
            "  The PRESIDING OFFICER. Without objection, it is so ordered.\n")
    assert [p.text for p in html_to_paragraphs(html(body))] == [
        "Strike ``5 days'' and insert ``6 days''",
        "Mr. THUNE. Mr. President, I ask consent that the reading be waived.",
        "The PRESIDING OFFICER. Without objection, it is so ordered."]


def test_hanging_indents_and_unindented_quotes_continue():
    body = ("Sec. 204. Preservation of claims and defenses upon sale of predatory \n"
            "              loans.\n"
            "Sec. 205. GAO study.\n\n"
            "         Charles E. Schumer, Jeff Merkley, Brian \n"
            "           Schatz, Jack Reed.\n\n"
            "     but nothing in this paragraph may be construed to provide \n"
            "     that any loan is a debt under this title;''.\n"
            "       (c) Exceptions To Discharge.--Section 523(a) of title \n"
            "     11 is amended.\n")
    assert [p.text for p in html_to_paragraphs(html(body))] == [
        "Sec. 204. Preservation of claims and defenses upon sale of predatory loans.",
        "Sec. 205. GAO study.",
        "Charles E. Schumer, Jeff Merkley, Brian Schatz, Jack Reed.",
        "but nothing in this paragraph may be construed to provide that any loan is a debt "
        "under this title;''.",
        "(c) Exceptions To Discharge.--Section 523(a) of title 11 is amended."]


def test_heading_before_page_marker_is_not_continued():
    body = "                    A HEADING\n\n[[Page S101]]\n\nText at column zero.\n"
    paras = html_to_paragraphs(html(body))
    assert [(p.text, p.page) for p in paras] == [("A HEADING", "S100"), ("Text at column zero.", "S101")]


def test_header_separators_and_tags_dropped():
    body = "<DOC>\n\n  Some text here.\n\n                          ____________________\n"
    paras = html_to_paragraphs(html(body))
    assert [p.text for p in paras] == ["Some text here."]


def test_page_marker_inside_paragraph_continues_it():
    body = ("  Your healthcare\n\n[[Page S101]]\n\ncosts will go up.\n"
            "  Next paragraph \nhere.\n\n[[Page S102]]\n\n  Third paragraph.\n")
    paras = html_to_paragraphs(html(body))
    assert [p.text for p in paras] == ["Your healthcare costs will go up.", "Next paragraph here.",
                                       "Third paragraph."]
    first = paras[0]
    assert (first.page, first.page_end) == ("S100", "S101")
    assert first.breaks == ((len("Your healthcare "), "S101"),)
    assert first.text[first.breaks[0][0]:].startswith("costs")
    assert (paras[1].page, paras[1].page_end) == ("S101", "S101")
    assert (paras[2].page, paras[2].page_end) == ("S102", "S102")


def test_line_ending_hyphen_joins_without_space():
    body = "       A study on long-\n     term care--\n     resumed today.\n"
    assert html_to_paragraphs(html(body))[0].text == "A study on long-term care--resumed today."


def test_entities_unescaped_and_control_characters_stripped():
    body = "  Smith &amp; Jones\x07 said \x00hello\x1b.\r\n  Tab\there.\n"
    paras = html_to_paragraphs(html(body))
    assert [p.text for p in paras] == ["Smith & Jones said hello.", "Tab\there."]


def test_no_header_leaves_first_page_unknown():
    paras = html_to_paragraphs(html("  Text.\n\n[[Page S7]]\n\n  More.\n", header=""))
    assert [(p.text, p.page) for p in paras] == [("Text.", None), ("More.", "S7")]


def test_read_header_fields():
    h = read_header(CREC_HTM.read_bytes())
    assert (h.volume, h.chamber, h.pages) == (171, "senate", ("S6512", "S6532"))
    h = read_header(CRECB_HTM.read_bytes())
    assert (h.volume, h.chamber, h.pages) == (151, "senate", ("2899", "2965"))
    h = read_header(html("x", header="[Congressional Record Volume 9]\n[Extensions of Remarks]\n[Page E5]"))
    assert (h.volume, h.chamber, h.pages) == (9, "extensions", ("E5", "E5"))
    h = read_header(html("x", header=""))
    assert (h.volume, h.chamber, h.pages) == (None, None, None)


def _body_words(path: Path) -> list[str]:
    """Words of the <pre> body minus the header block, page markers and separator lines."""
    text = path.read_bytes().decode()
    pre = text.split("<pre>", 1)[1].split("</pre>", 1)[0]
    pre = re.sub(r"<[^>]+>", "", pre)
    lines = pre.strip("\n").split("\n")
    lines = lines[lines.index(""):]  # drop the header block
    keep = [ln for ln in lines if not re.fullmatch(r"\s*(\[\[Page [^\]]+\]\]|_+)\s*", ln)]
    return htmlmod.unescape(" ".join(keep)).split()


@pytest.mark.parametrize("path, first, last", [(CREC_HTM, "S6512", "S6532"),
                                               (CRECB_HTM, "2899", "2965")])
def test_page_markers_tracked_across_paragraphs(path, first, last):
    paras = html_to_paragraphs(path.read_bytes())
    assert paras[0].page == first
    assert paras[-1].page_end == last
    pages = [p.page for p in paras]
    nums = [int(re.sub(r"\D", "", pg)) for pg in pages]
    assert nums == sorted(nums)
    seen = {p.page for p in paras} | {pg for p in paras for _, pg in p.breaks}
    assert len(seen) == int(re.sub(r"\D", "", last)) - int(re.sub(r"\D", "", first)) + 1


@pytest.mark.parametrize("path", [CREC_HTM, CRECB_HTM])
def test_fixture_paragraphs_keep_every_word(path):
    paras = html_to_paragraphs(path.read_bytes())
    got = " ".join(p.text for p in paras).split()
    want = _body_words(path)
    # line-end hyphens join two words into one ("long-" + "term"); compare with them joined
    assert "".join(got) == "".join(want)
    assert not any("[[Page" in p.text or "Congressional Record Volume" in p.text for p in paras)


def test_fixture_marker_mid_sentence():
    paras = html_to_paragraphs(CREC_HTM.read_bytes())
    p = next(p for p in paras if "your healthcare costs will go up 18 percent" in p.text)
    assert (p.page, p.page_end) == ("S6513", "S6514")


# ---- passages ------------------------------------------------------------------------------
def _paras(sizes: list[int], page: str = "S1") -> list[Para]:
    out, start = [], 0
    for n in sizes:
        out.append(Para(sentences(n, start), page))
        start += n
    return out


def test_passages_respect_word_bounds_and_overlap():
    sizes = [40, 55, 70, 85, 60, 45, 90, 75, 50, 65, 80, 35, 95, 40, 60, 70, 55, 30]
    paras = _paras(sizes)
    out = make_passages(paras, cfg())
    assert len(out) >= 3
    for text, _, _ in out[:-1]:
        assert 200 <= words(text) <= 400
    assert words(out[-1][0]) <= 400
    texts = [p.text for p in paras]
    for (a, _, _), (b, _, _) in zip(out, out[1:]):
        pa, pb = a.split("\n\n"), b.split("\n\n")
        assert pa[-1] == pb[0]                    # exactly one shared paragraph
        assert pa[-2] != pb[0] and pa[-1] != pb[1]
        assert all(t in texts for t in pa + pb)
    covered = {t for text, _, _ in out for t in text.split("\n\n")}
    assert covered == set(texts)


def test_overlap_setting_respected():
    paras = _paras([40] * 30)
    out = make_passages(paras, cfg(overlap_paragraphs=2))
    for (a, _, _), (b, _, _) in zip(out, out[1:]):
        assert a.split("\n\n")[-2:] == b.split("\n\n")[:2]
    out = make_passages(paras, cfg(overlap_paragraphs=0))
    assert sum(words(t) for t, _, _ in out) == 40 * 30


def test_passage_never_ends_mid_sentence():
    text = " ".join(f"Mr. President, sentence {i} has words w{i}a w{i}b w{i}c U.S. law S. {i} here."
                    for i in range(120))
    out = make_passages([Para(text, "S1")], cfg())
    assert len(out) > 2
    for t, _, _ in out:
        assert t.endswith(" here."), t[-40:]
        assert words(t) <= 400
    for t, _, _ in out[:-1]:
        assert words(t) >= 200
    assert " ".join(t for t, _, _ in out).count("sentence") >= 120


def test_sentence_longer_than_max_cut_at_words():
    text = " ".join(f"w{i}" for i in range(1000))
    out = make_passages([Para(text, "S1")], cfg(overlap_paragraphs=0))
    assert all(words(t) <= 400 for t, _, _ in out)
    assert " ".join(t for t, _, _ in out).split() == text.split()


def test_small_paragraph_before_big_one_is_not_left_short():
    paras = [Para(sentences(150), "S1"), Para(sentences(380, start=150), "S1")]
    out = make_passages(paras, cfg(overlap_paragraphs=0))
    for t, _, _ in out[:-1]:
        assert 200 <= words(t) <= 400
    assert " ".join(t for t, _, _ in out).split() == " ".join(p.text for p in paras).split()


def test_short_debate_is_one_passage():
    out = make_passages(_paras([20, 30]), cfg())
    assert len(out) == 1 and words(out[0][0]) == 50


def test_no_paragraphs_no_passages():
    assert make_passages([], cfg()) == []


def test_passage_pages_from_markers_and_breaks():
    a = Para(sentences(150), "S1")
    b_text = sentences(150, start=150)
    cut = b_text.index("w220")
    b = Para(b_text, "S1", breaks=((cut, "S2"),))
    c = Para(sentences(150, start=300), "S2")
    d = Para(sentences(150, start=450), "S3")
    out = make_passages([a, b, c, d], cfg())
    assert out[0][1:] == ("S1", "S2")        # a + b: b crosses onto S2
    assert out[-1][2] == "S3"


def test_split_paragraph_chunks_get_their_own_pages():
    text = sentences(1200)
    cut = text.index("w650")
    out = make_passages([Para(text, "S1", breaks=((cut, "S2"),))], cfg(overlap_paragraphs=0))
    assert out[0][1:] == ("S1", "S1")
    assert out[-1][1:] == ("S2", "S2")
    assert any(s == "S1" and e == "S2" for _, s, e in out)


def test_page_at_offset():
    breaks = ((10, "S2"), (20, "S3"))
    assert [_page_at("S1", breaks, x) for x in (0, 9, 10, 19, 20, 99)] == [
        "S1", "S1", "S2", "S2", "S3", "S3"]
    assert _page_at("S1", (), 50) == "S1"


def test_page_none_refused():
    with pytest.raises(ValueError):
        make_passages([Para("Some words.", None)], cfg())


@pytest.mark.parametrize("path, first, last", [(CREC_HTM, "S6512", "S6532"),
                                               (CRECB_HTM, "2899", "2965")])
def test_fixture_passages_cover_pages_and_end_on_sentences(path, first, last):
    paras = html_to_paragraphs(path.read_bytes())
    out = make_passages(paras, cfg())
    assert out[0][1] == first and out[-1][2] == last
    for t, _, _ in out:
        assert words(t) <= 400
        assert re.search(r"(?:[.?!:;]|--|;\s+(?:and|or))[\"'`)\]]*$", t), t[-80:]
    short = [t for t, _, _ in out[:-1] if words(t) < 200]
    assert short == []  # the real fixtures always find a sentence end in reach
    plain = make_passages(paras, cfg(overlap_paragraphs=0))  # every word once, in order
    assert " ".join(t for t, _, _ in plain).replace("\n\n", " ") == " ".join(p.text for p in paras)


def test_passages_do_not_end_on_headings():
    paras = []
    for i in range(8):
        paras += [Para(f"Heading Number {i}", "S1"), Para(sentences(110, start=1000 * i), "S1")]
    out = make_passages(paras, cfg())
    for t, _, _ in out:
        assert t.endswith("."), t[-40:]
    for t, _, _ in out[:-1]:
        assert 200 <= words(t) <= 400


def test_mid_sentence_paragraph_end_is_not_a_cut():
    paras = [Para(sentences(190), "S1"), Para("Charles E. Schumer, Jeff Merkley, Brian", "S1"),
             Para("Schatz, Jack Reed.", "S1"), Para(sentences(200, start=500), "S1")]
    out = make_passages(paras, cfg(overlap_paragraphs=0))
    assert not out[0][0].endswith("Brian")


@pytest.mark.parametrize("value, pages", [
    ("S7609-S7610", ("S7609", "S7610")), ("S7609", ("S7609", "S7609")),
    ("S7609-10", ("S7609", "S7610")), ("2899-2965", ("2899", "2965")), (" H1 - H3 ", ("H1", "H3")),
    ("S7610-S7609", ("S7610", "S7610")), ("", None), (None, None), ("S7609-", None), ("Pg", None)])
def test_parse_page_range(value, pages):
    assert parse_page_range(value) == pages


def test_overlap_alone_is_never_a_passage():
    paras = [Para(sentences(55, start=100 * i), "S1") for i in range(3)]
    paras.append(Para(sentences(390, start=900), "S1"))
    c = cfg(passage_min_words=50, passage_words=120, passage_max_words=400)
    out = make_passages(paras, c)
    for (a, _, _), (b, _, _) in zip(out, out[1:]):
        assert a != b and b.split("\n\n") != a.split("\n\n")[-1:]


def test_page_range_from_a_number():
    assert parse_page_range(2899) == ("2899", "2899")


def test_overlap_dropped_when_nothing_new_fits_after_it():
    b = sentences(40, start=500)
    paras = [Para(sentences(250), "S1"), Para(b, "S1"), Para(" ".join(f"z{i}" for i in range(390)), "S1")]
    out = make_passages(paras, cfg())
    assert all(t != b for t, _, _ in out)
    assert out[-1][0].split() == paras[2].text.split()


def test_very_long_paragraph_is_cut_quickly():
    text = " ".join(f"Sentence number {i} is here." for i in range(40000))  # 200,000 words
    out = make_passages([Para(text, "S1")], cfg())
    assert 600 <= len(out) <= 700
    assert all(200 <= words(t) <= 400 and t.endswith("here.") for t, _, _ in out)
