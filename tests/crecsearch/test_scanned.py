"""Scanned bound edition (1873-1999): OCR cleaning, debate splitting, the CRECB-scanned source."""
from __future__ import annotations

import json
import re
import sqlite3
import threading
from collections import Counter
from datetime import date
from pathlib import Path

import pytest

from crecsearch import ocr
from crecsearch.config import Config
from crecsearch.govinfo import GovInfo, Response
from crecsearch.index import Index
from crecsearch.indexer import edition_of, run
from crecsearch.pdftext import pdf_text
from crecsearch.sources import DIGITAL_BOUND_FROM, SCANNED_FROM, RawUnit, Registry, UnitRef, get
from crecsearch.sources.crecb_scanned import ScannedSource
from tests.crecsearch.fakes import FakeClock, FakeEmbedder, FakeTransport, make_pdf, ok, page

FIX = Path(__file__).parent / "fixtures"
P73, G73 = "GPO-CRECB-1873-pt1-v1", "GPO-CRECB-1873-pt1-v1-2-1"
P35, G35 = "GPO-CRECB-1935-pt4-v79", "GPO-CRECB-1935-pt4-v79-6-2"
PDF73 = f"https://www.govinfo.gov/content/pkg/{P73}/pdf/{G73}.pdf"
TODAY = date(2026, 12, 15)
CITE = re.compile(r"^1 Cong\. Rec\. (\d+)(?:-(\d+))? \(1873\)$")


def load(era: str, name: str):
    return json.loads((FIX / era / name).read_text())


def text_of(era: str, granule: str) -> str:
    return (FIX / era / f"{granule}.pdf.txt").read_text(encoding="utf-8")


def package_fields(era: str) -> dict:
    s = load(era, "package-summary.json")
    fields = {f["name"]: f["value"] for f in s["fields"]}
    return {"volume": fields["volume"], "congress": s["congress"], "session": s["session"]}


def raw73(**summary_changes) -> RawUnit:
    s = dict(load("CRECB-1873", f"{G73}.summary.json"), _package=package_fields("CRECB-1873"))
    s.update(summary_changes)
    return RawUnit(UnitRef("CRECB-scanned", P73, G73), s, text_of("CRECB-1873", G73).encode())


def raw35() -> RawUnit:
    s = dict(load("CRECB-1935", f"{G35}.summary.json"), _package=package_fields("CRECB-1935"))
    return RawUnit(UnitRef("CRECB-scanned", P35, G35), s, text_of("CRECB-1935", G35).encode())


def cfg(**settings) -> Config:
    c = Config(sqlite3.connect(":memory:"))
    for k, v in settings.items():
        c.set(k, v)
    return c


def source() -> ScannedSource:
    return ScannedSource(today=lambda: TODAY)


def split(raw: RawUnit, **settings):
    src = source()
    unit = src.parse(raw)
    return unit, src.split(unit, raw, cfg(**settings))


def header(n: int, year: int = 1873, month: str = "MARCH 6,") -> str:
    """A running header as the bound Record prints it: the year left of odd pages, the date
    right of even ones."""
    return f"{year}. CONGRESSIONAL RECORD. {n}" if n % 2 else f"{n} CONGRESSIONAL RECORD. {month}"


def joined_words(debates) -> Counter:
    return Counter(w for _, ps in debates for p in ps for w in p.text.split())


# ---- ocr.clean -----------------------------------------------------------------------------
def test_hyphenated_line_breaks_rejoined():
    # Ruling I: at a line-end hyphen between letters (the next line starting in lower case),
    # join if the joined form appears elsewhere in the unit; keep the hyphen if both halves
    # appear as standalone words and the joined form does not; otherwise join. A soft hyphen
    # (U+00AD) is always dropped, joining its halves.
    text = ("the consti-\ntution of a well-\nknown State and the nomina\u00ad\ntion of an "
            "infor\u00admation officer, so to-mor\u00ad\nrow we\x07 meet.")
    para_text = " ".join(p.text for p in ocr.clean(text))
    assert "constitution" in para_text and "nomination" in para_text
    assert "information" in para_text and "to-morrow" in para_text
    assert "a wellknown State" in para_text  # neither half stands alone: joined
    assert "\u00ad" not in para_text and "\x07" not in para_text
    # both halves stand alone elsewhere, the joined form does not: the hyphen is kept
    both = text + "\nIt is well that it is known."
    assert "a well-known State" in " ".join(p.text for p in ocr.clean(both))
    # the joined form appears elsewhere: joined, even with both halves standing alone
    joined = both + "\nA wellknown man."
    assert "a wellknown State" in " ".join(p.text for p in ocr.clean(joined))
    # the halves of the broken word itself don't count as standing alone
    assert "the constitution" in " ".join(p.text for p in ocr.clean("the consti-\ntution\nand more"))
    # a hyphen before a capital or a digit is kept (Anti-Saloon, 1935-36), with no space
    assert "Anti-Saloon League" in " ".join(p.text for p in ocr.clean("the Anti-\nSaloon League"))


def test_hyphen_rule_on_the_fixtures_keeps_compounds_and_dashes():
    t73 = " ".join(p.text for p in ocr.clean(text_of("CRECB-1873", G73)))
    t35 = " ".join(p.text for p in ocr.clean(text_of("CRECB-1935", G35)))
    # the reviewer's glued words, all at hard line-end hyphens (soft hyphens, U+00AD, the
    # OCR's own hyphenation mark, always join)
    words = set(t73.split()) | set(t35.split())
    for glued in ("assemblyon", "statedfor", "sayhaving", "onwas", "assemblya", "himshould",
                  "Comon"):
        assert not any(glued in w for w in words), glued
    assert "eligible for adjusted-service certificates, 4,051,065." in t35  # a real compound
    assert "the general assembly-on Wednesday" in t73  # an em dash OCR'd as `-`: kept
    assert "is not stated-for a Senator" in t73
    for word in ("Mississippi", "credentials", "majority", "question", "necessary", "Washington"):
        assert word in words or word + "," in words or word + "." in words, word  # still joined
    assert "constitution" in " ".join(p.text for p in ocr.clean("consti-\ntution"))


def test_running_headers_removed():
    paras = ocr.clean(text_of("CRECB-1873", G73))
    body = "\n".join(p.text for p in paras)
    assert "CONGRESSIONAL RECORD" not in body and "CONGRESSIONAL·" not in body
    assert "RECORP" not in body  # an OCR-damaged header
    assert (paras[0].page, paras[-1].page_end) == ("3", "19")
    # no page-number line left: `10` stood alone at the top of page 10
    assert not any(re.fullmatch(r"\W*10\W*", p.text) for p in paras)
    paras35 = ocr.clean(text_of("CRECB-1935", G35))
    body35 = "\n".join(p.text for p in paras35)
    assert "CONGRESSIONAL RECORD-HOUSE" not in body35 and "LXXIX--255" not in body35
    assert (paras35[0].page, paras35[-1].page_end) == ("3978", "4044")


def test_body_heading_with_congressional_is_not_a_running_header():
    # a running header also has a RECORD-like token or a page-number token
    for line in ("CONGRESSIONAL REAPPORTIONMENT.", "CONGRESSIONAL ELECTIONS IN ALABAMA"):
        assert not ocr._is_running_header(line), line
    for line in ("1873. CONGRESSIONAL RECORD. 3", "4 CONGRESSIONAL RECORD.", "1873. CONGRESSIONAL RECORP. 17",
                 "399() CONGRESSIONAL: RKCORD~HOUSE -=: MARCH 19 ·", "1935 CONGRESSIONAL ~ECOR~HOUS~",
                 "4026 CONGRESSIONAL RECD.RD-HOUSE MARCH 19", "CONGRESSIONAL RECORD—SENATE"):
        assert ocr._is_running_header(line), line
    text = (header(3) + "\nThe bill was read.\f" + header(4) + "\nCONGRESSIONAL REAPPORTIONMENT.\n"
            "Mr. SUMNER. I ask for the bill.")
    pairs = ocr.split_debates(ocr.clean(text))
    assert [h for h, _ in pairs] == ["", "CONGRESSIONAL REAPPORTIONMENT."]
    assert pairs[1][1][0].page == "4"


def test_page_numbers_read_from_running_headers():
    assert ocr.page_numbers(text_of("CRECB-1873", G73)) == [str(n) for n in range(3, 20)]
    assert ocr.page_numbers(text_of("CRECB-1935", G35)) == [str(n) for n in range(3978, 4045)]
    # one readable header in the whole unit: trusted only if its side fits the page (odd
    # numbers at the right of the header, even at the left)
    assert ocr.page_numbers(header(7) + "\nwords") == ["7"]
    assert ocr.page_numbers("7 CONGRESSIONAL RECORD. MARCH 6,\nwords") == [None]
    # headers that disagree, or none readable: no page numbers at all (never guessed)
    pages = [header(3), header(10), header(5), header(12)]
    assert ocr.page_numbers("\f".join(p + "\nwords" for p in pages)) == [None] * 4
    pages = ["7 CONGRESSIONAL RECORD. MARCH 6,", "1873. CONGRESSIONAL RECORD. 4"]  # wrong sides
    assert ocr.page_numbers("\f".join(p + "\nwords" for p in pages)) == [None] * 2
    assert ocr.page_numbers("garbled\nwords\fmore words") == [None, None]
    # a misread header (`1R` for 18, `13` for 15) is outvoted
    pages = [header(13), header(14), "13 CONGRESSIONAL RECORD. MARCH 6,", header(16)]
    assert ocr.page_numbers("\f".join(p + "\nwords" for p in pages)) == ["13", "14", "15", "16"]


def _pages_text(*pages: str) -> str:
    return "\f".join(p + "\nwords" for p in pages)


_OPENING = "\nIN THE SENATE.\nTHURSDAY, March 6, 1873.\nThe Senate met."


def test_plate_page_re_anchors_the_pages_after_it():
    # an unnumbered plate between printed pages 4 and 5: the pages after it are cited by their
    # own headers, never by the offset of the pages before it (and the plate as the page before)
    text = _pages_text(header(3), header(4), "PLATE caption", header(5), header(6))
    assert ocr.page_numbers(text) == ["3", "4", "4", "5", "6"]
    # a skipped printed page (6 and 5 never scanned): the pages after it jump
    assert ocr.page_numbers(_pages_text(header(3), header(4), header(7), header(8))) == [
        "3", "4", "7", "8"]


def test_plate_re_anchor_cites_and_links_the_header_page(caplog):
    caplog.set_level("WARNING", logger="crecsearch.sources.crecb_scanned")
    raw = raw73()
    body = "\f".join([header(3) + _OPENING, header(4) + "\nfourth words.", "PLATE",
                      header(5) + "\nfifth words.", header(6) + "\nsixth words."])
    one = RawUnit(raw.ref, raw.summary, body.encode())
    unit, debates = split(one)
    assert unit.pages == ("3", "6")
    passages = [p for _, ps in debates for p in ps]
    assert passages[0].citation == "1 Cong. Rec. 3-6 (1873)"
    assert any(G73 in m and "PDF page 3 carries no printed number" in m for m in _messages(caplog))
    src = source()
    assert src._pdf_link(unit, "5", src._read(one, "senate", unit.date).numbers) == f"{PDF73}#page=4"
    assert src._pdf_link(unit, "4", src._read(one, "senate", unit.date).numbers) == f"{PDF73}#page=2"


@pytest.mark.parametrize("pages", [
    [header(3), header(4), header(5), header(7)],            # last page alone reads 7, not 6
    [header(3), header(9), header(5), header(11), header(7)],  # every other header disagrees
    [header(3), header(4), "plate", "plate", header(6), header(7)],  # page 5 and a plate: which?
    [header(3), header(4), "no header", header(8), header(9)],  # a skip, but before or after?
])
def test_disagreeing_header_not_confirmed_refuses_the_unit(pages, caplog):
    text = _pages_text(*pages)
    assert ocr.page_numbers(text) == [None] * len(pages)
    assert ocr.page_map(text).reason
    raw = raw73()
    body = "\f".join([pages[0] + _OPENING] + [p + "\nwords" for p in pages[1:]])
    with pytest.raises(ValueError, match="running header"):
        source().parse(RawUnit(raw.ref, raw.summary, body.encode()))


def test_fixture_page_maps_need_no_re_anchor():
    for era, g in (("CRECB-1873", G73), ("CRECB-1935", G35)):
        m = ocr.page_map(text_of(era, g))
        assert m.reason is None and m.notes == ()
    # a bare number or a header read on the wrong side is not clear: it never re-anchors
    assert ocr.page_numbers("\f".join([header(3), header(4), "9\nwords"])) == ["3", "4", "5"]


def test_paragraphs_keep_page_breaks_inside_them():
    text = header(3) + "\nThe bill was read the first\f" + header(4) + "\ntime and passed."
    paras = ocr.clean(text)
    assert [(p.text, p.page, p.breaks) for p in paras] == [
        ("The bill was read the first time and passed.", "3", ((28, "4"),))]


# ---- ocr.split_debates ---------------------------------------------------------------------
def _is_caps_heading(h: str) -> bool:
    letters = [c for c in h if c.isalpha()]
    return (2 <= len(h.split()) <= 12 and sum(c.isupper() for c in letters) >= 0.85 * len(letters)
            and not re.match(r"(?i)(mr|mrs|the)\b", h))


def test_headings_start_debates():
    unit, debates = split(raw73())
    assert len(debates) >= 2
    headings = [d.heading for d, _ in debates]
    assert headings[0] == "IN THE SENATE."
    assert all(_is_caps_heading(h) for h in headings), headings
    assert all(ps for _, ps in debates)
    for d, ps in debates:  # each debate's first passage holds its heading
        assert d.heading in " ".join(ps[0].text.split())
    # ocr.split_debates itself: (heading, paragraphs)
    pairs = ocr.split_debates(ocr.clean(ocr.trim(text_of("CRECB-1873", G73), "senate",
                                                 date(1873, 3, 6)).text))
    assert [h for h, _ in pairs] == headings


def test_speaker_lines_do_not_start_debates():
    text = (header(3) + "\nPAYMENT OF PENSIONS.\nMr. SUMNER.\nI move the bill be read.\n"
            "The VICE PRESIDENT.\nThe question is on the motion.\nMr. SUMNER. I withdraw it,\n"
            "with thanks.\nThe VICE PRESIDENT. It is withdrawn.")
    pairs = ocr.split_debates(ocr.clean(text))
    assert [h for h, _ in pairs] == ["PAYMENT OF PENSIONS."]
    texts = [p.text for p in pairs[0][1]]
    # speaker turns are split points (each starts a paragraph), not debates
    assert texts == ["PAYMENT OF PENSIONS.", "Mr. SUMNER. I move the bill be read.",
                     "The VICE PRESIDENT. The question is on the motion.",
                     "Mr. SUMNER. I withdraw it, with thanks.", "The VICE PRESIDENT. It is withdrawn."]
    for line in ("Mr. SUMNER.", "The VICE PRESIDENT.", "The VICE-PRESIDENT.", "MR. SUMNER.",
                 "J. Y. SANDERS, Jr.", "CONGRESS OF THE UNITED STATES,", "H. R. 5322.", "CREDENTIALS.",
                 "STATE OF ALABAMA:", "FRANKLIN D. ROOSEVELT.", "FRANKLIN 0. ROOSEVELT."):
        assert not ocr.is_heading(line), line
    for line in ("IN THE SENATE.", "MESSAGE FROM THE PRESIDENT", "SWEARING IN OF SE...\"UTORS.",
                 "ADJOURNME...'ff TO THURSDAY.", "SENATOR OWEN ENDORSES H. R. 1"):
        assert ocr.is_heading(line), line


def _bad_ocr_pages() -> list[str]:
    """Three pages with no heading: roll calls, a table, OCR debris."""
    return [
        header(3) + "\nthe roll was called and the following answered to their names:\n"
        "Adams Bailey Clark Davis Evans Frye Gordon Hale\n• ' ,\n"
        "and the said act was read in full; whereupon the clerk",
        header(4) + "\ncontinued the reading of the tables:\nKit Carson____ -------------- 98, 162. 46\n"
        "Macon __ ----------- 231, 874. 02\nTotal_-------------•------- 141, 472, 589. IG\n"
        "-------- ___ ----",
        header(5) + "\nl'¥Ir. CONK;LING. ,Certainly 1;h~ i.J:l thart ca-se 'l\n"
        "which was so ordered by the house.",
    ]


def test_no_headings_falls_back_to_page_sized_debates():  # Review Focus 1
    pages = _bad_ocr_pages()
    pairs = ocr.split_debates(ocr.clean("\f".join(pages)))
    assert [h for h, _ in pairs] == ["", "", ""]
    assert [{p.page for p in ps} for _, ps in pairs] == [{"3"}, {"4"}, {"5"}]
    # through the source: every word of the page bodies is in the passages, no crash
    raw = raw73()
    raw = RawUnit(raw.ref, raw.summary, "\f".join(pages).encode())
    unit, debates = split(raw, passage_min_words="50", passage_words="60", passage_max_words="80")
    assert len(debates) == 3
    assert [d.heading for d, _ in debates] == [f"Senate: March 6, 1873 (page {n})" for n in (3, 4, 5)]
    body_words = Counter(w for p in pages for w in p.split("\n", 1)[1].split()
                         if any(c.isalnum() for c in w))
    assert not body_words - joined_words(debates)
    assert "".join(p.text for _, ps in debates for p in ps)


def test_leading_text_before_a_heading_is_page_sized():
    text = (header(3) + "\nthe journal was read.\f" + header(4) + "\nand approved.\n"
            "PAYMENT OF PENSIONS.\nThe bill was read.")
    pairs = ocr.split_debates(ocr.clean(text))  # a paragraph running onto page 4 is cut there
    assert [(h, [(p.text, p.page) for p in ps]) for h, ps in pairs] == [
        ("", [("the journal was read.", "3")]), ("", [("and approved.", "4")]),
        ("PAYMENT OF PENSIONS.", [("PAYMENT OF PENSIONS.", "4"), ("The bill was read.", "4")])]


# ---- trimming the neighbours' text ---------------------------------------------------------
def test_text_of_the_neighbouring_units_trimmed():
    unit, debates = split(raw73())
    passages = [p for _, ps in debates for p in ps]
    text = "\n".join(p.text for p in passages)
    assert " ".join(text.split()).startswith("IN THE SENATE. THURSDAY, March· 6, 1873.")
    assert "ADJOURNME" not in text            # the end of March 4's session
    assert "FRIDAY, March 7" not in text      # the start of March 7's, on the last page
    assert text.rstrip().endswith("the Senate adjourned.")
    assert unit.pages == ("3", "19")
    unit35, debates35 = split(raw35())
    text35 = "\n".join(p.text for _, ps in debates35 for p in ps)
    assert " ".join(text35.split()).startswith("HOUSE OF REPRESENTATIVES TUESDAY, MARCH 19, 1935")
    assert "took a recess until tomorrow" not in text35   # the Senate's March 19, before
    assert "WEDNESDAY, MARCH 20, 1935" not in text35      # the Senate's March 20, after
    assert "4575. By Mr. BEAM" in text35
    assert unit35.pages == ("3978", "4044")


def test_trim_keeps_everything_when_the_opening_is_not_found():
    text = text_of("CRECB-1873", G73)
    t = ocr.trim(text, "house", date(1873, 3, 6))  # no House opening on the first page
    assert not t.start_found and t.text.split("\f")[0] == text.split("\f")[0]
    t = ocr.trim(text, "senate", date(1873, 3, 6))
    assert t.start_found and t.end_found and t.text.count("\f") == text.count("\f")
    assert t.text.startswith("IN THE SENATE. \nTHURSDAY, March· 6, 1873. ")  # lines verbatim
    one_line = "words before\nSENATE—Tuesday, March 19, 1991\nThe Senate met at noon.\fmore"
    t = ocr.trim(one_line, "senate", date(1991, 3, 19))
    assert t.start_found and t.text.startswith("SENATE—Tuesday")
    # a day line alone (`Wednesday, March 20, 1935, at 12 o'clock`) is not an opening
    tail = "end.\ntomorrow,\nWednesday, March 20, 1935, at 12 o'clock meridian.\nNOMINATION"
    assert not ocr.trim("SENATE\nTUESDAY, MARCH 19, 1935\n" + tail, "senate",
                        date(1935, 3, 19)).end_found


D91 = date(1991, 3, 19)


def _pages91(*bodies: str) -> str:
    """A 1991 granule's text: one running header per page, then the body."""
    return "\f".join(header(n, 1991, "MARCH 19,") + "\n" + b for n, b in enumerate(bodies, 3))


def _two_chambers(house_page: int = 2) -> str:
    """A day-level unit (March 6, 1873) holding the Senate and then the House, whose opening
    is on PDF page `house_page` (0-based) of four."""
    bodies = ["IN THE SENATE.\nTHURSDAY, March 6, 1873.\nPAYMENT OF PENSIONS.\nMr. SUMNER. Senate words one.",
              "Mr. SUMNER. Senate words two.", "Mr. SUMNER. Senate words three.",
              "Mr. SUMNER. Senate words four."]
    bodies[house_page] += ("\nThe Senate adjourned.\nHOUSE OF REPRESENTATIVES.\nTHURSDAY, March 6, 1873.\n"
                           "PRIVATE LAND CLAIMS.\nMr. DAWES. House words one.")
    for k in range(house_page + 1, 4):
        bodies[k] = f"Mr. DAWES. House words {k}."
    return "\f".join(header(n) + "\n" + b for n, b in enumerate(bodies, 3))


def test_trim_keeps_both_chambers_of_a_day_level_unit():  # I1, the reviewer's case
    for house_page in (3, 1):  # on the last pages (was cut), earlier (was mislabelled)
        text = _two_chambers(house_page)
        t = ocr.trim(text, None, date(1873, 3, 6))
        assert t.start_found and not t.end_found and t.chamber == "senate"
        assert [c for c, _ in t.segments] == ["senate", "house"]
        senate, house = (seg for _, seg in t.segments)
        assert senate.count("\f") == house.count("\f") == text.count("\f")  # pages kept
        assert "Senate words one" in senate and "House" not in senate.replace("HOUSE", "")
        assert "House words" in house and "Senate words" not in house
        assert house.split("\f")[house_page].startswith("HOUSE OF REPRESENTATIVES.")
        assert "Senate words one" in t.text and "House words" in t.text
    # a chamber unit still ends at the other chamber's opening on its last pages
    t = ocr.trim(_two_chambers(3), "senate", date(1873, 3, 6))
    assert t.end_found and "House words" not in t.text and [c for c, _ in t.segments] == ["senate"]
    assert t.end_lines == 4 and t.end_page == 3


def test_day_level_unit_with_both_chambers_splits_by_chamber():  # I1 and M7, through the source
    raw = raw73(fields=None, title="March 6, 1873")
    for house_page in (3, 1):
        raw = RawUnit(raw.ref, raw.summary, _two_chambers(house_page).encode())
        unit, debates = split(raw)
        assert unit.chamber == "senate"  # its first chamber
        chambers = [d.chamber for d, _ in debates]
        assert chambers == sorted(chambers, key=["senate", "house"].index) and "house" in chambers
        for d, ps in debates:
            text = " ".join(p.text for p in ps)
            if d.chamber == "senate":
                assert "House words" not in text
            else:
                assert "Senate words" not in text
        passages = [p for _, ps in debates for p in ps]
        assert unit.pages == (passages[0].page_start, passages[-1].page_end) == ("3", "6")
        assert "House words" in passages[-1].text
        house_only = split(raw, sections="house")[1]
        assert {d.chamber for d, _ in house_only} == {"house"}
        assert [d.debate_id for d, _ in house_only] == [f"{G73}-d{i}" for i in range(len(house_only))]
        assert {d.chamber for d, _ in split(raw, sections="senate")[1]} == {"senate"}


def test_trim_extensions_with_a_previous_section_on_the_first_page():  # I2 (a)
    text = _pages91("the House adjourned.\nEXTENSIONS OF REMARKS\nA TRIBUTE TO JOHN DOE\n"
                    "Previous day remarks.\nEXTENSIONS OF REMARKS\nHONORING JANE ROE\nOwn remarks begin.",
                    "Own remarks continue.", "Own remarks end.")
    t = ocr.trim(text, "extensions", D91)
    assert t.start_found and not t.end_found and t.chamber == "extensions"
    assert "Previous day remarks" not in t.text and "JOHN DOE" not in t.text
    assert t.text.split("\f")[0].startswith("EXTENSIONS OF REMARKS\nHONORING JANE ROE")
    for own in ("Own remarks begin.", "Own remarks continue.", "Own remarks end."):
        assert own in t.text
    assert t.notes == ()
    # one page holding both: which is this unit's can't be told; everything kept, noted
    one = header(3, 1991, "MARCH 19,") + ("\nEXTENSIONS OF REMARKS\nPrevious day remarks.\n"
                                          "EXTENSIONS OF REMARKS\nOwn remarks.")
    t = ocr.trim(one, "extensions", D91)
    assert "Previous day remarks." in t.text and "Own remarks." in t.text and t.notes


def test_trim_extensions_repeated_opening_line_does_not_cut():  # I2 (b)
    text = _pages91("EXTENSIONS OF REMARKS\nHONORING JANE ROE\nOwn remarks begin.",
                    "Own remarks continue.\nEXTENSIONS OF REMARKS\nmore own remarks.",
                    "EXTENSIONS OF REMARKS\nOwn remarks end.")
    t = ocr.trim(text, "extensions", D91)
    assert t.start_found and not t.end_found
    assert "more own remarks." in t.text and t.text.rstrip().endswith("Own remarks end.")
    assert all("EXTENSIONS OF REMARKS" in n for n in t.notes)
    assert any("PDF page 3" in n for n in t.notes) and any("2" in n for n in t.notes)
    # an opening line on the first page and another on the second: kept from the first, noted
    text = _pages91("the House adjourned.\nEXTENSIONS OF REMARKS\nOwn remarks begin.",
                    "EXTENSIONS OF REMARKS\nOwn remarks continue.", "Own remarks end.")
    t = ocr.trim(text, "extensions", D91)
    assert t.text.split("\f")[0] == "EXTENSIONS OF REMARKS\nOwn remarks begin."
    assert "Own remarks continue." in t.text and t.notes


def test_trim_extensions_ends_at_a_dated_opening_not_at_a_byline():  # I2
    byline = ("TRIBUTE TO A TEACHER\nHON. JOHN DOE\nOF NEW YORK\nIN THE HOUSE OF REPRESENTATIVES\n"
              "Tuesday, March 19, 1991\nMr. DOE. Mr. Speaker, a teacher.")
    text = _pages91("EXTENSIONS OF REMARKS\nOwn remarks begin.", "Own remarks continue.\n" + byline,
                    byline + "\nSENATE—Wednesday, March 20, 1991\nThe Senate met at noon.")
    t = ocr.trim(text, "extensions", D91)
    assert t.start_found and t.end_found and t.end_page == 2
    assert t.text.count("Mr. DOE. Mr. Speaker, a teacher.") == 2
    assert "The Senate met" not in t.text and "SENATE—" not in t.text
    # a House unit's own opening is still found after the byline guard
    t = ocr.trim(_pages91("words.\nHOUSE OF REPRESENTATIVES\nTUESDAY, MARCH 19, 1991\nThe House met."),
                 "house", D91)
    assert t.start_found and t.text.startswith("HOUSE OF REPRESENTATIVES")


def _messages(caplog) -> list[str]:
    return [r.getMessage() for r in caplog.records if r.name == "crecsearch.sources.crecb_scanned"]


def test_end_cuts_and_missing_ends_are_logged(caplog):  # M4
    caplog.set_level("INFO", logger="crecsearch.sources.crecb_scanned")
    source().parse(raw73())
    cuts = [m for m in _messages(caplog) if "cut" in m]
    assert len(cuts) == 1 and G73 in cuts[0] and "PDF page 17" in cuts[0], _messages(caplog)
    assert int(re.search(r"(\d+) lines", cuts[0]).group(1)) > 0
    assert not [r for r in caplog.records if r.levelname == "WARNING"]
    caplog.clear()
    raw = raw73()  # no next opening on its last pages
    body = header(3) + "\nIN THE SENATE.\nTHURSDAY, March 6, 1873.\nThe Senate met.\f" + header(4) + "\nwords."
    source().parse(RawUnit(raw.ref, raw.summary, body.encode()))
    assert any(G73 in r.getMessage() and "no next unit" in r.getMessage() and r.levelname == "INFO"
               for r in caplog.records), caplog.text  # routine on a unit's last pages: INFO
    caplog.clear()
    raw = raw73(fields=[{"name": "CRECBgranuleClass", "value": "SENATE"}])  # the House on PDF page 2 of 4
    source().parse(RawUnit(raw.ref, raw.summary, _two_chambers(2).encode()))
    warned = [r.getMessage() for r in caplog.records if r.levelname == "WARNING"]
    assert any(G73 in m and "PDF page 3" in m and "more than its last page" in m for m in warned), warned
    caplog.clear()
    raw = raw73(fields=None, title="Extensions of Remarks: March 19, 1991")
    raw = RawUnit(raw.ref, raw.summary, _pages91("EXTENSIONS OF REMARKS\nOwn.", "more.\nEXTENSIONS OF REMARKS\nmore.").encode())
    unit = source().parse(raw)
    assert unit.chamber == "extensions"
    assert any(G73 in m and "EXTENSIONS OF REMARKS" in m for m in _messages(caplog)), _messages(caplog)


# ---- the source: metadata, passages, citations, links --------------------------------------
def test_scanned_source_registered():
    src = get("CRECB-scanned")
    assert (SCANNED_FROM, DIGITAL_BOUND_FROM) == (1873, 2000)
    assert src.years == (1873, 1999) and src.edition == "bound"
    assert edition_of(src) == "bound"  # takes part in preferring the bound edition (issue_parts)


def test_scanned_unit_metadata():
    unit = source().parse(raw73())
    assert unit.unit_id == G73 and unit.package_id == P73 and unit.source == "CRECB-scanned"
    assert (unit.date, unit.chamber, unit.edition, unit.scanned) == (
        date(1873, 3, 6), "senate", "bound", True)
    assert (unit.volume, unit.congress, unit.session, unit.year) == (1, 43, 0, 1873)
    assert unit.title == "Senate: March 6, 1873" and unit.pdf_url == PDF73
    assert unit.details_url == f"https://www.govinfo.gov/app/details/{P73}/{G73}"
    unit35 = source().parse(raw35())
    assert (unit35.chamber, unit35.volume, unit35.congress, unit35.session) == ("house", 79, 74, 1)


def test_chamber_from_summary_fields_then_title():
    fields = [{"name": "CRECBgranuleClass", "value": "HOUSE"}]
    assert source().parse(raw73(fields=fields)).chamber == "house"
    assert source().parse(raw73(fields=None)).chamber == "senate"  # title "Senate: ..."
    raw = raw73(fields=None, title="Extensions of Remarks: March 6, 1873")
    assert source().parse(raw).chamber == "extensions"
    raw = raw73(fields=None, title="March 6, 1873")  # a day-level granule: from its opening
    assert source().parse(raw).chamber == "senate"
    raw = raw73(fields=None, title="March 6, 1873")
    raw = RawUnit(raw.ref, raw.summary, b"1873. CONGRESSIONAL RECORD. 3\nno opening here")
    with pytest.raises(ValueError, match="chamber"):
        source().parse(raw)


def test_metadata_checks():
    with pytest.raises(ValueError, match="volume"):  # package summary and id disagree
        source().parse(raw73(_package={"volume": "2", "congress": "43", "session": "0"}))
    unit = source().parse(raw73(_package={}))  # from the id; congress from the date
    assert (unit.volume, unit.congress) == (1, 43)
    with pytest.raises(ValueError, match="date"):
        source().parse(raw73(title="Senate"))
    with pytest.raises(ValueError, match="granule"):
        source().parse(raw73(granuleId="GPO-CRECB-1873-pt1-v1-3-1"))
    bad = raw73()
    with pytest.raises(ValueError):
        source().parse(RawUnit(UnitRef("CRECB-scanned", P73, "a/b"), bad.summary, bad.html))


# ---- package ids without the volume (from 1941 on: `GPO-CRECB-1945-pt8`) --------------------
P45 = "GPO-CRECB-1945-pt8"


def raw45(package: dict | None = None) -> RawUnit:
    """The 1873 fixture unit filed under a 1945-style package id (no `-v<volume>`)."""
    gid = f"{P45}-2-1"
    s = dict(load("CRECB-1873", f"{G73}.summary.json"), granuleId=gid, packageId=P45,
             _package=package if package is not None else {"volume": "91", "congress": "79",
                                                           "session": "1"})
    return RawUnit(UnitRef("CRECB-scanned", P45, gid), s, text_of("CRECB-1873", G73).encode())


def test_package_id_without_a_volume_takes_the_package_summarys():
    unit, debates = split(raw45())
    assert (unit.package_id, unit.volume, unit.congress) == (P45, 91, 79)
    assert unit.pdf_url.endswith(f"/pkg/{P45}/pdf/{P45}-2-1.pdf")
    assert debates and all(p.citation.startswith("91 Cong. Rec. ") for _, ps in debates for p in ps)
    assert debates[0][0].debate_id == f"{P45}-2-1-d0"


def test_package_id_without_a_volume_and_none_in_the_summary_fails_the_unit():
    with pytest.raises(ValueError, match="no volume"):
        source().parse(raw45({"congress": "79", "session": "1"}))
    with pytest.raises(ValueError, match="no volume"):
        source().parse(raw45({}))


def test_package_volume_read_from_the_summary_title_when_no_volume_field():
    s = load("CRECB-1935", "package-summary.json")
    s["fields"] = [f for f in s["fields"] if f["name"] != "volume"]
    client, _ = _client({f"/packages/{P45}/summary": ok(s)})
    assert source()._package(client, P45)["volume"] == "79"  # "Volume 79, Part 4 (...)"
    s["title"] = "Part 8"
    client, _ = _client({f"/packages/{P45}/summary": ok(s)})
    assert "volume" not in source()._package(client, P45)


def test_congress_before_1935_began_in_march():
    from crecsearch.sources.crecb_scanned import congress_for
    assert congress_for(date(1873, 3, 6)) == 43 and congress_for(date(1873, 3, 3)) == 42
    assert congress_for(date(1935, 1, 2)) == 73 and congress_for(date(1935, 3, 19)) == 74


def test_scanned_passages_flagged():
    unit, debates = split(raw73())
    passages = [p for _, ps in debates for p in ps]
    assert passages and all(p.scanned for p in passages)
    for p in passages:
        m = CITE.match(p.citation)
        assert m, p.citation
        assert m.group(1) == p.page_start and (m.group(2) or p.page_start) == p.page_end
    assert passages[0].citation.startswith("1 Cong. Rec. 3")
    assert passages[-1].page_end == "19"
    for i, (d, ps) in enumerate(debates):
        assert d.debate_id == f"{G73}-d{i}" and "/" not in d.debate_id and d.unit_id == G73
        assert d.date == date(1873, 3, 6) and d.chamber == "senate" and d.ordinal == i
        assert [p.passage_id for p in ps] == [f"{d.debate_id}-p{j}" for j in range(len(ps))]
    assert split(raw73(), sections="house")[1] == []  # the Senate is turned off


def test_unit_id_must_be_the_granule_id_in_split():
    src = source()
    unit = src.parse(raw73())
    other = raw73()
    other = RawUnit(UnitRef("CRECB-scanned", P73, f"{P73}-3-1"), other.summary, other.html)
    with pytest.raises(ValueError, match="does not match"):
        src.split(unit, other, cfg())


def test_pdf_link_carries_page_offset_when_known():
    unit, debates = split(raw73())
    for _, ps in debates:
        for p in ps:  # printed page 3 is the PDF's page 1
            assert p.pdf_url == f"{PDF73}#page={int(p.page_start) - 2}"
    one = raw73()
    one = RawUnit(one.ref, one.summary, (header(7) + "\nIN THE SENATE.\nTHURSDAY, March 6, 1873.\n"
                                         "The Senate met.").encode())
    unit, debates = split(one)
    assert [p.pdf_url for _, ps in debates for p in ps] == [PDF73]  # one page: the PDF itself
    assert [p.citation for _, ps in debates for p in ps] == ["1 Cong. Rec. 7 (1873)"]
    # no page number can be read: the unit is refused, never cited with a guessed page
    garbled = RawUnit(one.ref, one.summary, b"garbled header\nIN THE SENATE.\nwords\fmore words")
    with pytest.raises(ValueError, match="page number"):
        source().parse(garbled)


def test_scanned_fixture_passages_cover_the_text():
    unit, debates = split(raw35())
    passages = [p for _, ps in debates for p in ps]
    assert all(re.fullmatch(r"79 Cong\. Rec\. \d+(-\d+)? \(1935\)", p.citation) for p in passages)
    assert passages[0].page_start == "3978" and passages[-1].page_end == "4044"
    assert all(len(p.text.split()) <= 400 for p in passages)
    words = ocr.clean(ocr.trim(text_of("CRECB-1935", G35), "house", date(1935, 3, 19)).text)
    assert not Counter(w for p in words for w in p.text.split()) - joined_words(debates)


def _squash(text: str) -> str:
    return re.sub(r"[\s\-\u00ad]+", "", text)


@pytest.mark.parametrize("era,granule,chamber,day", [
    ("CRECB-1873", G73, "senate", date(1873, 3, 6)), ("CRECB-1935", G35, "house", date(1935, 3, 19))])
def test_clean_keeps_every_line_of_the_trimmed_raw_text(era, granule, chamber, day):  # M5
    """Each line of the unit's own raw text, squashed (whitespace and hyphens out), is in the
    squashed cleaned text, unless it is a running header, a page number, a signature mark or
    debris (no letter or digit)."""
    trimmed = ocr.trim(text_of(era, granule), chamber, day).text
    cleaned = _squash("".join(p.text for p in ocr.clean(trimmed, ocr.page_numbers(text_of(era, granule)))))
    missing, dropped = [], Counter()
    for line in ocr._strip_controls(trimmed).replace("\f", "\n").split("\n"):
        line = line.strip()
        if not any(c.isalnum() for c in line):
            dropped["debris"] += 1
        elif ocr._is_running_header(line):
            dropped["header"] += 1
        elif ocr._BARE_NUMBER.match(line) or ocr._SIGNATURE.match(line):
            dropped["number"] += 1
        elif _squash(line) not in cleaned:
            missing.append(line)
    assert missing == []
    assert dropped["header"] >= {"CRECB-1873": 15, "CRECB-1935": 66}[era]


# ---- listing and fetching ------------------------------------------------------------------
def _client(routes: dict) -> tuple[GovInfo, FakeTransport]:
    t = FakeTransport(routes)
    clock = FakeClock()
    return GovInfo("k", transport=t, clock=clock, sleep=clock.sleep), t


def _g(gid: str, title: str) -> dict:
    return {"granuleId": gid, "granuleClass": "CONTENT", "title": title, "dateIssued": "1873-03-26"}


def _published(*entries) -> Response:
    return ok({"packages": [dict(packageId=p, dateIssued=d, **({"title": t} if t else {}))
                            for p, d, t in entries], "nextPage": None})


def test_list_units_skips_day_level_granules_with_chamber_granules():
    routes = {
        "/published/1872-01-01/1874-12-31": _published(
            (P73, "1873-03-26", "Volume 1, Part 1 (March 4, 1873 to March 26, 1873)"),
            ("GPO-CRECB-1874-pt1-v2", "1874-06-23", "Volume 2, Part 1 (December 1, 1873 to "
                                                     "January 20, 1874)"),
            ("GPO-CRECB-1872-pt9-v9", "1872-05-01", "Volume 9, Part 9 (April 1, 1872 to May 1, 1872)"),
            ("CRECB-2005-pt3", "2005-03-10", None)),
        f"/packages/{P73}/granules": ok(load("CRECB-1873", "granules.json")),
        "/packages/GPO-CRECB-1874-pt1-v2/granules": ok({"granules": [
            _g("GPO-CRECB-1874-pt1-v2-1", "December 1, 1873"),  # day-level only: used
            _g("GPO-CRECB-1874-pt1-v2-2", "January 5, 1874"),
            _g("GPO-CRECB-1874-pt1-v2-2-1", "Senate: January 5, 1874"),
            _g("GPO-CRECB-1874-pt1-v2-FrontMatter", "Front Matter")], "nextPage": None}),
    }
    client, t = _client(routes)
    refs = list(source().list_units(client, date(1873, 1, 1), date(1873, 12, 31)))
    ids = [r.granule_id for r in refs]
    assert ids[:2] == [f"{P73}-1-1", f"{P73}-2-1"] and G73 in ids
    assert all(re.fullmatch(rf"{P73}-\d+-1", g) for g in ids[:-1])
    assert len(ids) == 18 and ids[-1] == "GPO-CRECB-1874-pt1-v2-1"  # no Index granule
    assert all(r.source == "CRECB-scanned" for r in refs)
    assert t.calls[0][1]["collection"] == "CRECB"
    called = [c[0] for c in t.calls]
    assert not any("1872-pt9" in c or "CRECB-2005" in c for c in called)  # outside the range
    refs = list(source().list_units(client, date(1873, 3, 6), date(1873, 3, 7)))
    assert [r.granule_id for r in refs] == [G73, f"{P73}-3-1"]


def test_list_units_accepts_package_ids_with_and_without_the_volume(caplog):
    routes = {
        "/published/1944-01-01/1946-12-31": _published(
            (P45, "1945-12-20", "Volume 91, Part 8 (October 1, 1945 to November 5, 1945)"),
            ("GPO-CRECB-1945-pt9-v91", "1945-12-21", None),
            ("GPO-CRECB-1945-odd", "1945-12-22", None),  # an id scheme the source doesn't know
            ("CRECB-1999-pt3", "1999-03-10", None)),     # born-digital: CRECB-digital's
        f"/packages/{P45}/granules": ok({"granules": [
            _g(f"{P45}-1", "October 1, 1945"), _g(f"{P45}-1-1", "Senate: October 1, 1945"),
            _g(f"{P45}-1-2", "House of Representatives: October 1, 1945")], "nextPage": None}),
        "/packages/GPO-CRECB-1945-pt9-v91/granules": ok({"granules": [
            _g("GPO-CRECB-1945-pt9-v91-1-1", "Senate: November 6, 1945")], "nextPage": None}),
    }
    client, t = _client(routes)
    with caplog.at_level("INFO", logger="crecsearch.sources.crecb_scanned"):
        refs = list(source().list_units(client, date(1945, 1, 1), date(1945, 12, 31)))
    assert [(r.package_id, r.granule_id) for r in refs] == [
        (P45, f"{P45}-1-1"), (P45, f"{P45}-1-2"),
        ("GPO-CRECB-1945-pt9-v91", "GPO-CRECB-1945-pt9-v91-1-1")]
    warnings = [r.getMessage() for r in caplog.records if r.levelname == "WARNING"]
    assert len(warnings) == 1 and "GPO-CRECB-1945-odd" in warnings[0]
    assert not any("odd" in c[0] for c in t.calls)
    parts = source().issue_parts(client, 1945)
    assert parts[date(1945, 10, 1)] == {P45}


def test_list_units_without_package_titles_reads_the_granule_dates():
    routes = {
        "/published/1934-01-01/1936-12-31": _published((P35, "1935-03-28", None)),
        f"/packages/{P35}/granules": ok(load("CRECB-1935", "granules.json")),
    }
    client, _ = _client(routes)
    refs = list(source().list_units(client, date(1935, 3, 19), date(1935, 3, 19)))
    assert [r.granule_id for r in refs] == [f"{P35}-6-1", G35]


def test_issue_parts_name_the_listed_packages():
    routes = {
        "/published/1872-01-01/1874-12-31": _published(
            (P73, "1873-03-26", "Volume 1, Part 1 (March 4, 1873 to March 26, 1873)")),
        f"/packages/{P73}/granules": ok(load("CRECB-1873", "granules.json")),
    }
    client, _ = _client(routes)
    src = source()
    parts = src.issue_parts(client, 1873)
    assert set(parts) == {date(1873, 3, d) for d in (4, 6, 7, 10, 11, 12, 13, 14, 17, 18, 19, 20,
                                                     21, 22, 24, 25, 26)}
    assert set().union(*parts.values()) == {r.package_id for r in src.list_units(
        client, date(1873, 1, 1), date(1873, 12, 31))}


def _fetch_routes(pdf: bytes, summary: dict | None = None) -> dict:
    s = summary or load("CRECB-1873", f"{G73}.summary.json")
    return {
        f"/packages/{P73}/granules/{G73}/summary": ok(s),
        f"/packages/{P73}/granules/{G73}/pdf": Response(200, {}, pdf),
        f"/packages/{P73}/summary": ok(load("CRECB-1873", "package-summary.json")),
    }


def test_fetch_reads_the_granule_pdf_text_never_the_volume_zip():
    pages = [header(3) + "\nIN THE SENATE.\nTHURSDAY, March 6, 1873.\nThe Senate met.",
             header(4) + "\nThe Senate adjourned."]
    client, t = _client(_fetch_routes(make_pdf(pages)))
    src = source()
    raw = src.fetch(client, UnitRef("CRECB-scanned", P73, G73))
    assert raw.html.decode("utf-8") == pdf_text(make_pdf(pages)) and raw.html.count(b"\f") == 1
    assert raw.summary["_package"] == {"volume": "1", "congress": "43", "session": "0"}
    assert not any("zip" in c[0] for c in t.calls)
    src.fetch(client, UnitRef("CRECB-scanned", P73, G73))
    assert [c[0] for c in t.calls].count(f"https://api.govinfo.gov/packages/{P73}/summary") == 1
    s = load("CRECB-1873", f"{G73}.summary.json")
    s["download"] = {k: v for k, v in s["download"].items() if k != "pdfLink"}
    client, t = _client(_fetch_routes(b"", s))
    with pytest.raises(ValueError, match="pdfLink"):
        source().fetch(client, UnitRef("CRECB-scanned", P73, G73))
    assert not any("zip" in c[0] for c in t.calls)


def test_make_pdf_lines_round_trip():
    assert pdf_text(make_pdf(["a line\nanother (one)", "x"])) == "a line\nanother (one)\fx"


# ---- through the indexer -------------------------------------------------------------------
class ScannedWorld:
    """Scanned parts (one chamber granule per day, two PDF pages each) and daily issues."""

    def __init__(self) -> None:
        self.routes: dict = {}
        self.parts: list[tuple[str, date]] = []
        self.daily: dict[int, list[str]] = {}
        self.page = 1

    def part(self, vol: int, n: int, days: list[date], *, volume_in_id: bool = True,
             package_summary: dict | None = None) -> list[str]:
        """A part's routes; from 1941 on govinfo's ids carry no volume (`volume_in_id=False`:
        `GPO-CRECB-1945-pt8`); `package_summary` replaces the part's summary."""
        year = days[0].year
        pkg = f"GPO-CRECB-{year}-pt{n}" + (f"-v{vol}" if volume_in_id else "")
        granules, gids = [], []
        for k, day in enumerate(days, 1):
            title = f"Senate: {day:%B} {day.day}, {day.year}"
            gid = f"{pkg}-{k}-1"
            granules += [_g(f"{pkg}-{k}", f"{day:%B} {day.day}, {day.year}"), _g(gid, title)]
            first, self.page = self.page, self.page + 2
            label = f"{day:%B} {day.day},".upper()
            pages = [header(first, year, label) + f"\nSENATE\n{day:%A, %B} {day.day}, {day.year}".upper()
                     + f"\nPAYMENT OF PENSIONS\nMr. SMITH. Scanned words of {day}, the pension bill.",
                     header(first + 1, year, label) + "\nThe Senate adjourned."]
            url = f"https://api.govinfo.gov/packages/{pkg}/granules/{gid}/pdf"
            self.routes[f"/packages/{pkg}/granules/{gid}/summary"] = ok({
                "granuleId": gid, "packageId": pkg, "title": title, "granuleClass": "CONTENT",
                "fields": {"name": "CRECBgranuleClass", "value": "SENATE"},
                "dateIssued": days[-1].isoformat(), "download": {"pdfLink": url, "zipLink": "x"}})
            self.routes[f"/packages/{pkg}/granules/{gid}/pdf"] = Response(200, {}, make_pdf(pages))
            gids.append(gid)
        self.routes[f"/packages/{pkg}/granules"] = ok({"granules": granules, "nextPage": None})
        self.routes[f"/packages/{pkg}/summary"] = ok(
            package_summary if package_summary is not None else
            {"congress": "104", "session": "1", "fields": [{"name": "volume", "value": str(vol)}]})
        self.parts.append((pkg, days[-1]))
        return gids

    def daily_issue(self, day: date) -> None:
        from tests.crecsearch.test_articles import World
        w = World()
        w.daily_issue(day)
        self.routes.update(w.routes)
        self.daily.setdefault(day.year, []).extend(w.daily[day.year])

    def transport(self, years) -> FakeTransport:
        routes = dict(self.routes)
        for y in years:
            routes[f"/published/{y - 1}-01-01/{y + 1}-12-31?collection=CRECB"] = _published(
                *[(p, d.isoformat(), None) for p, d in self.parts if y - 1 <= d.year <= y + 1])
            routes[f"/published/{y}-01-01/{y}-12-31?collection=CREC"] = page(self.daily.get(y, []))
        return FakeTransport(routes)


def _run(home, world: ScannedWorld, years, sources):
    from crecsearch.sources.govinfo_articles import ArticleSource
    reg = Registry()
    reg.register(ScannedSource(today=lambda: TODAY))
    reg.register(ArticleSource("CREC", "CREC", "daily", (1994, None), today=lambda: TODAY))
    clock = FakeClock()
    t = world.transport(range(min(years) - 1, max(years) + 2))
    client = GovInfo("k", transport=t, clock=clock, sleep=clock.sleep)
    status = run(home, client, FakeEmbedder(8), sources=list(sources), start=date(min(years), 1, 1),
                 end=date(max(years), 12, 31), stop=threading.Event(), registry=reg)
    return status, t


def test_indexer_runs_the_scanned_source(tmp_path):
    w = ScannedWorld()
    gids = w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5)])
    status, t = _run(tmp_path, w, [1941], ["CRECB-scanned"])
    assert status.state == "done", status
    assert not any("zip" in c[0] for c in t.calls)
    with Index(tmp_path) as ix:
        debate, unit, passages = ix.debate(f"{gids[1]}-d0")
        assert debate.heading == "PAYMENT OF PENSIONS" and unit.scanned and unit.date == date(1941, 3, 5)
        assert [p.citation for p in passages] == ["87 Cong. Rec. 3-4 (1941)"]
        assert passages[0].scanned and passages[0].pdf_url.endswith(f"{gids[1]}.pdf#page=1")
        assert ix.coverage() == {"CRECB-scanned": {1941: 2}}


def test_indexer_runs_parts_with_and_without_the_volume_in_their_id(tmp_path):
    w = ScannedWorld()
    old_ids = w.part(87, 3, [date(1941, 3, 4)])
    new_ids = w.part(87, 4, [date(1941, 3, 5)], volume_in_id=False)
    status, t = _run(tmp_path, w, [1941], ["CRECB-scanned"])
    assert status.state == "done", status
    assert new_ids == ["GPO-CRECB-1941-pt4-1-1"]
    with Index(tmp_path) as ix:
        assert ix.coverage() == {"CRECB-scanned": {1941: 2}}
        for gid in old_ids + new_ids:
            _, unit, passages = ix.debate(f"{gid}-d0")
            assert unit.volume == 87 and passages[0].citation.startswith("87 Cong. Rec. ")


def test_indexer_fails_a_unit_with_no_volume_anywhere_visibly(tmp_path):
    w = ScannedWorld()
    w.part(87, 3, [date(1941, 3, 4)])
    w.part(87, 4, [date(1941, 3, 5)], volume_in_id=False,
           package_summary={"congress": "77", "session": "1", "title": "Part 4"})
    status, _ = _run(tmp_path, w, [1941], ["CRECB-scanned"])
    assert status.state == "incomplete" and any("failed" in r for r in status.reasons)
    conn = sqlite3.connect(tmp_path / "progress.db")
    try:
        assert conn.execute("SELECT unit_id FROM units WHERE stage='failed'").fetchall() == [
            ("GPO-CRECB-1941-pt4-1-1",)]
        assert any("no volume" in m for (m,) in conn.execute("SELECT message FROM errors"))
    finally:
        conn.close()


def test_scanned_bound_edition_replaces_the_daily_edition(tmp_path):
    w = ScannedWorld()
    days = [date(1995, 3, 1), date(1995, 3, 2)]
    for day in days:
        w.daily_issue(day)
    w.part(141, 4, days)
    status, t = _run(tmp_path, w, [1995], ["CREC", "CRECB-scanned"])
    assert status.state == "done", status
    with Index(tmp_path, readonly=True) as ix:
        rows = ix.conn.execute("SELECT DISTINCT year, edition FROM passages").fetchall()
    assert rows == [(1995, "bound")]
    assert not any("/packages/CREC-" in c[0] for c in t.calls)  # the daily edition never fetched


def test_outage_probe_after_a_scanned_fetch_asks_for_the_summary_only(tmp_path, monkeypatch):  # M6
    from crecsearch import indexer
    monkeypatch.setattr(indexer, "OUTAGE_WAITS", (0.001,))
    w = ScannedWorld()
    gids = w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)])
    pkg = "GPO-CRECB-1941-pt3-v87"
    bad = f"/packages/{pkg}/granules/{gids[2]}/pdf"
    w.routes[bad] = Response(500, {}, b"")  # govinfo answers 500 for this unit's PDF only
    status, t = _run(tmp_path, w, [1941], ["CRECB-scanned"])
    assert status.state == "incomplete"  # the unit failed (charged: govinfo answered the probes)
    called = [c[0] for c in t.calls]
    pdfs = [c[0] for c in t.calls if c[0].endswith("/pdf") and not c[2].get("Range")]
    for gid in gids[:2]:  # downloaded once each: the probes never fetch a whole PDF again
        assert pdfs.count(f"https://api.govinfo.gov/packages/{pkg}/granules/{gid}/pdf") == 1
    probed = [gid for gid in gids[:2]
              if called.count(f"https://api.govinfo.gov/packages/{pkg}/granules/{gid}/summary") > 1]
    assert probed  # the probe was the last good unit's summary
    ranged = [c for c in t.calls if c[0].endswith("/pdf") and c[2].get("Range")]
    assert ranged  # the probe: the last good unit's summary plus the first bytes of its PDF
    assert all(c[2]["Range"] == "bytes=0-1023" for c in ranged)
    src = ScannedSource(today=lambda: TODAY)
    client, t = _client(_fetch_routes(b""))
    src.probe(client, UnitRef("CRECB-scanned", P73, G73))
    assert [(c[0], c[2].get("Range")) for c in t.calls] == [
        (f"https://api.govinfo.gov/packages/{P73}/granules/{G73}/summary", None),
        (f"https://api.govinfo.gov/packages/{P73}/granules/{G73}/pdf", "bytes=0-1023")]
    from crecsearch.sources.govinfo_articles import ArticleSource  # CREC probes by fetching again
    assert getattr(ArticleSource, "probe", None) is None


class _ContentOutage:
    """Summaries and listings answer, but from the `first` PDF request on (counting from 1,
    ranged requests too), `n` PDF requests fail."""

    def __init__(self, inner, n, first=2):
        self.inner, self.n, self.first, self.count = inner, n, first, 0
        self.calls = inner.calls

    def __call__(self, url, params, headers=None):
        if url.endswith("/pdf"):
            self.count += 1
            if self.first <= self.count < self.first + self.n:
                self.calls.append((url, dict(params), dict(headers or {})))
                return Response(500, {}, b"")
        return self.inner(url, params, headers)


def test_content_outage_with_summaries_answering_waits_and_charges_nothing(tmp_path, monkeypatch):
    from crecsearch import indexer
    waits = []
    real = indexer._Run._outage_wait
    monkeypatch.setattr(indexer, "OUTAGE_WAITS", (0.001,))
    monkeypatch.setattr(indexer._Run, "_outage_wait",
                        lambda self, sec: (waits.append(sec), real(self, sec))[1])
    w = ScannedWorld()
    w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)])
    reg = Registry()
    reg.register(ScannedSource(today=lambda: TODAY))
    clock = FakeClock()
    t = _ContentOutage(w.transport([1940, 1941, 1942]), 40)
    client = GovInfo("k", transport=t, clock=clock, sleep=clock.sleep)
    status = run(tmp_path, client, FakeEmbedder(8), sources=["CRECB-scanned"],
                 start=date(1941, 1, 1), end=date(1941, 12, 31), stop=threading.Event(), registry=reg)
    assert waits  # an outage: the run waited
    assert status.state == "done", status  # and finished: no unit was marked failed
    import sqlite3
    conn = sqlite3.connect(tmp_path / "progress.db")
    assert conn.execute("SELECT max(attempts), count(*) FROM units").fetchone() == (0, 3)
    assert conn.execute("SELECT count(*) FROM units WHERE stage='failed'").fetchone() == (0,)


def _spy_waits(monkeypatch) -> list[float]:
    from crecsearch import indexer
    waits: list[float] = []
    real = indexer._Run._outage_wait
    monkeypatch.setattr(indexer, "OUTAGE_WAITS", (0.001,))
    monkeypatch.setattr(indexer._Run, "_outage_wait",
                        lambda self, sec: (waits.append(sec), real(self, sec))[1])
    return waits


def _scanned_run(home, transport, years, stop=None):
    reg = Registry()
    reg.register(ScannedSource(today=lambda: TODAY))
    clock = FakeClock()
    client = GovInfo("k", transport=transport, clock=clock, sleep=clock.sleep)
    return run(home, client, FakeEmbedder(8), sources=["CRECB-scanned"], start=date(min(years), 1, 1),
               end=date(max(years), 12, 31), stop=stop or threading.Event(), registry=reg)


def _units(home) -> list[tuple[str, int, int]]:
    conn = sqlite3.connect(home / "progress.db")
    try:
        return conn.execute("SELECT stage, max(attempts), count(*) FROM units GROUP BY stage "
                            "ORDER BY stage").fetchall()
    finally:
        conn.close()


def _guarded(seconds: float = 20.0) -> tuple[threading.Event, threading.Timer]:
    """A stop event set after `seconds`: a run that never ends comes back "paused"."""
    stop = threading.Event()
    timer = threading.Timer(seconds, stop.set)
    timer.daemon = True
    timer.start()
    return stop, timer


def test_content_outage_from_the_runs_first_pdf_charges_nothing(tmp_path, monkeypatch):  # r3 A
    waits = _spy_waits(monkeypatch)
    w = ScannedWorld()
    w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)])
    t = _ContentOutage(w.transport([1940, 1941, 1942]), 200, first=1)
    stop, timer = _guarded()
    status = _scanned_run(tmp_path, t, [1941], stop)
    timer.cancel()
    assert waits and status.state == "done", status
    assert _units(tmp_path) == [("indexed", 0, 3)]


def test_content_outage_from_a_later_years_first_pdf_charges_nothing(tmp_path, monkeypatch):  # r3 A
    waits = _spy_waits(monkeypatch)
    w = ScannedWorld()
    w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)])
    w.part(88, 1, [date(1942, 3, 4), date(1942, 3, 5), date(1942, 3, 6)])
    t = _ContentOutage(w.transport([1940, 1941, 1942, 1943]), 200, first=4)  # 1942 first, then 1941
    stop, timer = _guarded()
    status = _scanned_run(tmp_path, t, [1941, 1942], stop)
    timer.cancel()
    assert waits and status.state == "done", status
    assert _units(tmp_path) == [("indexed", 0, 6)]


def test_content_outage_on_a_resumed_run_charges_nothing(tmp_path, monkeypatch):  # r3 A
    """The year was listed by an earlier run that stopped before any download: no request of
    this run has answered when the content downloads fail, and the listing still answers."""
    waits = _spy_waits(monkeypatch)
    w = ScannedWorld()
    w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)])
    inner = w.transport([1940, 1941, 1942])
    stop = threading.Event()

    def stop_at_the_first_pdf(url, params, headers=None):
        if url.endswith("/pdf"):
            stop.set()
            return Response(500, {}, b"")
        return inner(url, params, headers)
    status = _scanned_run(tmp_path, stop_at_the_first_pdf, [1941], stop)
    assert status.state == "paused" and _units(tmp_path) == [("listed", 0, 3)]
    t = _ContentOutage(w.transport([1940, 1941, 1942]), 200, first=1)
    stop, timer = _guarded()
    status = _scanned_run(tmp_path, t, [1941], stop)
    timer.cancel()
    assert waits and status.state == "done", status
    assert _units(tmp_path) == [("indexed", 0, 3)]


def test_content_outage_probes_units_an_earlier_run_fetched(tmp_path, monkeypatch):  # r3 A
    waits = _spy_waits(monkeypatch)
    w = ScannedWorld()
    w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)])
    w.part(88, 1, [date(1942, 3, 4), date(1942, 3, 5), date(1942, 3, 6)])
    status = _scanned_run(tmp_path, w.transport([1941, 1942, 1943]), [1942])
    assert status.state == "done" and _units(tmp_path) == [("indexed", 0, 3)]
    t = _ContentOutage(w.transport([1940, 1941, 1942, 1943]), 200, first=1)
    stop, timer = _guarded()
    status = _scanned_run(tmp_path, t, [1941, 1942], stop)
    timer.cancel()
    assert waits and status.state == "done", status
    assert _units(tmp_path) == [("indexed", 0, 6)]
    assert any("1942" in c[0] and c[2].get("Range") for c in t.calls)  # probed 1942's content


def test_one_unit_failing_for_good_while_the_probes_own_requests_fail_is_failed(tmp_path, monkeypatch):
    """r3 B: the last unit's PDF answers 500 for good, and so does every ranged request (the
    good units' probes fail for reasons of their own): the unit is failed, the run ends."""
    waits = _spy_waits(monkeypatch)
    w = ScannedWorld()
    gids = w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)])
    pkg = "GPO-CRECB-1941-pt3-v87"
    w.routes[f"/packages/{pkg}/granules/{gids[2]}/pdf"] = Response(500, {}, b"")
    inner = w.transport([1940, 1941, 1942])

    def t(url, params, headers=None):
        if (headers or {}).get("Range"):
            inner.calls.append((url, dict(params), dict(headers or {})))
            return Response(500, {}, b"")
        return inner(url, params, headers)
    stop, timer = _guarded()
    status = _scanned_run(tmp_path, t, [1941], stop)
    timer.cancel()
    assert status.state == "incomplete", status
    assert _units(tmp_path) == [("failed", 3, 1), ("indexed", 0, 2)]
    assert waits == []  # govinfo was seen to answer: never an outage


def test_a_held_set_failing_past_the_give_up_is_charged_and_the_run_ends(tmp_path, monkeypatch):
    """r3 B backstop: every PDF of the only year answers 500 for good and none ever answered
    (indistinguishable from a content outage): after OUTAGE_GIVE_UP seconds of waiting the held
    units are charged, so the run ends instead of waiting forever."""
    from crecsearch import indexer
    waits = _spy_waits(monkeypatch)
    monkeypatch.setattr(indexer, "OUTAGE_GIVE_UP", 0.005)
    w = ScannedWorld()
    w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)])
    t = _ContentOutage(w.transport([1940, 1941, 1942]), 10 ** 9, first=1)
    stop, timer = _guarded()
    status = _scanned_run(tmp_path, t, [1941], stop)
    timer.cancel()
    assert status.state == "incomplete", status
    assert _units(tmp_path) == [("failed", 3, 3)]
    assert waits


def test_line_end_hyphen_across_a_page_break_joins_with_the_headers_out():  # fix round 2
    """`com-` at the foot of a page, the running header, then `mittee`: the vocabulary is
    built from the cleaned text, so the header's first token isn't taken for the right half
    and `mittee` doesn't count as a standalone word (which would keep `com-mittee`)."""
    pages = [header(3) + "\nSENATE\nWEDNESDAY, MARCH 6, 1873\nPAYMENT OF PENSIONS.\n"
             "Mr. SMITH. The com bill went to the com-",
             header(4) + "\nmittee on pensions, and the com adjourned."]
    raw = raw73()
    raw = RawUnit(raw.ref, raw.summary, "\f".join(pages).encode())
    unit, debates = split(raw)
    text = " ".join(p.text for _, ps in debates for p in ps)
    assert "committee on pensions" in text and "com-mittee" not in text


# ---- fix round 4: a held unit's own cheap probe never excuses it; an offline Mac loses nothing
class _FullPdfFails:
    """Every whole (non-Range) PDF download answers 500 for good, while listings, summaries
    and ranged requests answer; optionally, every request raises a network error for `offline`
    calls from the first PDF request on (the Mac losing its network)."""

    def __init__(self, inner, offline=0):
        self.inner, self.offline, self.calls = inner, offline, inner.calls
        self.full = 0
        self.started = False

    def __call__(self, url, params, headers=None):
        if url.endswith("/pdf"):
            self.started = True
        if self.started and self.offline > 0:
            self.offline -= 1
            raise ConnectionError("network is down")
        if url.endswith("/pdf") and not (headers or {}).get("Range"):
            self.full += 1
            self.calls.append((url, dict(params), dict(headers or {})))
            return Response(500, {}, b"")
        return self.inner(url, params, headers)


@pytest.mark.parametrize("n_units", [1, 3])
def test_held_unit_whose_own_probe_answers_while_its_download_fails_is_failed(
        tmp_path, monkeypatch, n_units):
    """r4: nothing fetched yet (no unit to vouch for content); each unit's summary and Range
    head answer while its whole download fails. Its own cheap probe doesn't show its download
    works: it is charged each time, failed after its attempts, and the run ends."""
    from crecsearch.govinfo import BACKOFF
    waits = _spy_waits(monkeypatch)
    w = ScannedWorld()
    w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)][:n_units])
    t = _FullPdfFails(w.transport([1940, 1941, 1942]))
    stop, timer = _guarded(8)
    status = _scanned_run(tmp_path, t, [1941], stop)
    timer.cancel()
    assert status.state == "incomplete", status
    assert _units(tmp_path) == [("failed", 3, n_units)]
    assert waits == []  # govinfo answered: never an outage
    # per attempt: the download and at most one whole-fetch probe, each with its retries
    assert t.full <= n_units * 3 * 2 * (len(BACKOFF) + 1)


def test_held_unit_whose_own_probe_answers_after_an_outage_wait_is_charged(tmp_path, monkeypatch):
    """r4, the same after an outage wait: the network is down from the first PDF on, then
    back; the unit's summary and Range head answer but its whole download keeps failing. Its
    own probe answering after the wait doesn't excuse it: failed after its attempts."""
    waits = _spy_waits(monkeypatch)
    w = ScannedWorld()
    w.part(87, 3, [date(1941, 3, 4)])
    t = _FullPdfFails(w.transport([1940, 1941, 1942]), offline=40)
    stop, timer = _guarded(8)
    status = _scanned_run(tmp_path, t, [1941], stop)
    timer.cancel()
    assert waits, "the network outage was waited out"
    assert status.state == "incomplete", status
    assert _units(tmp_path) == [("failed", 3, 1)]
    assert t.full <= 3 * 2 * 6


def test_network_down_past_the_give_up_charges_nothing(tmp_path, monkeypatch):
    """r4 Minor: the listing itself unreachable (the Mac offline) for longer than
    OUTAGE_GIVE_UP: the units aren't charged; the run waits on and finishes once back."""
    from crecsearch import indexer
    waits = _spy_waits(monkeypatch)
    monkeypatch.setattr(indexer, "OUTAGE_GIVE_UP", 0.005)
    w = ScannedWorld()
    w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)])
    inner = w.transport([1940, 1941, 1942])
    state = {"left": 600, "started": False}

    def t(url, params, headers=None):
        if url.endswith("/pdf"):
            state["started"] = True
        if state["started"] and state["left"] > 0:
            state["left"] -= 1
            raise ConnectionError("network is down")
        return inner(url, params, headers)
    stop, timer = _guarded(8)
    status = _scanned_run(tmp_path, t, [1941], stop)
    timer.cancel()
    assert status.state == "done", status
    assert _units(tmp_path) == [("indexed", 0, 3)]
    assert sum(waits) > 0.005 * 3  # waited well past the give-up while offline


def test_flapping_probes_back_off_and_give_up_across_settles(tmp_path, monkeypatch):
    """r4 backoff: the last unit's download fails for good while govinfo's content flaps:
    each settle's first probe finds it down, the probe after the wait finds it up, so the
    unit is retried uncharged. The waits must grow (only a real download or listing resets
    them, not a probe), and the give-up counts the waits of all those settles, so the unit is
    charged in the end and the run finishes instead of cycling forever."""
    from crecsearch import indexer
    waits = _spy_waits(monkeypatch)
    monkeypatch.setattr(indexer, "OUTAGE_WAITS", (0.001, 0.002, 0.004))
    monkeypatch.setattr(indexer, "OUTAGE_GIVE_UP", 0.05)
    w = ScannedWorld()
    gids = w.part(87, 3, [date(1941, 3, 4), date(1941, 3, 5), date(1941, 3, 6)])
    inner = w.transport([1940, 1941, 1942])
    seen = {"pdf": set(), "probes": 0}

    def t(url, params, headers=None):
        ranged = bool((headers or {}).get("Range"))
        if url.endswith("/pdf"):
            if gids[2] in url and not ranged:
                return Response(500, {}, b"")  # the last unit's download fails for good
            if (url in seen["pdf"] or gids[2] in url) and seen["probes"] % 2:
                return Response(500, {}, b"")  # content down during odd probes
            seen["pdf"].add(url)
        elif "/published/" in url and seen["pdf"]:
            seen["probes"] += 1  # a probe's one-day listing: down, up, down, up ...
        return inner(url, params, headers)
    stop, timer = _guarded(10)
    status = _scanned_run(tmp_path, t, [1941], stop)
    timer.cancel()
    assert status.state == "incomplete", status
    assert _units(tmp_path) == [("failed", 3, 1), ("indexed", 0, 2)]
    assert len(waits) >= 3 and max(waits) > waits[0], waits


# ---- the 1940 units once refused at parse (fixtures/CRECB-1940-refused) ----------------------
P40 = "GPO-CRECB-1940-pt1-v86"
CITE40 = re.compile(r"^86 Cong\. Rec\. (\d+)(?:-(\d+))? \(1940\)$")
# (granule suffix, PDF page from 1, the page printed there) — verified by the neighbours
REFUSED_1940 = [
    ("12-1", 3, 527),    # `1940 CON.GRESSIONAL RECORD-SENATE`: number missing, title garbled
    ("25-1", 1, 1131),   # `1940 CO.NGRESSIONAL REGORD-SENATE 1131 ·`
    ("18-2", 14, 750),   # `. 750 CONGRESSIONAL RECORD-HOUSE lJANUARY 29`
    ("20-1", 22, 837),   # `1940 CONGRESSIONAL RECORD-HOUSE 887` between 836 and 838
    ("17-2", 28, 714),   # `714 CONGRESSIONAL RECORD-HOUSE ITANUARY 25`
    ("18-1", 6, 720),    # `720 CONGRESSIONAL RECORD-SENATE JANUARY . 29`
]


def raw40(suffix: str) -> RawUnit:
    g = f"{P40}-{suffix}"
    s = load("CRECB-1940-refused", f"{g}.summary.json")
    return RawUnit(UnitRef("CRECB-scanned", P40, g), s, text_of("CRECB-1940-refused", g).encode())


def _manifest_1940() -> dict:
    return {u["granule"]: u for u in load("CRECB-1940-refused", "manifest.json")["units"]}


@pytest.mark.parametrize("suffix,pdf_page,printed", REFUSED_1940)
def test_1940_refused_units_read_the_right_page(suffix, pdf_page, printed):
    text = text_of("CRECB-1940-refused", f"{P40}-{suffix}")
    m = ocr.page_map(text, 1940)
    assert m.reason is None, m.reason
    numbers = [int(n) for n in m.numbers]
    assert numbers[pdf_page - 1] == printed
    # every page consecutive: no re-anchor was needed in any of these units
    assert numbers == list(range(numbers[0], numbers[0] + len(numbers)))
    assert len(numbers) == _manifest_1940()[f"{P40}-{suffix}"]["pdf_pages"]


@pytest.mark.parametrize("suffix,pdf_page,printed", REFUSED_1940)
def test_1940_refused_units_cite_a_passage_on_that_page(suffix, pdf_page, printed):
    unit, debates = split(raw40(suffix))
    passages = [p for _, ps in debates for p in ps]
    assert passages and all(CITE40.match(p.citation) for p in passages)
    assert all(int(p.page_end) - int(p.page_start) <= 2 for p in passages)
    # a line from the middle of the unit's own text on that PDF page is in a passage cited
    # with that page
    own = ocr.trim(text_of("CRECB-1940-refused", f"{P40}-{suffix}"), unit.chamber, unit.date).text
    page = ocr._strip_controls(own).split("\f")[pdf_page - 1]
    lines = [ln.strip() for ln in page.split("\n") if len(ln.strip()) > 30]
    line = _squash(lines[len(lines) // 2])
    found = [p for p in passages if line in _squash(p.text)]
    assert found
    for p in found:
        assert int(p.page_start) <= printed <= int(p.page_end)
        span = p.page_start if p.page_start == p.page_end else f"{p.page_start}-{p.page_end}"
        assert p.citation == f"86 Cong. Rec. {span} (1940)"
    assert any(str(printed) in (p.page_start, p.page_end) for p in found)


def test_1940_indexed_units_unchanged():
    expect = {"17-1": range(661, 688), "2-2": range(46, 59)}
    for suffix, pages in expect.items():
        assert _manifest_1940()[f"{P40}-{suffix}"]["status"] == "indexed"
        m = ocr.page_map(text_of("CRECB-1940-refused", f"{P40}-{suffix}"), 1940)
        assert m.reason is None and m.notes == ()
        assert m.numbers == [str(n) for n in pages]
        split(raw40(suffix))


def test_lone_misread_header_between_agreeing_pages_is_overridden():
    # 887 for 837 (one digit), between 836 and 838: the offset wins, noted for the log
    m = ocr.page_map(_pages_text(header(3), header(4), header(9), header(6), header(7)))
    assert m.reason is None and m.numbers == ["3", "4", "5", "6", "7"]
    assert any("PDF page 3" in n and "9" in n for n in m.notes)
    # a missing number (the year alone on an odd page) is the offset's page
    m = ocr.page_map(_pages_text(header(526, 1940, "JANUARY 19"), "1940 CON.GRESSIONAL RECORD-SENATE",
                                 header(528, 1940, "JANUARY 20")), 1940)
    assert m.reason is None and m.numbers == ["526", "527", "528"]


def test_lone_misreads_overridden_only_while_most_headers_agree():
    # every other header disagrees: no consistent offset, refused
    pages = [header(3), header(9), header(5), header(11), header(7)]
    assert ocr.page_map(_pages_text(*pages)).reason
    # two misreads, each between agreeing pages, in a unit where most agree: overridden
    pages = [header(3), header(9), header(5), header(6), header(13), header(8)]
    assert ocr.page_numbers(_pages_text(*pages)) == ["3", "4", "5", "6", "7", "8"]


def test_real_plate_and_skip_still_re_anchor_around_a_misread():
    # a skip (two pages never scanned) shifts several consecutive pages: re-anchored
    text = _pages_text(header(3), header(4), header(5), header(8), header(9), header(10))
    assert ocr.page_numbers(text) == ["3", "4", "5", "8", "9", "10"]
    # a plate, then a misread among the pages after it
    text = _pages_text(header(3), header(4), "PLATE", header(5), header(6), header(17), header(8))
    assert ocr.page_numbers(text) == ["3", "4", "4", "5", "6", "7", "8"]


def test_header_numbers_skip_year_day_and_ocr_debris():
    h = lambda line: ocr._header_numbers(line, 1940)
    assert h("1940 CON.GRESSIONAL RECORD-SENATE") == []
    assert h("1940 CO.NGRESSIONAL REGORD-SENATE 1131 ·") == [(1131, "right")]
    assert h(". 750 CONGRESSIONAL RECORD-HOUSE lJANUARY 29") == [(750, "left")]
    assert h("714 CONGRESSIONAL RECORD-HOUSE ITANUARY 25") == [(714, "left")]
    assert h("720 CONGRESSIONAL RECORD-SENATE JANUARY . 29") == [(720, "left")]
    assert h("1940 CONGRESSIONAL RECORD-HOUSE 697 . . .") == [(697, "right")]
    # page 1940 of the 1940 volume is an even page: the number left of the title, the date right
    assert h("1940 CONGRESSIONAL RECORD-SENATE FEBRUARY 26") == [(1940, "left")]
    assert ocr._is_running_header("1940 CONGR~SSIONAL ~ECORD-SENATE 683")
    assert ocr._is_running_header("1940 _CONGEESSIONAL RECORD-SENATE 727")
    assert not ocr._is_running_header("CONGRESSMAN SMITH OF OHIO")


def test_ambiguous_header_read_by_the_run_around_it():
    # two sided numbers: the one fitting the pages around it
    text = _pages_text(header(3), header(4), "4 CONGRESSIONAL RECORD. 5", header(6), header(7))
    assert ocr.page_numbers(text) == ["3", "4", "5", "6", "7"]
    # between runs that disagree (5 fits before, 4 after): which page it is can't be told
    text = _pages_text(header(3), header(4), "4 CONGRESSIONAL RECORD. 5", header(5), header(6))
    assert ocr.page_map(text).reason and "ambiguous" in ocr.page_map(text).reason


# ---- OCR-confusable misreads at a unit's edges (Search Final: confusable digits) -------------
def test_confusable_misread_on_the_last_page_is_overridden():
    # the real 1940 case: 7697 scanned as `1691` on the last numbered page (one neighbour only)
    m = ocr.page_map(_pages_text(header(7694), header(7695), header(7696), header(1691)))
    assert m.reason is None and m.numbers == ["7694", "7695", "7696", "7697"]
    assert any("PDF page 4" in n and "1691" in n and "7697" in n for n in m.notes)


def test_confusable_misread_on_the_first_page_is_overridden():
    m = ocr.page_map(_pages_text(header(1691), header(7698), header(7699), header(7700)))
    assert m.reason is None and m.numbers == ["7697", "7698", "7699", "7700"]
    assert any("PDF page 1" in n and "1691" in n for n in m.notes)


def test_confusable_misread_at_an_edge_is_logged_as_a_warning(caplog):
    caplog.set_level("WARNING", logger="crecsearch.sources.crecb_scanned")
    raw = raw73()
    pages = [header(3) + _OPENING, header(4) + "\nfourth words.", header(5) + "\nfifth words.",
             header(0) + "\nsixth words."]  # 6 read as 0 (confusable), the last page
    one = RawUnit(raw.ref, raw.summary, "\f".join(pages).encode())
    unit, _ = split(one)
    assert unit.pages == ("3", "6")
    assert any(G73 in m and "reads 0" in m and "cited as 6" in m for m in _messages(caplog))


@pytest.mark.parametrize("pages", [
    [header(117), header(118), header(119), header(121)],     # a true skip at the edge: 120 gone?
    [header(122), header(123), header(124), header(126)],     # 5/6 confusable, but one page off
    [header(7694), header(7695), header(7696), header(4697)],  # 7/4 is not a confusable pair
    [header(7695), header(7696), header(1691)],                # only two headers agree
    [header(7694), header(7695), header(7696), header(1691), header(1092)],  # three at the edge
    [header(7694), header(7695), header(7696), header(769)],   # a digit lost: not the same count
])
def test_edge_disagreement_not_a_confusable_misread_still_refuses(pages):
    m = ocr.page_map(_pages_text(*pages))
    assert m.reason and m.numbers == [None] * len(pages)


def test_two_consecutive_confusable_misreads_mid_section_are_overridden():
    # one offset between them (1693, 1694 for 7693, 7694)
    pages = [header(n) for n in (7690, 7691, 7692, 1693, 1694, 7695, 7696)]
    m = ocr.page_map(_pages_text(*pages))
    assert m.reason is None and m.numbers == [str(n) for n in range(7690, 7697)]
    assert len([n for n in m.notes if "misread" in n]) == 2
    # different offsets (1698 for 7693, 1094 for 7694)
    pages = [header(n) for n in (7690, 7691, 7692, 1698, 1094, 7695, 7696)]
    m = ocr.page_map(_pages_text(*pages))
    assert m.reason is None and m.numbers == [str(n) for n in range(7690, 7697)]


def test_two_consecutive_misreads_not_confusable_still_refuse():
    pages = [header(n) for n in (7690, 7691, 7692, 4693, 4694, 7695, 7696)]
    assert ocr.page_map(_pages_text(*pages)).reason
    # three consecutive confusable misreads are too many
    pages = [header(n) for n in (7690, 7691, 7692, 1693, 1694, 1695, 7696, 7697, 7698, 7699)]
    assert ocr.page_map(_pages_text(*pages)).reason


def test_confusable_digits_table():
    c = ocr._confusable
    assert c(1691, 7697) and c(120, 128) and c(1094, 7694) and c(353, 858)
    assert not c(121, 120) and not c(126, 125)  # a plausible skip, even where digits are confusable
    assert not c(4697, 7697) and not c(769, 7697) and not c(7697, 7697)
