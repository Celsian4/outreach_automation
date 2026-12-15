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
    # Rule: a line-end hyphen between letters, the next line starting in lower case, is a
    # word broken by the line: joined without the hyphen, unless the hyphenated form appears
    # elsewhere in the unit. A soft hyphen (U+00AD) is always dropped, joining its halves.
    text = ("the consti-\ntution of a well-\nknown State and the nomina­\ntion of an "
            "infor­mation officer, so to-mor­\nrow we\x07 meet.")
    para_text = " ".join(p.text for p in ocr.clean(text))
    assert "constitution" in para_text and "wellknown" in para_text
    assert "nomination" in para_text and "information" in para_text and "to-morrow" in para_text
    assert "­" not in para_text and "\x07" not in para_text
    text2 = text + "\nA well-known man spoke."
    assert "a well-known State" in " ".join(p.text for p in ocr.clean(text2))
    # a hyphen before a capital or a digit is kept (Anti-Saloon, 1935-36), with no space
    assert "Anti-Saloon League" in " ".join(p.text for p in ocr.clean("the Anti-\nSaloon League"))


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


def test_page_numbers_read_from_running_headers():
    assert ocr.page_numbers(text_of("CRECB-1873", G73)) == [str(n) for n in range(3, 20)]
    assert ocr.page_numbers(text_of("CRECB-1935", G35)) == [str(n) for n in range(3978, 4045)]
    # one readable header in the whole unit: trusted only if its side fits the page (odd
    # numbers at the right of the header, even at the left)
    assert ocr.page_numbers(header(7) + "\nwords") == ["7"]
    assert ocr.page_numbers("7 CONGRESSIONAL RECORD. MARCH 6,\nwords") == [None]
    # headers that disagree, or none readable: no page numbers at all (never guessed)
    pages = [header(3), header(4), header(9), header(10)]
    assert ocr.page_numbers("\f".join(p + "\nwords" for p in pages)) == [None] * 4
    assert ocr.page_numbers("garbled\nwords\fmore words") == [None, None]
    # a misread header (`1R` for 18, `13` for 15) is outvoted
    pages = [header(13), header(14), "13 CONGRESSIONAL RECORD. MARCH 6,", header(16)]
    assert ocr.page_numbers("\f".join(p + "\nwords" for p in pages)) == ["13", "14", "15", "16"]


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

    def part(self, vol: int, n: int, days: list[date]) -> list[str]:
        year = days[0].year
        pkg = f"GPO-CRECB-{year}-pt{n}-v{vol}"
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
        self.routes[f"/packages/{pkg}/summary"] = ok({"congress": "104", "session": "1",
                                                      "fields": [{"name": "volume", "value": str(vol)}]})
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
