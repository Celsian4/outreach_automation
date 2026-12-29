from __future__ import annotations

import gzip
import json
import sqlite3
from datetime import date

import pytest

from crecsearch.columns import Page, Word
from crecsearch.config import Config
from crecsearch.govinfo import GovInfo, Response
from crecsearch.sources import RawUnit, UnitRef, get
from crecsearch.sources.globe import (GlobeSource, chamber_mark, cite, head_appendix,
                                      head_chamber, head_date, head_numbers, head_session,
                                      page_numbers)
from crecsearch.testing.fakes import FakeClock, FakeTransport, ok
from crecsearch.testing.hocr import chocr


# ---- page numbers ----------------------------------------------------------------------------
def test_head_numbers_take_standalone_numbers():
    assert head_numbers(["THE CONGRESSIONAL GLOBE. 633", "Feb. 25, 1852."]) == [633, 25, 1852]


def test_page_numbers_agree_on_an_offset_and_fill_gaps():
    # leaves 0-1 are a title page; pages 101.. from leaf 2; leaf 5 misread, leaf 6 unread
    ia = ["", "", "101", "102", "103", "801", "", "106", "107", "108"]
    heads = [[] for _ in ia]
    assert page_numbers(ia, heads) == [None, None, 101, 102, 103, 104, 105, 106, 107, 108]


def test_page_numbers_from_running_heads_and_years_never_win():
    ia = [""] * 8
    heads = [[f"{400 + i}", "May 27", "1852."] for i in range(8)]
    assert page_numbers(ia, heads) == [400 + i for i in range(8)]


def test_page_numbers_restart_at_a_new_session_in_a_reel():
    ia = [str(n) for n in (898, 899, 900, 901, 1, 2, 3, 4)]
    assert page_numbers(ia, [[]] * 8) == [898, 899, 900, 901, 1, 2, 3, 4]


def test_page_numbers_need_enough_votes():
    assert page_numbers(["", "5", ""], [[], [], []]) == [None, None, None]


# ---- dates and chambers ----------------------------------------------------------------------
def test_head_date_reads_month_day_and_year():
    assert head_date(["THE CONGRESSIONAL GLOBE.", "Feb. 25,", "1852."], None, None) == date(1852, 2, 25)


def test_head_date_carries_the_year_and_rolls_over_in_january():
    assert head_date(["May 27"], date(1834, 5, 20), None) == date(1834, 5, 27)
    assert head_date(["Jan. 3,"], date(1845, 12, 20), None) == date(1846, 1, 3)


def test_head_date_rejects_recess_days_and_jumps_backwards():
    assert head_date(["Sept. 15,", "1866."], None, None) is None  # no session then
    assert head_date(["Feb. 2,", "1852."], date(1852, 3, 1), None) is None


def test_head_date_uses_the_item_year_when_nothing_else():
    assert head_date(["March 10"], None, 1853) == date(1853, 3, 10)  # Senate special session
    assert head_date(["no date here"], None, 1853) is None


def test_chamber_marks():
    assert chamber_mark("IN SENATE.") == "senate"
    assert chamber_mark("HOUSE OF REPRESENTATIVES.") == "house"
    assert chamber_mark("The Senate then adjourned.") is None
    assert head_chamber(["Kansas—Mr. Smith.", "Ho. of Reps."]) == "house"
    assert head_chamber(["SENATE."]) == "senate"


def test_citations():
    assert cite(date(1866, 6, 1), "2544", "2544") == "Cong. Globe, 39th Cong., 1st Sess. 2544 (1866)"
    assert cite(date(1872, 2, 8), "295", "296", appendix=True) == \
        "Cong. Globe App., 42d Cong., 2d Sess. 295-296 (1872)"
    assert cite(date(1853, 3, 10), "1", "2") == "Cong. Globe, 33d Cong., Spec. Sess. 1-2 (1853)"


# ---- the source end to end -------------------------------------------------------------------
IDENT = "sim_united-states-congress-congressional-globe_1852-02-25_24_40"


def _words(text, x, y):
    out = []
    for tok in text.split():
        out.append(Word(x, y, x + 12 * len(tok), y + 20, tok))
        x += 12 * len(tok) + 12
    return out


def _page(head, left, right):
    lines = [tuple(_words(" ".join(head), 400, 10))]
    for i, t in enumerate(left):
        lines.append(tuple(_words(t, 100, 120 + 30 * i)))
    for i, t in enumerate(right):
        lines.append(tuple(_words(t, 1000, 120 + 30 * i)))
    return Page((0, 0, 2000, 3000), tuple(lines))


FILLER = "and the gentleman from Ohio spoke at length upon the bill before the House today"


def _item_pages():
    title = Page((0, 0, 2000, 3000), (tuple(_words("THE CONGRESSIONAL GLOBE", 400, 900)),))
    pages = [title]
    for k in range(4):
        n = 633 + k
        left = ([("IN SENATE." if k == 0 else FILLER)] + [FILLER] * 14 +
                (["RAILROAD LANDS IN MISSOURI."] if k == 1 else []) + [FILLER] * 14)
        right = ["HOUSE OF REPRESENTATIVES."] + [FILLER] * 28 if k == 2 else [FILLER] * 29
        pages.append(_page([f"{n}", "THE CONGRESSIONAL GLOBE.", "Feb. 25,", "1852."], left, right))
    return pages


def _client(pages, *, page_numbers_json=True):
    gz = gzip.compress(chocr(pages).encode())
    files = [{"name": f"{IDENT}_chocr.html.gz"}] + (
        [{"name": f"{IDENT}_page_numbers.json"}] if page_numbers_json else [])
    pn = {"pages": [{"leafNum": i, "pageNumber": "" if i == 0 else str(632 + i)} for i in range(len(pages))]}
    t = FakeTransport({
        "/advancedsearch.php": ok({"response": {"docs": [
            {"identifier": IDENT, "date": "1852-02-25T00:00:00Z", "year": "1852", "title": "The Congressional Globe 1852-02-25"},
            {"identifier": "sim_x_1853", "date": "1853-01-10T00:00:00Z", "year": "1853"},
            {"identifier": "../etc", "date": "1852-01-01"}]}}),
        f"/metadata/{IDENT}": ok({"files": files, "metadata": {
            "title": "The Congressional Globe 1852-02-25: Vol 24 Iss 40", "date": "1852-02-25",
            "year": "1852", "volume": "24"}}),
        f"/download/{IDENT}/{IDENT}_chocr.html.gz": Response(200, {}, gz),
        f"/download/{IDENT}/{IDENT}_page_numbers.json": ok(pn),
    })
    clock = FakeClock()
    return GovInfo("", transport=t, clock=clock, sleep=clock.sleep), t


def _cfg():
    return Config(sqlite3.connect(":memory:"))


def test_registered_and_needs_no_key():
    src = get("globe")
    assert isinstance(src, GlobeSource) and src.needs_key is False
    assert src.years == (1833, 1873)


def test_list_units_by_item_date_and_safe_ids():
    client, t = _client(_item_pages())
    src = GlobeSource()
    refs = list(src.list_units(client, date(1852, 1, 1), date(1852, 12, 31)))
    assert refs == [UnitRef("globe", IDENT, IDENT)]
    assert list(src.list_units(client, date(1853, 1, 1), date(1853, 12, 31))) == [
        UnitRef("globe", "sim_x_1853", "sim_x_1853")]
    assert sum("advancedsearch" in c[0] for c in t.calls) == 1  # listed once
    assert all("X-Api-Key" not in c[2] for c in t.calls)  # never the govinfo key


def test_fetch_keeps_rebuilt_text_and_page_facts():
    client, _ = _client(_item_pages())
    raw = GlobeSource().fetch(client, UnitRef("globe", IDENT, IDENT))
    pages = raw.html.decode().split("\f")
    assert len(pages) == 5 and raw.summary["pages"][1]["ia"] == "633"
    assert raw.summary["pages"][1]["head"] == ["633 THE CONGRESSIONAL GLOBE. Feb. 25, 1852."]
    # left column first, then the right
    body = pages[1].split("\n")
    assert body[0] == "IN SENATE." and body.index(FILLER) == 1 and len(body) == 29 + 29


def test_parse_and_split_cite_each_page_and_track_chambers():
    client, _ = _client(_item_pages())
    src = GlobeSource()
    raw = src.fetch(client, UnitRef("globe", IDENT, IDENT))
    unit = src.parse(raw)
    assert (unit.congress, unit.session, unit.date, unit.year) == (32, 1, date(1852, 2, 25), 1852)
    assert unit.pages == ("633", "636") and unit.scanned and unit.chamber == "unknown"
    debates = src.split(unit, raw, _cfg())
    assert [d.chamber for d, _ in debates][:2] == ["senate", "senate"]
    assert any(d.heading == "RAILROAD LANDS IN MISSOURI." for d, _ in debates)
    assert debates[-1][0].chamber == "house"
    p = debates[0][1][0]
    assert p.citation.startswith("Cong. Globe, 32d Cong., 1st Sess. 633")
    assert p.pdf_url == f"https://archive.org/details/{IDENT}/page/n1/mode/1up"
    assert all(q.scanned for _, ps in debates for q in ps)


def test_pages_without_numbers_or_dates_are_left_out(caplog):
    pages = _item_pages()
    pages[3] = _page(["THE CONGRESSIONAL GLOBE."], [FILLER] * 20, [FILLER] * 20)  # head unread
    client, _ = _client(pages, page_numbers_json=False)
    src = GlobeSource()
    raw = src.fetch(client, UnitRef("globe", IDENT, IDENT))
    unit = src.parse(raw)
    # leaf 3 has no number of its own, but its neighbours agree on the offset: still page 635
    assert unit.pages == ("633", "636")
    raw2 = RawUnit(raw.ref, {**raw.summary, "pages": [{**p, "head": []} for p in raw.summary["pages"]]}, raw.html)
    with pytest.raises(ValueError, match="no page"):
        src.parse(raw2)


def test_appendix_items_cite_the_appendix():
    client, _ = _client(_item_pages())
    src = GlobeSource()
    raw = src.fetch(client, UnitRef("globe", IDENT, IDENT))
    # the heads, not the title, tell the Appendix (items are misnamed)
    heads = [{**p, "head": [h.replace("THE CONGRESSIONAL", "APPENDIX TO THE CONGRESSIONAL")
                            for h in p["head"]]} for p in raw.summary["pages"]]
    raw = RawUnit(raw.ref, {**raw.summary, "pages": heads}, raw.html)
    unit = src.parse(raw)
    p = src.split(unit, raw, _cfg())[0][1][0]
    assert p.citation.startswith("Cong. Globe App., 32d Cong., 1st Sess. 633")


def test_a_reel_with_two_sessions_cites_each_with_its_own_pages():
    # leaves 1-3: pages 899-901 of the 32d Cong. 1st Sess. (Aug. 1852); leaves 4-7: pages 1-4
    # of the 2d Sess. (Dec. 1852), numbered from 1 again
    pages = [Page((0, 0, 2000, 3000), (tuple(_words("THE CONGRESSIONAL GLOBE", 400, 900)),))]
    for k in range(3):
        pages.append(_page([f"{899 + k}", "Aug. 30,", "1852."], [FILLER] * 29, [FILLER] * 29))
    for k in range(4):
        left = (["IN SENATE."] if k == 0 else []) + [FILLER] * 29
        pages.append(_page([f"{1 + k}", "Dec. 7,", "1852."], left, [FILLER] * 29))
    client, t = _client(pages, page_numbers_json=False)
    src = GlobeSource()
    raw = src.fetch(client, UnitRef("globe", IDENT, IDENT))
    unit = src.parse(raw)
    cites = [p.citation for _, ps in src.split(unit, raw, _cfg()) for p in ps]
    assert any(c.startswith("Cong. Globe, 32d Cong., 1st Sess. 899") for c in cites)
    assert any(c.startswith("Cong. Globe, 32d Cong., 2d Sess. 1") for c in cites)
    assert not any("1st Sess. 1 " in c or "2d Sess. 9" in c for c in cites)


def test_a_bad_identifier_is_refused():
    client, _ = _client(_item_pages())
    with pytest.raises(ValueError):
        GlobeSource().fetch(client, UnitRef("globe", "../etc", "../etc"))


# ---- fixes from the real-sample check (2026-12-20) -------------------------------------------
def test_head_date_takes_only_years_near_the_items():
    # a page number like 1835 in the head is not the year of an 1838 item
    assert head_date(["1835", "Feb. 25,", "1838."], None, None, years=(1837, 1839)) == date(1838, 2, 25)
    assert head_date(["May 2,", "1789"], date(1852, 4, 30), None, years=(1851, 1853)) == date(1852, 5, 2)


def test_head_date_fits_the_session_in_the_head():
    assert head_date(["Feb. 27,", "1862."], None, None, session=(37, 3)) == date(1863, 2, 27)
    assert head_date(["Feb. 27,"], date(1862, 12, 20), None, session=(37, 3)) == date(1863, 2, 27)
    assert head_date(["Feb. 27,", "1863."], None, None, session=(37, 3)) == date(1863, 2, 27)


def test_head_session_and_appendix():
    head = ["APPENDIX TO THE CONGRESSIONAL GLOBE.", "37th Cong....3d Sess. Ho. of Reps."]
    assert head_session(head) == (37, 3) and head_appendix(head)
    assert head_session(["35th CONG....1st SESS."]) == (35, 1)
    assert head_session(["33d Cong.—Spec. Sess."]) == (33, 0)
    assert head_session(["12th Cong. 1st Sess."]) is None
    assert head_session(["THE CONGRESSIONAL GLOBE. Feb. 25, 1852."]) is None
    assert not head_appendix(["THE CONGRESSIONAL GLOBE. 633"])


def test_chamber_marks_at_the_start_of_a_line():
    assert chamber_mark("IN SENATE, Monday, February 5, 1866.") == "senate"
    assert chamber_mark("In the House of Representatives, Tuesday, May 2.") == "house"
    assert chamber_mark("IN THE SENATE OF THE UNITED STATES.") == "senate"
    assert chamber_mark("Senate bill No. 4 was read.") is None


def _raw(ident, heads, ia=None, *, title=None, year="1858", day="", tops=None):
    texts = ["\n".join((tops[i] if tops else []) + [FILLER] * 40) for i in range(len(heads))]
    info = [{"leaf": i, "ia": (ia[i] if ia else ""), "head": h, "columns": 2, "words": 400,
             "dropped": 0} for i, h in enumerate(heads)]
    summary = {"identifier": ident, "title": title or ident, "date": day, "year": year,
               "volume": "", "pages": info}
    return RawUnit(UnitRef("globe", ident, ident), summary, "\f".join(texts).encode())


def _cites(raw):
    src = GlobeSource()
    unit = src.parse(raw)
    return unit, [p.citation for _, ps in src.split(unit, raw, _cfg()) for p in ps]


def test_appendix_is_read_from_the_heads_not_the_item_name():
    # an item named "index" that holds the Appendix of the 35th Cong., 1st Sess.
    heads = []
    for k in range(6):
        n = 101 + k
        heads.append([f"{n}", "APPENDIX TO THE CONGRESSIONAL GLOBE.", "[Feb. 3,", "1858.]",
                      "35th Cong....1st Sess."] if k % 2 == 0 else
                     ["Kansas—Mr. Smith.", "Ho. of Reps.", f"{n}"])
    unit, cites = _cites(_raw("sim_globe_1858_index_0", heads))
    assert cites and all(c.startswith("Cong. Globe App., 35th Cong., 1st Sess.") for c in cites)
    assert all(c.endswith("(1858)") for c in cites)
    # and an item named appendix whose heads are the Globe's own is not the Appendix
    heads = [[f"{633 + k}", "THE CONGRESSIONAL GLOBE.", "Feb. 25,", "1852."] for k in range(5)]
    _, cites = _cites(_raw("sim_globe_1852_appendix", heads, year="1852"))
    assert cites and not any("App." in c for c in cites)


def test_the_session_in_the_head_wins_over_a_misread_year():
    heads = [[f"{1301 + k}", "THE CONGRESSIONAL GLOBE.", "Feb. 27,", "1862.",
              "37th Cong....3d Sess."] for k in range(5)]
    _, cites = _cites(_raw("sim_globe_1863-02-27", heads, year="1863"))
    assert cites and all(c.startswith("Cong. Globe, 37th Cong., 3d Sess.") and c.endswith("(1863)")
                         for c in cites)


def test_appendix_pages_take_the_chamber_of_their_own_head():
    heads = []
    for k in range(6):
        ch = "Senate." if k < 3 else "Ho. of Reps."
        heads.append([f"{201 + k}", "APPENDIX TO THE CONGRESSIONAL GLOBE.", "Mar. 1,", "1858.",
                      "35th Cong....1st Sess.", ch])
    raw = _raw("sim_globe_1858_appendix", heads)
    src = GlobeSource()
    unit = src.parse(raw)
    by_page = {}
    for d, ps in src.split(unit, raw, _cfg()):
        for p in ps:
            by_page.setdefault(p.page_start, set()).add(d.chamber)
    assert by_page["201"] == {"senate"}
    assert by_page["205"] == {"house"}


def test_leaves_before_the_first_date_take_it():
    heads = [["101", "THE CONGRESSIONAL GLOBE."]] + [
        [f"{102 + k}", "THE CONGRESSIONAL GLOBE.", "Dec. 7,", "1857."] for k in range(5)]
    unit, cites = _cites(_raw("sim_globe_1857-12-07", heads, year="1857"))
    assert unit.pages == ("101", "106") and unit.date == date(1857, 12, 7)
    assert any(c.startswith("Cong. Globe, 35th Cong., 1st Sess. 101") for c in cites)


def test_left_out_leaves_are_logged_once(caplog):
    heads = [["THE CONGRESSIONAL GLOBE."]] + [
        [f"{102 + k}", "THE CONGRESSIONAL GLOBE.", "Dec. 7,", "1857."] for k in range(5)]
    raw = _raw("sim_globe_1857-12-07", heads, year="1857")
    src = GlobeSource()
    with caplog.at_level("WARNING"):
        unit = src.parse(raw)
        src.split(unit, raw, _cfg())
    assert sum("left out" in r.message for r in caplog.records) == 1


# ---- sessions read from the pages, not the item's name (second sample check, 2026-12-20) -----
def test_head_session_reads_ocr_forms():
    assert head_session(["35TH Cona.... lst Sess."]) == (35, 1)
    assert head_session(["347TH Cona....lst Sess."]) == (34, 1)   # a stray 7 before TH
    assert head_session(["287TH Cone.....lst Sess."]) == (28, 1)
    assert head_session(["277TH Conc.....2p Sess."]) == (27, 2)
    assert head_session(["Q8rH Cone.....Ist Sess."]) == (28, 1)
    assert head_session(["93p ConGREss, 2D Sassen."]) == (23, 2)
    assert head_session(["3671 Cona....1sT Sess."], years={1860}) == (36, 1)
    assert head_session(["37TH CONG....1st Sess."], years={1860}) is None  # no such session in 1860
    assert head_session(["8re Cong.....lst Sess."], years={1844}) == (28, 1)
    assert head_session(["8re Cong.....lst Sess."]) is None  # 28th or 38th: can't tell
    assert head_session(["367TH Cone."]) is None


def test_head_session_reads_title_pages():
    assert head_session(["SECOND SESSION FORTY-FIRST CONGRESS:"]) == (41, 2)
    assert head_session(["FIRST SESSION FORTIETH CONGRESS."]) == (40, 1)
    assert head_session(["Senate, Second Session Forty-Second Congress,"]) == (42, 2)
    assert head_session(["THIRD SESSION TWENTY-FIFTH CONGRESS"]) == (25, 3)


def _title_leaf():
    return ["CONGRESSIONAL GLOBE AND APPENDIX"]


def test_a_misnamed_index_reel_holding_the_appendix():
    heads, tops, ia = [["INDEX"]], [["TO THE APPENDIX TO THE CONGRESSIONAL GLOBE."]], [""]
    for k in range(8):
        n = 285 + k
        heads.append(["APPENDIX TO THE CONGRESSIONAL GLOBE.", f"{n}", "1858.]"] if k % 2 == 0
                     else [f"{n} APPENDIX TO THE CONGRESSIONAL GLOBE.", "{March 31,"])
        tops.append(["35ru Cona....IsT Sess." if k % 2 else "35TH Cona.... lst Sess.", "Ho. or Reps."])
        ia.append(str(n))
    _, cites = _cites(_raw("sim_globe_1858_index", heads, ia, tops=tops, year="1858", day="1858"))
    assert cites and all(c.startswith("Cong. Globe App., 35th Cong., 1st Sess. 2") and c.endswith("(1858)")
                         for c in cites)


def test_an_issue_with_a_stray_year_in_its_text():
    heads, tops = [], []
    for k in range(5):
        n = 1298 + k
        heads.append([f"{n}", "THE CONGRESSIONAL GLOBE.", "February 26,"] if k % 2 == 0
                     else ["THE CONGRESSIONAL GLOBE.", f"{n}"])
        tops.append(["he Lee ture of Minnesota in favor of the ex-", "el mnlaw of 1862 o the sufferers"])
    _, cites = _cites(_raw("sim_globe_1863-02-27_70", heads, tops=tops, year="1863", day="1863-02-27"))
    assert cites and all(c.startswith("Cong. Globe, 37th Cong., 3d Sess.") and c.endswith("(1863)")
                         for c in cites)


def test_a_reel_dated_by_its_title_page_and_heads():
    heads, tops, ia = [[]], [["CONGRESSIONAL GLOBE AND APPENDIX", "SECOND SESSION FORTY-FIRST CONGRESS:"]], [""]
    for k in range(8):
        n = 1889 + k
        heads.append(["THE CONGRESSIONAL GLOBE.", f"{n}", "March 11,"] if k % 2 else
                     ["THE CONGRESSIONAL GLOBE.", f"{n}", "1870."])
        tops.append([])
        ia.append(str(n))
    unit, cites = _cites(_raw("sim_globe_1870_index_0", heads, ia, tops=tops, year="1870", day="1870"))
    assert (unit.congress, unit.session) == (41, 2)
    assert cites and all(c.startswith("Cong. Globe, 41st Cong., 2d Sess.") and c.endswith("(1870)")
                         for c in cites)


def test_a_reel_across_the_new_year_cites_each_page_by_its_year():
    heads, tops, ia = [[]], [["SECOND SESSION FORTY-SECOND CONGRESS:"]], [""]
    for k in range(6):
        heads.append(["THE CONGRESSIONAL GLOBE.", f"{1 + k}"])
        tops.append(["IN SENATE.", "Monpay, December 4, 1871."] if k == 0 else [])
        ia.append(str(1 + k))
    for k in range(6):
        n = 395 + k
        heads.append(["THE CONGRESSIONAL GLOBE.", f"{n}", "January 5"] if k % 2 else
                     ["THE CONGRESSIONAL GLOBE.", f"{n}", "1872."])
        tops.append([])
        ia.append(str(n))
    raw = _raw("sim_globe_1872_0", heads, ia, tops=tops, year="1872", day="1872")
    _, cites = _cites(raw)
    assert any(c == "Cong. Globe, 42d Cong., 2d Sess. 1 (1871)" or
               c.startswith("Cong. Globe, 42d Cong., 2d Sess. 1 (1871)") for c in cites)
    assert any(c.startswith("Cong. Globe, 42d Cong., 2d Sess. 39") and c.endswith("(1872)") for c in cites)
    assert all("42d Cong., 2d Sess." in c for c in cites)


def test_pages_bound_in_from_another_session_cite_their_own():
    heads, tops = [], []
    for k in range(8):
        n = 17 + k
        if k in (3, 4):
            heads.append([f"{n} APPENDIX TO THE CONGRESSIONAL GLOBE.", "A \\ ug. 1842."])
            tops.append(["277TH Conc.....2p Sess."])
        else:
            heads.append([f"{n} APPENDIX TO THE CONGRESSIONAL GLOBE.", "Dec. 1843."])
            tops.append(["287TH Cone.....lst Sess."])
    _, cites = _cites(_raw("sim_globe_december-1843-june-1844_13_appendix", heads, tops=tops,
                           year="1843", day="1843"))
    assert any(c.startswith("Cong. Globe App., 27th Cong., 2d Sess. 20") and c.endswith("(1842)") for c in cites)
    assert any(c.startswith("Cong. Globe App., 28th Cong., 1st Sess. 17") and c.endswith("(1843)") for c in cites)
    assert not any("Spec. Sess." in c for c in cites)


def test_appendix_chamber_from_the_line_under_the_head():
    heads, tops = [], []
    for k in range(6):
        heads.append([f"{2 + k} APPENDIX TO THE CONGRESSIONAL GLOBE."])
        tops.append(["40mm Con", "wG.... 18ST SESS." if k else "40TH CONG....1ST SESS.",
                     "Ho. or Reps." if k >= 3 else "Senate."])
    raw = _raw("sim_globe_1867_appendix_0", heads, tops=tops, year="1867", day="1867")
    src = GlobeSource()
    unit = src.parse(raw)
    by_page = {}
    for d, ps in src.split(unit, raw, _cfg()):
        for p in ps:
            by_page.setdefault(p.page_start, set()).add(d.chamber)
    assert by_page["2"] == {"senate"} and by_page["7"] == {"house"}


def test_a_session_named_in_the_issue_beats_misread_days():
    # the House's night session of March 3, 1835, printed in the issue of March 7; days misread "8"
    heads = [["PRINTED AND PUBLISHED AT THE CITY OF WASHINGTON"]]
    tops = [["93p ConGREss, 2D Sassen."]]
    for k in range(3):
        n = 330 + k
        heads.append([f"{n}", "THE CONGRESSIONAL GLOBE.", "March 8,"] if k % 2 == 0
                     else [f"{n}]", "THE CONGRESSIONAL GLOBE.", "1835."])
        tops.append([])
    _, cites = _cites(_raw("sim_globe_1835-03-07_2_21", heads, ["", "330", "331", "332"],
                           tops=tops, year="1835", day="1835-03-07"))
    assert cites and all(c.startswith("Cong. Globe, 23d Cong., 2d Sess.") and c.endswith("(1835)")
                         for c in cites)


# ---- third sample check (2026-12-20): App. only from the running title; House cues ------------
def test_appendix_only_from_the_running_title():
    assert head_appendix(["22 APPENDIX TO THE"])
    assert head_appendix(["APPENDIX TO THE CONGRESSIONAL GLOBB."])
    assert not head_appendix(["printers that the appendix was not considered"])
    assert not head_appendix(["[His speech will be found in the Appendix.]"])
    assert not head_appendix(["For Congressional Globe and Appendix. $1,247,449"])


def test_appendix_head_chamber_lines():
    assert head_chamber(["APPENDIX TO THE CONGRESSIONAL GLOBE.",
                         "that the bill which passed in the Senate last session was"]) is None
    assert head_chamber(["Kansas—Mr. Clay. Senate."]) == "senate"
    assert head_chamber(["Maine Boundary Question—Mr. Evans", "H. of Reps."]) == "house"
    assert head_chamber(["Senate and H. of Reps."]) is None


def test_a_debate_with_house_forms_of_address_is_the_house():
    heads, tops = [], []
    for k in range(4):
        n = 1298 + k
        heads.append([f"{n}", "THE CONGRESSIONAL GLOBE.", "February 26,"] if k % 2 == 0
                     else ["THE CONGRESSIONAL GLOBE.", f"{n}"])
        tops.append(["IN SENATE."] if k == 0 else [])
    raw = _raw("sim_globe_1863-02-27_70", heads, tops=tops, year="1863", day="1863-02-27")
    texts = raw.html.decode().split("\f")
    texts[2] = "\n".join(["INTERNAL REVENUE BILL.", ""] +
                         ["Mr. MORRILL. Mr. Chairman, I agree that persons who own vehicles ought to pay.", ""] * 6 +
                         [FILLER] * 20)
    texts[3] = "\n".join(["Mr. STEVENS. Mr. Chairman, the gentleman is right about that.", ""] + [FILLER] * 30)
    raw = RawUnit(raw.ref, raw.summary, "\f".join(texts).encode())
    src = GlobeSource()
    unit = src.parse(raw)
    debates = src.split(unit, raw, _cfg())
    assert debates[0][0].chamber == "senate"
    assert [d.chamber for d, _ in debates if d.heading == "INTERNAL REVENUE BILL."] == ["house"]


# ---- fourth sample check (2026-12-20): split titles, Senate address, laws --------------------
def test_appendix_title_split_or_misread_by_ocr():
    assert head_appendix(["APPEND", "1X TO THE CONGRESSIONAL GLOBE. 25"])
    assert head_appendix(["GLOBE.", "DIX TO THE CONGRESSIONAL", "{December 81,"])
    assert head_appendix(["§ APPRNDIX TO THE CONGRESSIONAL GLOBE."])
    assert head_appendix(["X TO THE CONGRESSIONAL GLOBE. 43", "1899, APPEND!"])
    assert head_appendix(["48", "APPENDIX", "NAL GLOBE."])
    assert not head_appendix(["THE CONGRESSIONAL GLOBE.", "1890", "March 11,"])
    assert not head_appendix(["For Congressional Globe and Appendix. $1,247,449"])


def test_appendix_pages_without_a_readable_title_follow_their_run():
    heads = []
    for k in range(8):
        n = 2 + k
        heads.append([f"{n} APPENDIX TO THE CONGRESSIONAL GLOBE.", "1867.]"] if k % 3 == 0
                     else [f"{n}", "NDIX TO {SSION AL"])
    tops = [["40TH CONG....1ST SESS."]] * 8
    _, cites = _cites(_raw("sim_globe_1867_appendix_0", heads, tops=tops, year="1867", day="1867"))
    assert cites and all(c.startswith("Cong. Globe App., 40th Cong., 1st Sess.") for c in cites)


def _one_page_debate(lines, head_chamber_line):
    heads = [[f"{300 + k} APPENDIX TO THE CONGRESSIONAL GLOBE.", "1860."] for k in range(4)]
    tops = [["36TH CONG....1ST SESS.", head_chamber_line]] * 4
    raw = _raw("sim_globe_1860_50_index_1", heads, tops=tops, year="1860", day="1860")
    texts = raw.html.decode().split("\f")
    texts[2] = "\n".join(tops[2] + ["THE SUBJECT IN DEBATE.", ""] + lines + [FILLER] * 10)
    raw = RawUnit(raw.ref, raw.summary, "\f".join(texts).encode())
    src = GlobeSource()
    unit = src.parse(raw)
    return [d.chamber for d, _ in src.split(unit, raw, _cfg()) if d.heading == "THE SUBJECT IN DEBATE."]


def test_senate_address_beats_a_house_head_line():
    lines = ["Mr. President, I could detain the Senate for hours upon this report.", "",
             "The Senator from Illinois has said that the Senator from Ohio is wrong.", "",
             "Mr. PUGH. I yield to the gentleman for a moment, Mr. Chairman.", ""]
    assert _one_page_debate(lines, "Ho. of Reps.") == ["senate"]


def test_the_laws_have_no_chamber():
    lines = ["Be it enacted by the Senate and House of Representatives of the United States,", "",
             "That the sum of ten thousand dollars be appropriated.", "",
             "Be it enacted by the Senate and House of Representatives of the United States,", "",
             "That the Secretary of War be authorized.", ""]
    assert _one_page_debate(lines, "Ho. of Reps.") == ["unknown"]


# ---- Globe family: pages OCR'd from Congress.gov's session PDFs (imported, not fetched) -------
@pytest.mark.parametrize("name", ["globe-paddle", "globe-dots", "globe-pdftext"])
def test_the_imported_globe_sources_are_registered(name):
    src = get(name)
    assert isinstance(src, GlobeSource) and src.name == name and src.needs_key is False
    assert src.imported is True and get("globe").imported is False
    assert list(src.list_units(None, date(1833, 1, 1), date(1873, 12, 31))) == []
    with pytest.raises(ValueError, match="imported only"):
        src.fetch(None, UnitRef(name, "congress-37-session-3-part-1", "congress-37-session-3-part-1"))


def _imported(heads, **summary):
    raw = _raw("congress-37-session-3-part-1", heads, year="")
    raw.summary.update(summary)
    return RawUnit(UnitRef("globe-paddle", raw.ref.package_id, raw.ref.granule_id), raw.summary, raw.html)


def _imported_cites(raw):
    src = get("globe-paddle")
    unit = src.parse(raw)
    return unit, [p for _, ps in src.split(unit, raw, _cfg()) for p in ps]


def test_the_file_name_session_beats_the_head_votes():
    # heads that would vote for the 37th Cong., 2d Sess. (1862), in a file named 3d Sess.
    heads = [[f"{1301 + k}", "THE CONGRESSIONAL GLOBE.", "Feb. 27,", "1862.",
              "37th Cong....2d Sess."] for k in range(5)]
    _, passages = _imported_cites(_imported(heads, session=[37, 3], date="1862-12-01"))
    assert passages and all(p.citation.startswith("Cong. Globe, 37th Cong., 3d Sess.")
                            for p in passages)


def test_an_appendix_file_cites_the_appendix_without_a_readable_title():
    heads = [[f"{101 + k}", "Kansas—Mr. Smith.", "Ho. of Reps."] for k in range(5)]
    _, passages = _imported_cites(_imported(heads, session=[37, 3], appendix=True,
                                            date="1862-12-01"))
    assert passages and all(p.citation.startswith("Cong. Globe App., 37th Cong., 3d Sess.")
                            for p in passages)
    _, passages = _imported_cites(_imported(heads, session=[37, 3], appendix=False,
                                            date="1862-12-01"))
    assert passages and not any("App." in p.citation for p in passages)


def test_imported_passages_link_to_the_pdf_page():
    heads = [[f"{1301 + k}", "THE CONGRESSIONAL GLOBE.", "Feb. 27,", "1863."] for k in range(5)]
    url = "https://www.congress.gov/congressional-globe/congress-37-session-3-part-1.pdf"
    unit, passages = _imported_cites(_imported(heads, session=[37, 3], pdf_url=url,
                                               date="1862-12-01"))
    assert unit.pdf_url == url and unit.source == "globe-paddle"
    assert passages and all(p.pdf_url.startswith(url + "#page=") for p in passages)
    first = passages[0]
    assert first.pdf_url == f"{url}#page=1"


def test_a_globe_page_whose_head_lost_its_number_before_the_numbered_ones_gets_one():
    # leaf 0 a title page (no head), leaf 1 a Globe page whose number OCR lost, then 2, 3, 4...
    heads = [[], ["THE CONGRESSIONAL GLOBE."]] + [[f"{k}", "THE CONGRESSIONAL GLOBE."] for k in range(2, 8)]
    assert page_numbers([""] * 8, heads, lost_heads=True) == [None, 1, 2, 3, 4, 5, 6, 7]
    assert page_numbers([""] * 8, heads)[:2] == [None, None]  # an IA issue's masthead leaf: as before


def test_an_imported_file_not_named_appendix_still_reads_the_appendix_from_its_heads():
    heads = [[f"{101 + k}", "APPENDIX TO THE CONGRESSIONAL GLOBE."] for k in range(5)]
    _, passages = _imported_cites(_imported(heads, session=[37, 3], appendix=False,
                                            date="1862-12-01"))
    assert passages and all(p.citation.startswith("Cong. Globe App., 37th Cong., 3d Sess.")
                            for p in passages)


# ---- dates of an imported session PDF: heads in order, a stray body date never runs on ----------
def _dated(pages, *, session=(40, 2), first=1357, appendix=False):
    """[(head lines besides the number, body)] as an imported unit; its pages' dates."""
    info = [{"leaf": i, "ia": "", "head": [str(first + i), *head]} for i, (head, _) in enumerate(pages)]
    summary = {"identifier": "congress-40-session-2-part-2", "title": "t", "date": "1867-12-02",
               "year": "1867", "volume": "", "session": list(session), "appendix": appendix,
               "pdf_url": "https://x.gov/a.pdf", "pages": info}
    raw = RawUnit(UnitRef("globe-paddle", summary["identifier"], summary["identifier"]), summary,
                  "\f".join(b for _, b in pages).encode())
    src = GlobeSource("globe-paddle", imported=True)
    return src, raw, [p["date"].isoformat()[5:] for p in src._pages(raw, front=True)]


G = "THE CONGRESSIONAL GLOBE."
PROSE = "Mr. INGERSOLL. By the act of September 10, 1867, the officer was paid, and that is all there is to say on it."


def test_a_date_in_the_text_does_not_run_on_over_the_heads():
    *_, dates = _dated([([G, "February 6,"], "x"), (["1868.", G], PROSE), ([G, "February", "22,"], "x"),
                        (["1868.", G], "x"), ([G, "February 22,"], "x"), ([G, "February 24,"], "x")])
    assert dates == ["02-06", "02-06", "02-22", "02-22", "02-22", "02-24"]


def test_one_misread_head_loses_to_its_neighbours():
    *_, dates = _dated([([G, "February 6,"], "x"), ([G, "June 7,"], "x"), ([G, "February 8,"], "x"),
                        ([G, "February 10,"], "x"), ([G, "January 11,"], "x"), ([G, "February 12,"], "x")])
    assert dates == ["02-06", "02-06", "02-08", "02-10", "02-10", "02-12"]


def test_day_lines_in_the_text_date_what_follows_them():
    src, raw, dates = _dated([
        ([G], "IN SENATE.\n\nMONDAY, February 24, 1868.\n\nMr. A. One.\n\nOTHER BUSINESS HERE.\n\nMr. A. Two.\n\n"
              "TUESDAY, February 25, 1868.\n\nPrayer.\n\n"
              "NAVY PENSIONS.\n\nMr. B. " + "Two words here. " * 20),
        ([G], "WOOL TAXES.\n\nMr. C. " + "Three words here. " * 20),
        ([G], "MONDAY, February 26, 1868.\n\nMr. D. That line's weekday is wrong. " + "Four words. " * 20)])
    assert dates == ["02-24", "02-25", "02-25"]
    split = src.split(src.parse(raw), raw, Config(sqlite3.connect(":memory:")))
    day = {d.heading: d.date.isoformat()[5:] for d, _ in split}
    assert day["OTHER BUSINESS HERE."] == "02-24"
    assert day["NAVY PENSIONS."] == "02-25" and day["WOOL TAXES."] == "02-25"


def test_appendix_pages_keep_their_own_dates_in_any_order():
    *_, dates = _dated([(["APPENDIX TO THE CONGRESSIONAL GLOBE.", d], "x") for d in
                        ("March 4,", "February 1,", "Dec. 1867.", "June 2,")], first=1, appendix=True)
    assert dates == ["03-04", "02-01", "12-02", "06-02"]


def test_a_stretch_printed_out_of_order_keeps_its_own_dates():
    # 40th Cong., 1st Sess.: the Senate's April sittings come after the House's November
    days = ["March 20,", "March 21,", "November 25,", "November 26,", "November 30,", "November 30,", "November 30,",
            "April 2,", "April 2,", "April 3,", "April 3,"]
    *_, dates = _dated([([G, d], "x") for d in days] + [([G], "x")], session=(40, 1))
    assert dates == ["03-20", "03-21", "11-25", "11-26", "11-30", "11-30", "11-30",
                     "04-02", "04-02", "04-03", "04-03", "04-03"]
