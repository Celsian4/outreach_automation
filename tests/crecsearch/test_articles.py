from __future__ import annotations

import copy
import json
import re
import sqlite3
import threading
from datetime import date
from pathlib import Path

import pytest

from crecsearch.config import Config
from crecsearch.govinfo import GovInfo, Response
from crecsearch.index import Index
from crecsearch.indexer import run
from crecsearch.sources import (DAILY_FROM, DIGITAL_BOUND_FROM, DEFAULT_REGISTRY, RawUnit, Registry,
                                UnitRef, get)
from crecsearch.sources.govinfo_articles import ArticleSource
from tests.crecsearch.fakes import FakeClock, FakeEmbedder, FakeTransport, ok, page

FIX = Path(__file__).parent / "fixtures"
CREC_PKG, CREC_G = "CREC-2025-09-10", "CREC-2025-09-10-pt1-PgS6512-3"
CRECB_PKG, CRECB_G = "CRECB-2005-pt3", "CRECB-2005-pt3-Pg2899-7"


def load(era: str, name: str):
    return json.loads((FIX / era / name).read_text())


def crec() -> tuple[UnitRef, dict, bytes]:
    return (UnitRef("CREC", CREC_PKG, CREC_G), load("CREC-2025", f"{CREC_G}.summary.json"),
            (FIX / "CREC-2025" / f"{CREC_G}.htm").read_bytes())


def crecb() -> tuple[UnitRef, dict, bytes]:
    return (UnitRef("CRECB-digital", CRECB_PKG, CRECB_G),
            load("CRECB-2005", f"{CRECB_G}.summary.json"),
            (FIX / "CRECB-2005" / f"{CRECB_G}.htm").read_bytes())


def no_header(html: bytes) -> bytes:
    """The body with its `[Congressional Record ...]` header block removed."""
    text = html.decode()
    head, rest = text.split("<pre>\n", 1)
    return (head + "<pre>\n" + rest.split("\n\n", 1)[1]).encode()


def cfg(**settings) -> Config:
    c = Config(sqlite3.connect(":memory:"))
    for k, v in settings.items():
        c.set(k, v)
    return c


def words(text: str) -> int:
    return len(text.split())


# ---- registry ------------------------------------------------------------------------------
def test_sources_registered_with_years():
    assert (DIGITAL_BOUND_FROM, DAILY_FROM) == (2000, 2018)
    assert get("CREC").years == (DAILY_FROM, None)
    assert get("CRECB-digital").years == (DIGITAL_BOUND_FROM, DAILY_FROM - 1)
    assert {"CREC", "CRECB-digital"} <= set(DEFAULT_REGISTRY.available())


# ---- parse ---------------------------------------------------------------------------------
def test_crec_fixture_parses_to_one_debate_with_citation():
    ref, s, html = crec()
    src = get("CREC")
    unit = src.parse(RawUnit(ref, s, html))
    assert unit.unit_id == ref.granule_id == CREC_G
    assert (unit.source, unit.package_id, unit.edition, unit.scanned) == ("CREC", CREC_PKG, "daily", False)
    assert (unit.date, unit.volume, unit.congress, unit.session) == (date(2025, 9, 10), 171, 119, 1)
    assert (unit.chamber, unit.title, unit.pages) == ("senate", "LEGISLATIVE SESSION", ("S6512", "S6532"))
    assert unit.pdf_url == f"https://www.govinfo.gov/content/pkg/{CREC_PKG}/pdf/{CREC_G}.pdf"
    assert unit.details_url == f"https://www.govinfo.gov/app/details/{CREC_PKG}/{CREC_G}"
    out = src.split(unit, RawUnit(ref, s, html), cfg())
    assert len(out) == 1
    debate, passages = out[0]
    assert (debate.debate_id, debate.unit_id, debate.heading) == (CREC_G, CREC_G, "LEGISLATIVE SESSION")
    assert (debate.date, debate.chamber, debate.ordinal, debate.source) == (unit.date, "senate", 0, "CREC")
    assert "/" not in debate.debate_id
    assert len(passages) > 10
    assert [p.ordinal for p in passages] == list(range(len(passages)))
    assert len({p.passage_id for p in passages}) == len(passages)
    assert all(p.debate_id == CREC_G and "/" not in p.passage_id for p in passages)
    first, last = passages[0], passages[-1]
    assert first.page_start == "S6512" and last.page_end == "S6532"
    assert re.fullmatch(r"171 Cong\. Rec\. S6512(-S651[23])? \(daily ed\. Sept\. 10, 2025\)",
                        first.citation)
    assert last.citation.endswith("S6532 (daily ed. Sept. 10, 2025)")
    assert all(p.pdf_url == unit.pdf_url and p.scanned is False for p in passages)
    assert all(words(p.text) <= 400 for p in passages)
    assert first.text.startswith("LEGISLATIVE SESSION")


def test_crecb_fixture_is_bound_with_debate_date():
    ref, s, html = crecb()
    src = get("CRECB-digital")
    unit = src.parse(RawUnit(ref, s, html))
    assert (unit.source, unit.edition, unit.date, unit.volume) == (
        "CRECB-digital", "bound", date(2005, 2, 28), 151)
    assert (unit.congress, unit.session, unit.chamber, unit.pages) == (109, 1, "senate", ("2899", "2965"))
    assert unit.title == "BANKRUPTCY ABUSE PREVENTION AND CONSUMER PROTECTION ACT OF 2005"
    [(debate, passages)] = src.split(unit, RawUnit(ref, s, html), cfg())
    assert debate.heading == unit.title
    assert re.fullmatch(r"151 Cong\. Rec\. 2899(-2900)? \(2005\)", passages[0].citation)
    assert re.fullmatch(r"151 Cong\. Rec\. (\d+-)?2965 \(2005\)", passages[-1].citation)
    starts = [int(p.page_start) for p in passages]
    assert starts == sorted(starts)


def test_package_fields_win_over_header_and_date():
    ref, s, html = crec()
    s["_package"] = {"volume": "171", "congress": "119", "session": "2"}
    unit = get("CREC").parse(RawUnit(ref, s, html))
    assert (unit.volume, unit.congress, unit.session) == (171, 119, 2)


def test_unit_id_must_match_granule_id():
    _, s, html = crec()
    with pytest.raises(ValueError):
        get("CREC").parse(RawUnit(UnitRef("CREC", CREC_PKG, "CREC-2025-09-10-pt1-PgS6512-4"), s, html))


def test_ids_with_slash_refused():
    _, s, html = crec()
    s["granuleId"] = "CREC-2025-09-10/x"
    with pytest.raises(ValueError):
        get("CREC").parse(RawUnit(UnitRef("CREC", CREC_PKG, "CREC-2025-09-10/x"), s, html))


def test_missing_page_range_falls_back_to_granule_id():   # Review Focus 2
    ref, s, html = crec()
    s.pop("pages", None)
    html = no_header(html)
    src = get("CREC")
    unit = src.parse(RawUnit(ref, s, html))
    assert unit.pages == ("S6512", "S6512")
    assert unit.volume == 171  # from the <title> when the header is gone
    [(_, passages)] = src.split(unit, RawUnit(ref, s, html), cfg())
    assert passages[0].page_start == "S6512"
    assert passages[0].citation.startswith("171 Cong. Rec. S6512")
    assert passages[-1].page_end == "S6532"


@pytest.mark.parametrize("value, pages", [
    ("S7609-S7610", ("S7609", "S7610")), ("S7609", ("S7609", "S7609")),
    ("S7609-10", ("S7609", "S7610")), ("S7609 - S7610", ("S7609", "S7610")),
    ("nonsense", ("S6512", "S6532"))])
def test_summary_page_range_forms(value, pages):
    ref, s, html = crec()
    s["pages"] = value
    assert get("CREC").parse(RawUnit(ref, s, html)).pages == pages


def test_untitled_and_no_members_still_index():
    ref, s, html = crec()
    for key in ("members", "committees", "references", "granuleClass"):
        s.pop(key)
    s["title"] = "Untitled"
    src = get("CREC")
    unit = src.parse(RawUnit(ref, s, html))
    assert (unit.title, unit.chamber) == ("Untitled", "senate")
    [(debate, passages)] = src.split(unit, RawUnit(ref, s, html), cfg())
    assert debate.heading == "Untitled" and passages
    s.pop("title")
    assert src.parse(RawUnit(ref, s, no_header(html))).title == "Untitled"
    assert src.parse(RawUnit(ref, s, no_header(html))).chamber == "senate"  # from the PgS id


def test_title_whitespace_and_control_characters_cleaned():
    ref, s, html = crec()
    s["title"] = "  LEGISLATIVE\x00 \n SESSION\x07 "
    assert get("CREC").parse(RawUnit(ref, s, html)).title == "LEGISLATIVE SESSION"


def test_pt2_granule_parses():
    _, s, html = crec()
    g = "CREC-2025-09-10-pt2-PgS6600-2"
    s.update(granuleId=g, title="MORE BUSINESS")
    s.pop("pages", None)
    unit = get("CREC").parse(RawUnit(UnitRef("CREC", CREC_PKG, g), s, no_header(html)))
    assert unit.pages == ("S6600", "S6600") and unit.unit_id == g


def test_daily_digest_skipped_when_section_off():
    ref, s, html = crec()
    s["granuleClass"] = "DAILYDIGEST"
    src = get("CREC")
    unit = src.parse(RawUnit(ref, s, html))
    assert unit.chamber == "digest"
    assert src.split(unit, RawUnit(ref, s, html), cfg()) == []
    assert len(src.split(unit, RawUnit(ref, s, html), cfg(sections="house,senate,extensions,digest"))) == 1


def test_house_and_extensions_classes():
    ref, s, html = crec()
    for cls, chamber in (("HOUSE", "house"), ("EXTENSIONS", "extensions")):
        s["granuleClass"] = cls
        assert get("CREC").parse(RawUnit(ref, s, html)).chamber == chamber


def test_missing_date_and_volume():
    ref, s, html = crec()
    for key in ("dateIssued", "granuleDate"):
        s.pop(key)
    assert get("CREC").parse(RawUnit(ref, s, html)).date == date(2025, 9, 10)  # from the package id
    bare = b"<html><body><pre>\n  Text.\n</pre></body></html>"
    with pytest.raises(ValueError, match="volume"):
        get("CREC").parse(RawUnit(ref, s, bare))


def test_text_with_control_characters_is_cleaned():
    ref, s, html = crec()
    html = html.replace(b"Donald Trump", b"Donald\x07 Trump\x00")
    src = get("CREC")
    unit = src.parse(RawUnit(ref, s, html))
    [(_, passages)] = src.split(unit, RawUnit(ref, s, html), cfg())
    assert not any(re.search(r"[\x00-\x08\x0b-\x1f]", p.text) for p in passages)


# ---- list and fetch ------------------------------------------------------------------------
def _granule(gid: str, cls: str) -> dict:
    return {"granuleId": gid, "granuleClass": cls, "title": "T", "dateIssued": "2025-09-10"}


def _client(routes: dict) -> tuple[GovInfo, FakeTransport]:
    t = FakeTransport(routes)
    clock = FakeClock()
    return GovInfo("k", transport=t, clock=clock, sleep=clock.sleep), t


def test_list_units_skips_front_matter_issue_and_other_collections():
    routes = {
        "/published/2025-09-01/2025-09-30": page([CREC_PKG, "GPO-CREC-2025-x"]),
        f"/packages/{CREC_PKG}/granules": ok({"granules": [
            _granule(f"{CREC_PKG}-pt1-PgH-FrontMatter", "HOUSE"), _granule(CREC_G, "SENATE"),
            _granule(f"{CREC_PKG}-pt1-PgD904", "DAILYDIGEST"),
            _granule(f"{CREC_PKG}-pt2-PgS6600", "SENATE")], "nextPage": None}),
    }
    client, t = _client(routes)
    refs = list(get("CREC").list_units(client, date(2025, 9, 1), date(2025, 9, 30)))
    assert [r.granule_id for r in refs] == [CREC_G, f"{CREC_PKG}-pt1-PgD904", f"{CREC_PKG}-pt2-PgS6600"]
    assert all(r.source == "CREC" and r.package_id == CREC_PKG for r in refs)
    assert t.calls[0][1]["collection"] == "CREC"
    routes = {
        "/published/2005-01-01/2005-12-31": page([CRECB_PKG, "GPO-CRECB-2005-pt1-v151-1"]),
        f"/packages/{CRECB_PKG}/granules": ok({"granules": [
            _granule(f"{CRECB_PKG}-issue-2005-02-28", "ISSUE"), _granule(CRECB_G, "SENATE")],
            "nextPage": None}),
    }
    client, t = _client(routes)
    refs = list(get("CRECB-digital").list_units(client, date(2005, 1, 1), date(2005, 12, 31)))
    assert [r.granule_id for r in refs] == [CRECB_G]
    assert t.calls[0][1]["collection"] == "CRECB"


def _crec_routes(extra: dict | None = None) -> dict:
    ref, s, html = crec()
    base = f"/packages/{CREC_PKG}/granules/{CREC_G}"
    routes = {
        f"{base}/summary": ok(s),
        f"{base}/htm": Response(200, {}, html),
        f"/packages/{CREC_PKG}/summary": ok(load("CREC-2025", "package-summary.json")),
    }
    routes.update(extra or {})
    return routes


def test_fetch_reads_summary_body_and_package_fields_once_per_package():
    ref, s, html = crec()
    g2 = f"{CREC_PKG}-pt1-PgS6512-4"
    s2 = dict(s, granuleId=g2)
    s2["download"] = dict(s["download"],
                          htmLink=f"https://api.govinfo.gov/packages/{CREC_PKG}/granules/{g2}/html")
    client, t = _client(_crec_routes({
        f"/packages/{CREC_PKG}/granules/{g2}/summary": ok(s2),
        f"/packages/{CREC_PKG}/granules/{g2}/html": Response(200, {}, b"<pre>x</pre>")}))
    src = ArticleSource("CREC", "CREC", "daily", (2018, None))
    raw = src.fetch(client, ref)
    assert raw.ref == ref and raw.html == html
    assert raw.summary["_package"] == {"volume": "171", "congress": "119", "session": "1"}
    assert raw.summary["title"] == "LEGISLATIVE SESSION"
    raw2 = src.fetch(client, UnitRef("CREC", CREC_PKG, g2))
    assert raw2.html == b"<pre>x</pre>"  # htmLink preferred over txtLink
    paths = [c[0] for c in t.calls]
    assert paths.count(f"https://api.govinfo.gov/packages/{CREC_PKG}/summary") == 1
    assert all("api_key" not in c[1] for c in t.calls)


def test_fetch_without_text_link_fails():
    ref, s, _ = crec()
    s["download"] = {"pdfLink": s["download"]["pdfLink"]}
    client, _ = _client(_crec_routes({f"/packages/{CREC_PKG}/granules/{CREC_G}/summary": ok(s)}))
    with pytest.raises(ValueError, match="text link"):
        ArticleSource("CREC", "CREC", "daily", (2018, None)).fetch(client, ref)


# ---- through the indexer -------------------------------------------------------------------
def test_indexer_runs_crec_fixture_end_to_end(tmp_path):
    ref, s, html = crec()
    digest = f"{CREC_PKG}-pt1-PgD904"
    sd = dict(copy.deepcopy(s), granuleId=digest, granuleClass="DAILYDIGEST", title="Daily Digest")
    sd["download"]["txtLink"] = f"https://api.govinfo.gov/packages/{CREC_PKG}/granules/{digest}/htm"
    untitled = f"{CREC_PKG}-pt2-PgS6600"
    su = dict(copy.deepcopy(s), granuleId=untitled, title="Untitled")
    su.pop("members")
    su["download"]["txtLink"] = f"https://api.govinfo.gov/packages/{CREC_PKG}/granules/{untitled}/htm"
    routes = _crec_routes({
        "/published/2025-09-01/2025-09-30": page([CREC_PKG]),
        f"/packages/{CREC_PKG}/granules": ok({"granules": [
            _granule(f"{CREC_PKG}-pt1-PgH-FrontMatter", "HOUSE"), _granule(CREC_G, "SENATE"),
            _granule(digest, "DAILYDIGEST"), _granule(untitled, "SENATE")], "nextPage": None}),
        f"/packages/{CREC_PKG}/granules/{digest}/summary": ok(sd),
        f"/packages/{CREC_PKG}/granules/{digest}/htm": Response(200, {}, html),
        f"/packages/{CREC_PKG}/granules/{untitled}/summary": ok(su),
        f"/packages/{CREC_PKG}/granules/{untitled}/htm": Response(200, {}, no_header(html)),
    })
    client, _ = _client(routes)
    reg = Registry()
    reg.register(get("CREC"))
    status = run(tmp_path, client, FakeEmbedder(8), sources=["CREC"], start=date(2025, 9, 1),
                 end=date(2025, 9, 30), stop=threading.Event(), registry=reg)
    assert status.state == "done", status
    with Index(tmp_path) as ix:
        debate, unit, passages = ix.debate(CREC_G)
        assert unit.volume == 171 and debate.heading == "LEGISLATIVE SESSION"
        assert passages[0].citation.startswith("171 Cong. Rec. S6512")
        assert passages[-1].page_end == "S6532"
        debate, unit, passages = ix.debate(untitled)
        assert debate.heading == "Untitled" and passages[0].citation.startswith("171 Cong. Rec. S6600")
        assert ix.has_unit("CREC", digest)  # stored, with no passages (Daily Digest is off)
        assert ix.passage_rowids(digest) == []
        assert not ix.has_unit("CREC", f"{CREC_PKG}-pt1-PgH-FrontMatter")


def test_indexer_runs_crecb_fixture(tmp_path):
    ref, s, html = crecb()
    base = f"/packages/{CRECB_PKG}/granules/{CRECB_G}"
    routes = {
        "/published/2005-01-01/2005-12-31": page([CRECB_PKG]),
        f"/packages/{CRECB_PKG}/granules": ok({"granules": [
            _granule(f"{CRECB_PKG}-issue-2005-02-28", "ISSUE"), _granule(CRECB_G, "SENATE")],
            "nextPage": None}),
        f"{base}/summary": ok(s),
        f"{base}/htm": Response(200, {}, html),
        f"/packages/{CRECB_PKG}/summary": ok(load("CRECB-2005", "package-summary.json")),
    }
    client, _ = _client(routes)
    reg = Registry()
    reg.register(get("CRECB-digital"))
    status = run(tmp_path, client, FakeEmbedder(8), sources=["CRECB-digital"], start=date(2005, 1, 1),
                 end=date(2005, 12, 31), stop=threading.Event(), registry=reg)
    assert status.state == "done", status
    with Index(tmp_path) as ix:
        debate, unit, passages = ix.debate(CRECB_G)
        assert (unit.volume, unit.congress, unit.edition) == (151, 109, "bound")
        assert passages[0].citation.startswith("151 Cong. Rec. 2899")
        assert passages[-1].citation.endswith(" (2005)")


# ---- bound citation year (the volume's) ------------------------------------------------------
def _late(gid_year: int, *, granule_date: str | None, issued: str, header_year: int = 2005,
          legislative_day: str | None = None):
    """The CRECB fixture moved to a late part: package CRECB-{gid_year}-pt20, printed in Jan 2006."""
    ref, s, html = crecb()
    pkg = f"CRECB-{gid_year}-pt20"
    gid = f"{pkg}-Pg28001-3"
    s.update(granuleId=gid, packageId=pkg, dateIssued=issued)
    for key, value in (("granuleDate", granule_date), ("legislativeDay", legislative_day)):
        if value is None:
            s.pop(key, None)
        else:
            s[key] = value
    html = html.replace(b"Volume 151 (2005), Part 3", f"Volume 151 ({header_year}), Part 20".encode())
    return RawUnit(UnitRef("CRECB-digital", pkg, gid), s, html)


def test_late_december_bound_debate_cites_the_volume_year():
    raw = _late(2005, granule_date="2005-12-21", issued="2006-01-03")
    src = get("CRECB-digital")
    unit = src.parse(raw)
    assert (unit.date, unit.year) == (date(2005, 12, 21), 2005)
    [(_, passages)] = src.split(unit, raw, cfg())
    assert all(p.citation.endswith(" (2005)") for p in passages)


def test_bound_debate_after_new_year_in_old_volume_cites_the_volume_year():
    raw = _late(2005, granule_date="2006-01-02", issued="2006-01-03")
    unit = get("CRECB-digital").parse(raw)
    assert (unit.date, unit.year) == (date(2006, 1, 2), 2005)
    [(_, passages)] = get("CRECB-digital").split(unit, raw, cfg())
    assert passages[0].citation.endswith(" (2005)")


def test_bound_date_never_taken_from_a_publication_date_in_another_year():
    raw = _late(2005, granule_date=None, issued="2006-01-03")
    with pytest.raises(ValueError, match="date"):
        get("CRECB-digital").parse(raw)
    raw = _late(2005, granule_date=None, legislative_day="2005-12-21", issued="2006-01-03")
    assert get("CRECB-digital").parse(raw).date == date(2005, 12, 21)
    raw = _late(2005, granule_date=None, issued="2005-12-30")  # in the volume's year: usable
    unit = get("CRECB-digital").parse(raw)
    assert (unit.date, unit.year) == (date(2005, 12, 30), 2005)


def test_bound_volume_year_cross_checked_with_the_header():
    with pytest.raises(ValueError, match="year"):
        get("CRECB-digital").parse(_late(2005, granule_date="2005-12-21", issued="2006-01-03",
                                         header_year=2006))
    ref, s, html = crecb()  # no year in the package id: the header's
    raw = _late(2005, granule_date="2005-12-21", issued="2006-01-03")
    s.update(granuleId="CRECB-X-Pg1-1", packageId="CRECB-X")
    unit = get("CRECB-digital").parse(RawUnit(UnitRef("CRECB-digital", "CRECB-X", "CRECB-X-Pg1-1"),
                                              s, raw.html))
    assert unit.year == 2005
    unit = get("CRECB-digital").parse(RawUnit(UnitRef("CRECB-digital", "CRECB-X", "CRECB-X-Pg1-1"),
                                              s, no_header(raw.html).replace(b"(2005)", b"")))
    assert unit.year == 2005  # neither: the debate date's year (granuleDate), never dateIssued's


def test_bound_debate_dated_outside_its_volume_is_refused():
    with pytest.raises(ValueError, match="outside volume year"):
        get("CRECB-digital").parse(_late(2005, granule_date="2007-03-01", issued="2006-01-03"))
