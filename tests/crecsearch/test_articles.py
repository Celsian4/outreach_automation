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
    # the daily edition from its first year on govinfo, the born-digital bound edition from
    # Ruling H's split year, both to the present (the bound edition is preferred where it exists)
    assert (DIGITAL_BOUND_FROM, DAILY_FROM) == (2000, 1994)
    assert get("CREC").years == (DAILY_FROM, None)
    assert get("CRECB-digital").years == (DIGITAL_BOUND_FROM, None)
    assert (get("CREC").edition, get("CRECB-digital").edition) == ("daily", "bound")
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
    routes = {  # a bound listing runs to today (late parts), and keeps the volume's parts
        f"/published/2005-01-01/{TODAY}": page([CRECB_PKG, "GPO-CRECB-2005-pt1-v151-1",
                                                "CRECB-2006-pt1"]),
        f"/packages/{CRECB_PKG}/granules": ok({"granules": [
            _granule(f"{CRECB_PKG}-issue-2005-02-28", "ISSUE"), _granule(CRECB_G, "SENATE")],
            "nextPage": None}),
    }
    client, t = _client(routes)
    refs = list(_sources().get("CRECB-digital").list_units(client, date(2005, 1, 1), date(2005, 12, 31)))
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
        f"/published/2005-01-01/{TODAY}": page([CRECB_PKG]),
        f"/packages/{CRECB_PKG}/granules": ok({"granules": [
            _granule(f"{CRECB_PKG}-issue-2005-02-28", "ISSUE"), _granule(CRECB_G, "SENATE")],
            "nextPage": None}),
        f"{base}/summary": ok(s),
        f"{base}/htm": Response(200, {}, html),
        f"/packages/{CRECB_PKG}/summary": ok(load("CRECB-2005", "package-summary.json")),
    }
    client, _ = _client(routes)
    status = run(tmp_path, client, FakeEmbedder(8), sources=["CRECB-digital"], start=date(2005, 1, 1),
                 end=date(2005, 12, 31), stop=threading.Event(), registry=_sources())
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
    with pytest.raises(ValueError, match="no debate date"):  # a legislative day is no calendar date
        get("CRECB-digital").parse(raw)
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


# ---- bound edition first: late parts, coverage, the swap ------------------------------------
TODAY = date(2026, 12, 15)


def _sources() -> Registry:
    """Fresh CREC and CRECB-digital sources (no package cache shared), today fixed."""
    reg = Registry()
    reg.register(ArticleSource("CREC", "CREC", "daily", (DAILY_FROM, None), today=lambda: TODAY))
    reg.register(ArticleSource("CRECB-digital", "CRECB", "bound", (DIGITAL_BOUND_FROM, None),
                               today=lambda: TODAY))
    return reg


def _htm(header: str, title: str, text: str) -> bytes:
    return (f"<html><head><title>{title}</title></head><body><pre>\n{header}\n\n\n"
            f"                         {title}\n\n  {text}\n</pre></body></html>").encode()


class World:
    """A synthetic govinfo with daily issues and bound parts, served through FakeTransport."""

    def __init__(self) -> None:
        self.routes: dict = {}
        self.daily: dict[int, list[str]] = {}
        self.bound: list[tuple[str, date]] = []  # (package, dateIssued)

    def _article(self, pkg: str, gid: str, cls: str, summary: dict, html: bytes) -> dict:
        url = f"https://api.govinfo.gov/packages/{pkg}/granules/{gid}/htm"
        self.routes[f"/packages/{pkg}/granules/{gid}/summary"] = ok(
            dict(summary, granuleId=gid, packageId=pkg, granuleClass=cls,
                 download={"htmLink": url}))
        self.routes[f"/packages/{pkg}/granules/{gid}/htm"] = Response(200, {}, html)
        return {"granuleId": gid, "granuleClass": cls}

    def daily_issue(self, day: date) -> str:
        pkg, vol = f"CREC-{day.isoformat()}", day.year - 1854
        gid = f"{pkg}-pt1-PgS{day.timetuple().tm_yday}"
        self.daily.setdefault(day.year, []).append(pkg)
        header = (f"[Congressional Record Volume {vol}, Number 1 ({day:%A, %B} {day.day}, {day.year})]"
                  f"\n[Senate]\n[Page S{day.timetuple().tm_yday}]\n[From the U.S. Government "
                  f"Publishing Office, www.gpo.gov]")
        g = self._article(pkg, gid, "SENATE",
                          {"title": f"DAILY {day}", "dateIssued": day.isoformat()},
                          _htm(header, f"DAILY {day}", f"Mr. SMITH. Daily words of {day}."))
        self.routes[f"/packages/{pkg}/granules"] = ok({"granules": [g], "nextPage": None})
        self.routes[f"/packages/{pkg}/summary"] = ok({"volume": str(vol)})
        return gid

    def bound_part(self, vol_year: int, part: int, days: list[date], issued: date | None = None) -> list[str]:
        """Part `part` of the volume for `vol_year`: one ISSUE granule and one article per day."""
        pkg, vol = f"CRECB-{vol_year}-pt{part}", vol_year - 1854
        granules, gids = [], []
        for i, day in enumerate(days):
            granules.append({"granuleId": f"{pkg}-issue-{day.isoformat()}", "granuleClass": "ISSUE",
                             "dateIssued": day.isoformat()})
            page_no = 1000 * part + i
            gid = f"{pkg}-Pg{page_no}-1"
            header = (f"[Congressional Record (Bound Edition), Volume {vol} ({vol_year}), Part {part}]"
                      f"\n[Senate]\n[Page {page_no}]\n[From the U.S. Government Publishing Office, "
                      f"www.gpo.gov]")
            granules.append(self._article(
                pkg, gid, "SENATE", {"title": f"BOUND {day}", "granuleDate": day.isoformat(),
                                     "dateIssued": (issued or days[-1]).isoformat()},
                _htm(header, f"BOUND {day}", f"Mr. SMITH. Bound words of {day}.")))
            gids.append(gid)
        self.routes[f"/packages/{pkg}/granules"] = ok({"granules": granules, "nextPage": None})
        self.routes[f"/packages/{pkg}/summary"] = ok({"volume": str(vol)})
        self.bound.append((pkg, issued or days[-1]))
        return gids

    def transport(self, years) -> FakeTransport:
        routes = dict(self.routes)
        for y in years:
            routes[f"/published/{y}-01-01/{y}-12-31?collection=CREC"] = page(self.daily.get(y, []))
            routes[f"/published/{y}-01-01/{TODAY}?collection=CREC"] = page(self.daily.get(y, []))
            routes[f"/published/{y}-01-01/{TODAY}?collection=CRECB"] = page(
                [p for p, d in self.bound if d >= date(y, 1, 1)])
        return FakeTransport(routes)


def _index(home, world: World, years, *, sources=("CREC", "CRECB-digital"), keep: str | None = None,
           transport: FakeTransport | None = None, stop: threading.Event | None = None):
    if keep is not None:
        with Index(home) as ix:
            ix.config.set("keep_daily_where_bound", keep)
    t = transport or world.transport(range(min(years), max(years) + 1))
    clock = FakeClock()
    client = GovInfo("k", transport=t, clock=clock, sleep=clock.sleep)
    status = run(home, client, FakeEmbedder(8), sources=list(sources), start=date(min(years), 1, 1),
                 end=date(max(years), 12, 31), stop=stop or threading.Event(), registry=_sources())
    return status, t


def _days(home, edition: str) -> set[date]:
    """The days of the index's units of `edition`."""
    with Index(home, readonly=True) as ix:
        rows = ix.conn.execute("SELECT DISTINCT date FROM units WHERE edition=?", (edition,)).fetchall()
    return {date.fromisoformat(r[0]) for r in rows}


def _editions(home) -> dict[int, set[str]]:
    with Index(home, readonly=True) as ix:
        rows = ix.conn.execute("SELECT DISTINCT year, edition FROM passages").fetchall()
    out: dict[int, set[str]] = {}
    for year, edition in rows:
        out.setdefault(year, set()).add(edition)
    return out


def _daily_progress(home, year: int) -> int:
    with sqlite3.connect(home / "progress.db") as c:
        return c.execute("SELECT count(*) FROM units WHERE source='CREC' AND year=?", (year,)).fetchone()[0]


def test_late_bound_part_is_listed_under_its_volume_year():
    w = World()
    late = w.bound_part(2020, 30, [date(2020, 12, 21), date(2021, 1, 2)], issued=date(2021, 1, 2))
    old = w.bound_part(2019, 5, [date(2019, 6, 3)], issued=date(2023, 5, 1))  # published years later
    new = w.bound_part(2021, 1, [date(2021, 3, 1)])
    client, _ = _client(w.transport(range(2019, 2022)).routes)
    src = _sources().get("CRECB-digital")

    def listed(year):
        return [r.granule_id for r in src.list_units(client, date(year, 1, 1), date(year, 12, 31))]
    assert listed(2020) == late
    assert listed(2019) == old
    assert listed(2021) == new


def test_late_bound_part_indexed_and_cited_under_its_volume_year(tmp_path):
    w = World()
    late = w.bound_part(2020, 30, [date(2020, 12, 21), date(2021, 1, 2)], issued=date(2021, 1, 2))
    w.bound_part(2021, 1, [date(2021, 3, 1)])
    status, _ = _index(tmp_path, w, [2020, 2021], sources=["CRECB-digital"])
    assert status.state == "done", status
    with Index(tmp_path) as ix:
        assert ix.coverage() == {"CRECB-digital": {2020: 2, 2021: 1}}
        _, unit, passages = ix.debate(late[1])
        assert (unit.date, unit.year) == (date(2021, 1, 2), 2020)
        assert passages[0].citation == "166 Cong. Rec. 30001 (2020)"


def test_issue_days_span_the_volume_boundary():
    w = World()
    w.daily_issue(date(2021, 1, 2))
    w.daily_issue(date(2021, 3, 1))
    w.bound_part(2020, 30, [date(2020, 12, 21), date(2021, 1, 2)], issued=date(2021, 1, 2))
    w.bound_part(2021, 1, [date(2021, 3, 1)])
    client, _ = _client(w.transport(range(2020, 2022)).routes)
    reg = _sources()
    assert reg.get("CREC").issue_days(client, 2021) == {date(2021, 1, 2), date(2021, 3, 1)}
    assert reg.get("CRECB-digital").issue_days(client, 2021) == {date(2021, 1, 2), date(2021, 3, 1)}
    assert reg.get("CRECB-digital").issue_days(client, 2020) == {date(2020, 12, 21)}


def test_bound_year_already_covered_skips_the_daily_edition(tmp_path):
    w = World()
    for day in (date(2016, 3, 1), date(2016, 3, 2)):
        w.daily_issue(day)
    w.bound_part(2016, 2, [date(2016, 3, 1), date(2016, 3, 2)])
    status, t = _index(tmp_path, w, [2016])
    assert status.state == "done", status
    assert _editions(tmp_path) == {2016: {"bound"}}
    assert not any("/packages/CREC-" in c[0] for c in t.calls)  # daily never listed or fetched
    assert _daily_progress(tmp_path, 2016) == 0


def test_bound_year_arriving_after_the_daily_edition_swaps_it(tmp_path):
    w = World()
    days = [date(2021, 3, 1), date(2021, 3, 2)]
    for day in days:
        w.daily_issue(day)
    status, _ = _index(tmp_path, w, [2021])  # no bound volume yet: the daily edition
    assert status.state == "done", status
    assert _editions(tmp_path) == {2021: {"daily"}}
    w.bound_part(2021, 1, days[:1])  # the first part only: the daily edition stays
    status, _ = _index(tmp_path, w, [2021])
    assert status.state == "done", status
    assert _editions(tmp_path) == {2021: {"daily", "bound"}}
    w.bound_part(2021, 2, days[1:])  # the year is complete: the daily edition goes
    status, _ = _index(tmp_path, w, [2021])
    assert status.state == "done", status
    assert _editions(tmp_path) == {2021: {"bound"}}
    assert _daily_progress(tmp_path, 2021) == 0
    with Index(tmp_path, readonly=True) as ix:
        assert ix.fts(["daily"], None, 10) == []
        assert len(ix.fts(["bound"], None, 10)) == 2
    status, t = _index(tmp_path, w, [2021])  # and stays so, without asking govinfo again
    assert status.state == "done" and _editions(tmp_path) == {2021: {"bound"}}
    assert not any("/packages/" in c[0] for c in t.calls)


def test_keep_daily_where_bound_keeps_both_editions(tmp_path):
    w = World()
    days = [date(2021, 3, 1), date(2021, 3, 2)]
    for day in days:
        w.daily_issue(day)
    w.daily_issue(date(2016, 3, 1))
    w.bound_part(2016, 2, [date(2016, 3, 1)])
    status, _ = _index(tmp_path, w, [2016, 2021], keep="1")
    assert status.state == "done", status
    assert _editions(tmp_path) == {2016: {"daily", "bound"}, 2021: {"daily"}}
    w.bound_part(2021, 1, days)  # a bound year arriving later: both stay searchable
    status, _ = _index(tmp_path, w, [2016, 2021])
    assert status.state == "done", status
    assert _editions(tmp_path) == {2016: {"daily", "bound"}, 2021: {"daily", "bound"}}
    assert _daily_progress(tmp_path, 2021) == 2


def test_unknown_bound_coverage_holds_the_daily_edition_back(tmp_path):
    w = World()
    w.daily_issue(date(2016, 3, 1))
    w.bound_part(2016, 2, [date(2016, 3, 1)])
    w.routes["/packages/CRECB-2016-pt2/granules"] = [  # listed once, then refused
        w.routes["/packages/CRECB-2016-pt2/granules"], Response(404, {}, b"")]
    status, _ = _index(tmp_path, w, [2016])
    assert status.state == "incomplete"
    assert any("bound edition coverage of 2016" in r for r in status.reasons), status.reasons
    assert _editions(tmp_path) == {2016: {"bound"}}  # the daily edition waits, not indexed twice
    w.routes["/packages/CRECB-2016-pt2/granules"] = w.routes["/packages/CRECB-2016-pt2/granules"][0]
    status, _ = _index(tmp_path, w, [2016])
    assert status.state == "done", status
    assert _editions(tmp_path) == {2016: {"bound"}}


def test_nightly_update_relists_uncovered_bound_years_and_swaps(tmp_path):
    from crecsearch import cli
    w = World()
    days = [date(2021, 3, 1), date(2021, 3, 2)]
    for day in days:
        w.daily_issue(day)
    current = {"t": w.transport(range(2021, TODAY.year + 1))}
    clock = FakeClock()
    deps = cli.Deps(env={"GOVINFO_API_KEY": "k"}, registry=_sources(), platform="linux",
                    today=lambda: TODAY, make_embedder=lambda cfg: FakeEmbedder(8),
                    make_client=lambda key, share: GovInfo(key, transport=current["t"], clock=clock,
                                                           sleep=clock.sleep))
    home = str(tmp_path / "home")
    assert cli.main(["index", "--from", "2021", "--to", "2021", "--home", home], deps) == 0
    assert _editions(tmp_path / "home") == {2021: {"daily"}}
    w.bound_part(2021, 1, days)  # GPO publishes the bound 2021 volume five years on
    current["t"] = w.transport(range(2021, TODAY.year + 1))
    assert cli.main(["update", "--home", home], deps) == 0
    assert _editions(tmp_path / "home") == {2021: {"bound"}}


def test_removing_the_bound_source_forgets_its_coverage(tmp_path):
    from crecsearch.progress import Progress
    w = World()
    w.daily_issue(date(2016, 3, 1))
    w.bound_part(2016, 2, [date(2016, 3, 1)])
    _index(tmp_path, w, [2016])
    with Progress(tmp_path / "progress.db") as p:
        assert p.bound_covered(2016) == ["CRECB-digital"]
        p.forget("CRECB-digital", 2016, 2016)  # as `crecsearch sources remove CRECB-digital` does
        assert p.bound_covered(2016) == [] and p.covered_years() == {}


def test_swap_waits_for_the_previous_volumes_late_part(tmp_path):
    # Jan 2, 2021 is printed in volume 2020's last part: until that part is indexed, the daily
    # edition of 2021 stays, even though the bound edition covers 2021 on govinfo
    w = World()
    for day in (date(2021, 1, 2), date(2021, 3, 1)):
        w.daily_issue(day)
    late = w.bound_part(2020, 30, [date(2020, 12, 21), date(2021, 1, 2)], issued=date(2021, 1, 2))
    w.bound_part(2021, 1, [date(2021, 3, 1)])
    good = w.routes[f"/packages/CRECB-2020-pt30/granules/{late[1]}/htm"]
    w.routes[f"/packages/CRECB-2020-pt30/granules/{late[1]}/htm"] = Response(404, {}, b"")
    status, _ = _index(tmp_path, w, [2020, 2021])
    assert status.state == "incomplete"
    assert _editions(tmp_path) == {2020: {"bound"}, 2021: {"bound"}}  # 2021: daily never listed
    w.routes[f"/packages/CRECB-2020-pt30/granules/{late[1]}/htm"] = good
    status, _ = _index(tmp_path, w, [2020, 2021])
    assert status.state == "done", status
    with Index(tmp_path, readonly=True) as ix:
        assert ix.debate(late[1])[1].year == 2020


def test_swap_of_indexed_daily_waits_for_the_previous_volumes_late_part(tmp_path):
    w = World()
    for day in (date(2021, 1, 2), date(2021, 3, 1)):
        w.daily_issue(day)
    status, _ = _index(tmp_path, w, [2020, 2021])  # daily first, no bound volume yet
    assert _editions(tmp_path) == {2021: {"daily"}}
    late = w.bound_part(2020, 30, [date(2020, 12, 21), date(2021, 1, 2)], issued=date(2021, 1, 2))
    w.bound_part(2021, 1, [date(2021, 3, 1)])
    good = w.routes[f"/packages/CRECB-2020-pt30/granules/{late[1]}/htm"]
    w.routes[f"/packages/CRECB-2020-pt30/granules/{late[1]}/htm"] = Response(404, {}, b"")
    status, _ = _index(tmp_path, w, [2020, 2021])
    assert status.state == "incomplete"
    assert _editions(tmp_path) == {2020: {"bound"}, 2021: {"daily", "bound"}}  # Jan 2 kept
    w.routes[f"/packages/CRECB-2020-pt30/granules/{late[1]}/htm"] = good
    status, _ = _index(tmp_path, w, [2020, 2021])
    assert status.state == "done", status
    assert _editions(tmp_path) == {2020: {"bound"}, 2021: {"bound"}}


def test_failed_bound_listing_never_swaps_on_partial_knowledge(tmp_path):
    w = World()
    days = [date(2021, 3, 1), date(2021, 3, 2)]
    for day in days:
        w.daily_issue(day)
    w.bound_part(2021, 1, days[:1])
    _index(tmp_path, w, [2021])
    assert _editions(tmp_path) == {2021: {"daily", "bound"}}
    w.bound_part(2021, 2, days[1:])
    good = w.routes["/packages/CRECB-2021-pt2/granules"]
    w.routes["/packages/CRECB-2021-pt2/granules"] = [Response(404, {}, b""), good]
    status, _ = _index(tmp_path, w, [2021])  # the listing fails; coverage alone would say yes
    assert status.state == "incomplete"
    assert _editions(tmp_path) == {2021: {"daily", "bound"}}  # Mar 2 still searchable
    w.routes["/packages/CRECB-2021-pt2/granules"] = good
    status, _ = _index(tmp_path, w, [2021])
    assert status.state == "done" and _editions(tmp_path) == {2021: {"bound"}}
    with Index(tmp_path, readonly=True) as ix:
        assert len(ix.fts(["bound"], None, 10)) == 2


# ---- fix round 2: coverage only from completed listings; the swap only of confirmed days ----
@pytest.mark.parametrize("narrowed", ["run_range", "sources_enabled"])
def test_daily_day_printed_in_an_unlisted_previous_volume_is_never_dropped(tmp_path, narrowed):
    # Jan 2, 2021 is printed only in volume 2020's last part. With the bound source starting at
    # 2021 (`index --from 2021`, or `sources add CRECB-digital --from 2021`), volume 2020 is never
    # listed, so nothing proves Jan 2 is in the bound edition: its daily text must stay.
    w = World()
    for day in (date(2021, 1, 2), date(2021, 3, 1)):
        w.daily_issue(day)
    w.bound_part(2020, 30, [date(2020, 12, 21), date(2021, 1, 2)], issued=date(2021, 1, 2))
    w.bound_part(2021, 1, [date(2021, 3, 1)])
    years = [2021]
    if narrowed == "sources_enabled":
        years = [2020, 2021]
        with Index(tmp_path) as ix:
            ix.config.set_sources_enabled({"CREC": [1994, None], "CRECB-digital": [2021, None]})
    for _ in range(2):  # and not on a later run either
        status, _ = _index(tmp_path, w, years)
        assert status.state == "done", status
        assert date(2021, 1, 2) in _days(tmp_path, "daily")
    assert date(2021, 3, 1) in _days(tmp_path, "bound")


def test_bound_part_published_between_listing_and_coverage_check_keeps_daily(tmp_path):
    # GPO publishes part 2 (Mar 2) after the bound listing of 2021 but before the coverage check:
    # coverage must not count a part that was never listed, and Mar 2 must stay searchable.
    w = World()
    days = [date(2021, 3, 1), date(2021, 3, 2)]
    for day in days:
        w.daily_issue(day)
    w.bound_part(2021, 1, days[:1])
    w.bound_part(2021, 2, days[1:])
    t = w.transport(range(2021, 2022))
    key = f"/published/2021-01-01/{TODAY}?collection=CRECB"
    t.routes[key] = [page(["CRECB-2021-pt1"])] + [page(["CRECB-2021-pt1", "CRECB-2021-pt2"])] * 20
    status, _ = _index(tmp_path, w, [2021], transport=t)
    assert status.state == "done", status
    assert date(2021, 3, 2) in _days(tmp_path, "daily") | _days(tmp_path, "bound")
    status, _ = _index(tmp_path, w, [2021])  # the next run lists part 2 and swaps
    assert status.state == "done", status
    assert _editions(tmp_path) == {2021: {"bound"}}
    assert _days(tmp_path, "bound") == set(days)


def test_swap_drops_only_daily_units_of_days_confirmed_in_the_bound_edition(tmp_path):
    w = World()
    for day in (date(2021, 3, 1), date(2021, 3, 2), date(2021, 3, 3)):
        w.daily_issue(day)
    _index(tmp_path, w, [2021])
    assert _days(tmp_path, "daily") == {date(2021, 3, 1), date(2021, 3, 2), date(2021, 3, 3)}
    w.daily[2021].remove("CREC-2021-03-03")  # no longer among govinfo's daily issues
    w.bound_part(2021, 1, [date(2021, 3, 1), date(2021, 3, 2)])
    status, _ = _index(tmp_path, w, [2021])
    assert status.state == "done", status
    assert _days(tmp_path, "daily") == {date(2021, 3, 3)}  # not in the bound edition: kept
    assert _days(tmp_path, "bound") == {date(2021, 3, 1), date(2021, 3, 2)}
    assert _daily_progress(tmp_path, 2021) == 1


def test_paused_run_does_not_swap(tmp_path, monkeypatch):
    from crecsearch import indexer
    w = World()
    days = [date(2021, 3, 1), date(2021, 3, 2)]
    for day in days:
        w.daily_issue(day)
    _index(tmp_path, w, [2021])
    w.bound_part(2021, 1, days)
    real = indexer._Run._pass

    def pass_then_pause(self):
        real(self)
        self.stop.set()  # paused just after the work is done, before the swap
    monkeypatch.setattr(indexer._Run, "_pass", pass_then_pause)
    status, _ = _index(tmp_path, w, [2021])
    assert status.state == "paused"
    assert _editions(tmp_path) == {2021: {"daily", "bound"}}
    monkeypatch.setattr(indexer._Run, "_pass", real)
    status, _ = _index(tmp_path, w, [2021])
    assert status.state == "done" and _editions(tmp_path) == {2021: {"bound"}}


def test_bound_date_never_taken_from_the_legislative_day():
    # a Senate legislative day can be weeks before the calendar day: never the date, and never
    # a reason to refuse a unit that has a usable date
    raw = _late(2005, granule_date=None, legislative_day="2005-12-01", issued="2005-12-30")
    assert get("CRECB-digital").parse(raw).date == date(2005, 12, 30)
    raw = _late(2005, granule_date=None, legislative_day="2004-11-30", issued="2005-12-30")
    assert get("CRECB-digital").parse(raw).date == date(2005, 12, 30)
    raw = _late(2005, granule_date="2005-12-21", legislative_day="2003-01-07", issued="2006-01-03")
    assert get("CRECB-digital").parse(raw).date == date(2005, 12, 21)


def test_previous_volume_listed_once_per_run(tmp_path):
    w = World()
    for day in (date(2021, 1, 2), date(2021, 3, 1)):
        w.daily_issue(day)
    w.bound_part(2020, 30, [date(2020, 12, 21), date(2021, 1, 2)], issued=date(2021, 1, 2))
    w.bound_part(2021, 1, [date(2021, 3, 1)])
    status, t = _index(tmp_path, w, [2020, 2021])
    assert status.state == "done", status
    assert _editions(tmp_path) == {2020: {"bound"}, 2021: {"bound"}}  # 2021 covered on the first run
    granule_lists = [c for c in t.calls if c[0].endswith("/packages/CRECB-2020-pt30/granules")]
    assert len(granule_lists) == 3  # listed once (for 2021's coverage), issue_parts of 2021 and 2020


def test_coverage_recorded_without_evidence_is_checked_again(tmp_path):
    from crecsearch.progress import Progress
    with sqlite3.connect(tmp_path / "progress.db") as c:  # an index from before the evidence
        c.execute("CREATE TABLE bound_years(source TEXT NOT NULL, year INTEGER NOT NULL, "
                  "covered_on TEXT NOT NULL, PRIMARY KEY(source, year))")
        c.execute("INSERT INTO bound_years VALUES ('CRECB-digital', 2021, '2026-12-01')")
    with Progress(tmp_path / "progress.db") as p:
        assert p.bound_covered(2021) == [] and p.covered_years() == {}


# ---- final fix wave ------------------------------------------------------------------------
def test_removing_the_bound_head_range_uncovers_next_years_days_it_printed(tmp_path):
    # I1: volume 2020's last part prints Jan 2, 2021. `sources remove CRECB-digital --from 2000
    # --to 2020` removes that part, so 2021 is no longer proven covered: the daily edition of
    # Jan 2, 2021 must be listed and indexed again, never left in neither edition.
    from crecsearch import cli
    w = World()
    for day in (date(2021, 1, 2), date(2021, 3, 1)):
        w.daily_issue(day)
    w.bound_part(2020, 30, [date(2020, 12, 21), date(2021, 1, 2)], issued=date(2021, 1, 2))
    w.bound_part(2021, 1, [date(2021, 3, 1)])
    t = w.transport(range(2020, TODAY.year + 1))
    clock = FakeClock()
    deps = cli.Deps(env={"GOVINFO_API_KEY": "k"}, registry=_sources(), platform="linux",
                    today=lambda: TODAY, make_embedder=lambda cfg: FakeEmbedder(8),
                    make_client=lambda key, share: GovInfo(key, transport=t, clock=clock,
                                                           sleep=clock.sleep))
    home = tmp_path / "home"
    assert cli.main(["index", "--from", "2020", "--to", "2021", "--home", str(home)], deps) == 0
    assert _editions(home) == {2020: {"bound"}, 2021: {"bound"}}
    assert date(2021, 1, 2) not in _days(home, "daily")
    assert cli.main(["sources", "remove", "CRECB-digital", "--from", "2000", "--to", "2020",
                     "--yes", "--home", str(home)], deps) == 0
    assert cli.main(["index", "--from", "2020", "--to", "2021", "--home", str(home)], deps) == 0
    assert date(2021, 1, 2) in _days(home, "daily")  # listed and indexed again
    assert date(2021, 3, 1) in _days(home, "bound")


def test_pause_during_the_swap_stops_between_years(tmp_path, monkeypatch):
    # M7: the end-of-run swap checks for a pause between years
    w = World()
    days = {2020: [date(2020, 3, 2)], 2021: [date(2021, 3, 1)]}
    for ds in days.values():
        for day in ds:
            w.daily_issue(day)
    _index(tmp_path, w, [2020, 2021])
    assert _editions(tmp_path) == {2020: {"daily"}, 2021: {"daily"}}
    w.bound_part(2020, 1, days[2020])
    w.bound_part(2021, 1, days[2021])
    stop = threading.Event()
    real = Index.replace_daily_with_bound

    def swap_then_pause(self, year, d):
        real(self, year, d)
        stop.set()
    monkeypatch.setattr(Index, "replace_daily_with_bound", swap_then_pause)
    status, _ = _index(tmp_path, w, [2020, 2021], stop=stop)
    assert status.state == "paused"
    eds = _editions(tmp_path)
    assert sorted(len(v) for v in eds.values()) == [1, 2]  # one year swapped, the other waits
    monkeypatch.setattr(Index, "replace_daily_with_bound", real)
    status, _ = _index(tmp_path, w, [2020, 2021])
    assert status.state == "done" and _editions(tmp_path) == {2020: {"bound"}, 2021: {"bound"}}


def test_swap_keeps_progress_of_daily_units_not_yet_indexed(tmp_path):
    # M15 (ledger Task 4): the swap forgets only daily units it removed from the index (and any
    # an interrupted swap removed); a failed or still-listed daily unit on a day the bound
    # edition doesn't prove keeps its progress, so it is retried and its text not lost
    w = World()
    for day in (date(2021, 3, 1), date(2021, 3, 2), date(2021, 3, 3)):
        w.daily_issue(day)
    bad = "/packages/CREC-2021-03-03/granules/CREC-2021-03-03-pt1-PgS62/htm"
    w.routes[bad] = Response(404, {}, b"")
    status, _ = _index(tmp_path, w, [2021])
    assert status.state == "incomplete"  # Mar 3 failed
    w.daily[2021].remove("CREC-2021-03-03")
    w.bound_part(2021, 1, [date(2021, 3, 1), date(2021, 3, 2)])
    status, _ = _index(tmp_path, w, [2021])
    assert _days(tmp_path, "bound") == {date(2021, 3, 1), date(2021, 3, 2)}
    assert _days(tmp_path, "daily") == set()
    with sqlite3.connect(tmp_path / "progress.db") as c:
        rows = c.execute("SELECT unit_id, stage FROM units WHERE source='CREC'").fetchall()
    assert [u for u, _ in rows] == ["CREC-2021-03-03-pt1-PgS62"]  # still known (and shown)
    assert rows[0][1] in ("listed", "failed")
