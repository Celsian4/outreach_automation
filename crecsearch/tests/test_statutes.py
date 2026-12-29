"""The Statutes at Large source, on real slices of GovInfo's USLM volumes
(tests/fixtures/statutes, made by scripts/record_statute_fixtures.py)."""
from __future__ import annotations

import gzip
import json
import sqlite3
import threading
from datetime import date
from pathlib import Path

import pytest

from crecsearch.config import Config
from crecsearch.govinfo import GovInfo, Response
from crecsearch.index import Index
from crecsearch.indexer import run
from crecsearch.sources import DEFAULT_REGISTRY, RawUnit, UnitRef
from crecsearch.sources import statutes as st
from crecsearch.sources.statutes import (StatutesSource, file_date, kind_of, parse_date,
                                         read_volume, statute_blocks, volumes_for)
from crecsearch.testing.fakes import FakeClock, FakeEmbedder, FakeTransport, ok

FIX = Path(__file__).parent / "fixtures" / "statutes"


def xml(v: int) -> bytes:
    return gzip.decompress((FIX / f"STATUTE-{v}.xml.gz").read_bytes())


def granules36() -> list[dict]:
    return json.loads((FIX / "STATUTE-36-granules.json").read_text())["granules"]


def cfg(**settings) -> Config:
    c = Config(sqlite3.connect(":memory:"))
    for k, v in settings.items():
        c.set(k, v)
    return c


def by_cite(statutes, cite: str):
    return [s for s in statutes if s.meta.get("_cites", "").startswith(cite)]


def client(volumes: dict[int, bytes], granules: dict[int, list] | None = None):
    routes = {f"/bulkdata/STATUTE/{v}/STATUTE-{v}.xml": Response(200, {}, data)
              for v, data in volumes.items()}
    for v, gs in (granules or {}).items():
        routes[f"/packages/STATUTE-{v}/granules"] = ok({"granules": gs, "nextPage": None})
    t = FakeTransport(routes)
    clock = FakeClock()
    return GovInfo("k", transport=t, clock=clock, sleep=clock.sleep), t


def raw_of(src: StatutesSource, c, v: int, gid: str) -> RawUnit:
    return src.fetch(c, UnitRef("statutes", f"STATUTE-{v}", gid))


# ---- dates, kinds, volumes -------------------------------------------------------------------
def test_dates_iso_and_written_out():
    assert parse_date("1789-06-01") == date(1789, 6, 1)
    assert parse_date("June 1, 1789") == date(1789, 6, 1)
    assert parse_date("Jan. 19, 1976") == date(1976, 1, 19)
    assert parse_date("Sept. 3, 1950") == date(1950, 9, 3)
    assert parse_date("") is None and parse_date("Approved") is None


def test_file_date_moves_into_the_volume_years():
    assert file_date(date(1904, 6, 12), 36, None) == date(1909, 1, 1)  # treaty signed earlier
    assert file_date(date(1910, 6, 25), 36, None) == date(1910, 6, 25)
    assert file_date(None, 36, date(1910, 5, 1)) == date(1910, 5, 1)  # the one before
    assert file_date(date(2030, 1, 1), 138, None) == date(2025, 12, 31)


def test_volumes_for_a_year():
    assert volumes_for(1790) == [1, 6, 7, 8]
    assert volumes_for(1910) == [36]
    assert set(volumes_for(1951)) == {64, 65}
    assert volumes_for(2026) == [139, 140]  # not published yet: listing skips a 404


def test_kinds():
    assert kind_of("pLaw", {"publicPrivate": "public"}) == "public-law"
    assert kind_of("pLaw", {"type": "Private Law"}) == "private-law"
    assert kind_of("resolution", {"type": "House Concurrent Resolution"}) == "resolution"
    assert kind_of("presidentialDoc", {"type": "A Proclamation"}) == "proclamation"
    assert kind_of("presidentialDoc", {"type": "Convention"}) == "treaty"
    assert kind_of("document", {}) == "other"


# ---- reading volumes ------------------------------------------------------------------------
def test_stray_text_after_a_statute_stays_out_of_its_xml():
    # volume 92 has a stray "s" after the closing tag of Pub. L. 95-601
    import xml.etree.ElementTree as ET
    data = xml(36).replace(b"</pLaw>", b"</pLaw>s", 1)
    s = read_volume(data, 36, None)[0]
    ET.fromstring(s.xml)  # parses: nothing after the statute's own element


def test_ids_from_pages_match_govinfo_granules():
    statutes = read_volume(xml(36), 36, granules36())
    ids = [s.granule_id for s in statutes]
    assert ids[:2] == ["STATUTE-36-Pg814", "STATUTE-36-Pg819"]  # cited as "39 Stat." (wrong volume)
    assert [s.granule_id for s in by_cite(statutes, "36 Stat. 1351")] == [
        "STATUTE-36-Pg1351", "STATUTE-36-Pg1351-2", "STATUTE-36-Pg1351-3", "STATUTE-36-Pg1351-4"]
    assert all(s.verified for s in by_cite(statutes, "36 Stat. 1351"))
    assert len(set(ids)) == len(ids)


def test_a_statute_without_a_citation_takes_the_page_in_force():
    statutes = read_volume(xml(36), 36, None)
    res = [s for s in statutes if s.meta.get("title", "").startswith("S. Con. Res. No. 8")][0]
    assert res.page and res.page.isdigit()
    assert res.granule_id.startswith(f"STATUTE-36-Pg{res.page}")
    assert not res.verified  # no granule list given


def test_written_out_dates_and_page_in_force_for_modern_resolutions():
    statutes = read_volume(xml(136), 136, None)
    res = [s for s in statutes if s.tag == "resolution"][0]
    assert res.day == date(2022, 1, 10)
    private = [s for s in statutes if s.meta.get("type") == "Private Law"][0]
    assert private.page  # no Stat. page in its citation: from the markers


def test_empty_citations_volume_125_take_pages_from_granule_titles():
    granules = json.loads((FIX / "STATUTE-125-granules.json").read_text())["granules"]
    statutes = read_volume(xml(125), 125, granules)
    assert [s.day for s in statutes] == [date(2011, 1, 31), date(2011, 2, 17), date(2011, 2, 25)]
    assert [s.granule_id for s in statutes] == ["STATUTE-125-Pg3", "STATUTE-125-Pg4", "STATUTE-125-Pg5"]
    assert all(s.verified for s in statutes)


# ---- text -----------------------------------------------------------------------------------
def test_margin_notes_leave_the_sentence_and_go_to_the_block():
    s = read_volume(xml(1), 1)[4]  # 1 Stat. 23, the oath act
    blocks = statute_blocks(s.xml, s.page)
    text = " ".join(b.text for b in blocks)
    assert "Representatives of the United States of America in Congress assembled" in text
    assert "Form of the oath" not in text
    assert any("Form of the oath" in n for b in blocks for n in b.notes)


def test_page_markers_give_pin_pages_and_their_text_is_dropped():
    s = [x for x in read_volume(xml(134), 134) if x.meta.get("title", "").startswith("Public Law 116–260")][0]
    blocks = statute_blocks(s.xml, s.page)
    assert "134 STAT." not in " ".join(b.text for b in blocks)
    pages = {b.page for b in blocks} | {p for b in blocks for _, p in b.breaks}
    assert "2759" in pages


def test_footnotes_only_when_asked():
    s = [x for x in read_volume(xml(1), 1) if x.role == "constitution"][0]
    without = " ".join(b.text for b in statute_blocks(s.xml, s.page))
    with_ = " ".join(b.text for b in statute_blocks(s.xml, s.page, footnotes=True))
    assert "Hunter" not in without and "Hunter" in with_


# ---- the source ---------------------------------------------------------------------------
def test_list_fetch_parse_split_volume_36():
    src = StatutesSource()
    c, t = client({36: xml(36)}, {36: granules36()})
    refs = list(src.list_units(c, date(1910, 1, 1), date(1910, 12, 31)))
    assert UnitRef("statutes", "STATUTE-36", "STATUTE-36-Pg814") in refs
    downloads = [u for u, _, _ in t.calls if "bulkdata" in u]
    raw = raw_of(src, c, 36, "STATUTE-36-Pg814")
    assert [u for u, _, _ in t.calls if "bulkdata" in u] == downloads  # cached: no second download
    unit = src.parse(raw)
    assert (unit.volume, unit.chamber, unit.date) == (36, "public-law", date(1910, 6, 25))
    assert unit.pdf_url.endswith("/STATUTE-36/pdf/STATUTE-36-Pg814.pdf")
    [(debate, passages)] = src.split(unit, raw, cfg())
    assert debate.debate_id == unit.unit_id and passages
    assert passages[0].citation == "Act of June 25, 1910, ch. 386, 36 Stat. 814, 814-815"
    assert passages[1].citation == "Act of June 25, 1910, ch. 386, \u00a7 2, 36 Stat. 814, 815"
    assert "Sec. 2. That the Postmaster-General" in passages[1].text  # number and words together
    assert "postal savings" in passages[0].context.lower()
    assert all(p.text and p.page_start for p in passages)
    assert "Act of June 25, 1910" in passages[0].embed_text


def test_modern_citation_with_division_title_and_section():
    src = StatutesSource()
    c, _ = client({134: xml(134)})
    s = [x for x in src.volume(c, 134).values() if x.meta.get("title", "").startswith("Public Law 116–260")][0]
    raw = raw_of(src, c, 134, s.granule_id)
    unit = src.parse(raw)
    groups = src.split(unit, raw, cfg(statute_group_words="2000"))
    assert len(groups) > 1  # ranked in parts
    cites = [p.citation for _, ps in groups for p in ps]
    assert any(ci.startswith("Pub. L. No. 116-260, div. BB, tit. I, \u00a7 10") and "134 Stat. 1182, " in ci
               and ci.endswith("(2020)") for ci in cites)
    heads = [d.heading for d, _ in groups]
    assert any("SURPRISES" in h.upper() for h in heads)
    ctx = [p.context for _, ps in groups for p in ps if "\u00a7 102" in p.citation]
    assert ctx and "NO SURPRISES" in ctx[0].upper() and "SEC. 102" in ctx[0].upper()


def test_skipped_parts_give_no_passages():
    src = StatutesSource()
    c, _ = client({44: xml(44)})
    code = [x for x in src.volume(c, 44).values() if x.role == "usCode"][0]
    raw = raw_of(src, c, 44, code.granule_id)
    assert src.split(src.parse(raw), raw, cfg()) == []
    assert src.split(src.parse(raw), raw, cfg(statute_skip_parts="")) != []


def test_private_law_proclamation_and_treaty_citations():
    src = StatutesSource()
    c, _ = client({64: xml(64), 36: xml(36)})
    cites = {}
    for v in (64, 36):
        for s in src.volume(c, v).values():
            raw = raw_of(src, c, v, s.granule_id)
            unit = src.parse(raw)
            groups = src.split(unit, raw, cfg())
            if groups and groups[0][1]:
                cites.setdefault(unit.chamber, []).append(groups[0][1][0].citation)
    assert any(ci.startswith("Proclamation No. 2859") for ci in cites["proclamation"])
    assert any("64 Stat. A73" in ci for ci in cites["private-law"])
    assert any(ci.startswith("Convention of May 2, 1908") and "36 Stat. 2148" in ci for ci in cites["treaty"])
    assert any(ci.startswith("Proclamation No. 2859") and ci.endswith("(1949)") for ci in cites["proclamation"])
    assert not any(" a7" in ci or "Pga" in ci for cs in cites.values() for ci in cs)  # upper-case A pages
    assert any(ci.startswith("H. Con. Res. No. 5") for ci in cites["resolution"])


def test_future_volume_not_published_is_skipped():
    src = StatutesSource()
    c, _ = client({})
    assert list(src.list_units(c, date(2026, 1, 1), date(2026, 12, 31))) == []


def test_index_run_end_to_end(tmp_path):
    reg = DEFAULT_REGISTRY
    c, _ = client({36: xml(36)}, {36: granules36()})
    status = run(tmp_path, c, FakeEmbedder(), sources=["statutes"], start=date(1910, 1, 1),
                 end=date(1910, 12, 31), stop=threading.Event(), registry=reg)
    assert status.state == "done", status
    with Index(tmp_path, readonly=True) as ix:
        n = ix.conn.execute("SELECT COUNT(*) FROM passages WHERE source='statutes'").fetchone()[0]
        years = {r[0] for r in ix.conn.execute("SELECT DISTINCT year FROM passages")}
    assert n > 5 and years == {1910}


def test_interleaved_fetches_read_each_volume_once():
    # 1789-1845 statutes come from up to four volumes at once (1-5 with 6, 7 and 8), fetched
    # by several download threads in any order: each volume is downloaded once, not per statute
    src = StatutesSource()
    vols = (1, 18, 36, 64)
    c, t = client({v: xml(v) for v in vols})
    refs = {v: [UnitRef("statutes", f"STATUTE-{v}", g) for g in src.volume(c, v)] for v in vols}
    for i in range(3):
        for v in vols:
            src.fetch(c, refs[v][i])
    gets = [u for u, _, _ in t.calls if "/bulkdata/STATUTE/" in u]
    assert sorted(gets) == sorted(set(gets)) and len(gets) == len(vols)
