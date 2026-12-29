"""Which sources are ranked together, and how each source describes itself."""
from __future__ import annotations

from datetime import date

import pytest

from crecsearch import citations
from crecsearch.groups import RECORD_CHAMBERS, RECORD_GROUP, Group, SourceInfo, search_groups, source_info
from crecsearch.sources import DEFAULT_REGISTRY
from crecsearch.sources import globe as globe_mod
from crecsearch.sources import statutes as statutes_mod
from crecsearch.testing import factories as f

INDEXED = ["CRECB-scanned", "globe", "statutes"]


def test_record_first_and_statutes_apart():
    record, statutes = search_groups(DEFAULT_REGISTRY, INDEXED)
    assert record.title == RECORD_GROUP == "Congressional Record"
    assert record.sources == {"CRECB-scanned", "globe"} and record.chambers is None
    assert record.own == set(RECORD_CHAMBERS) and record.hidden == set()
    assert statutes.title == "Statutes at Large" and statutes.sources == {"statutes"}
    assert statutes.own == set(statutes_mod.KINDS) and statutes.hidden == {"private-law"}
    assert statutes.chambers == statutes.own - {"private-law"}


def test_private_and_chosen_sources():
    (statutes,) = search_groups(DEFAULT_REGISTRY, INDEXED, sources=["statutes"], private=True)
    assert statutes.chambers is None and statutes.hidden == {"private-law"}
    (record,) = search_groups(DEFAULT_REGISTRY, INDEXED, sources=["globe"])
    assert record.sources == {"globe"} and record.own == {"senate", "house"}


def test_no_index_pages_only_narrows_groups_with_imported_sources():
    record, statutes = search_groups(DEFAULT_REGISTRY, INDEXED + ["globe-paddle"], no_index_pages=True)
    assert record.chambers == {"senate", "house", "extensions", "digest", "unknown"}
    assert statutes.chambers == statutes.own - {"private-law"}
    plain, _ = search_groups(DEFAULT_REGISTRY, INDEXED, no_index_pages=True)
    assert plain.chambers is None  # no imported source: nothing to hide


def test_narrowed():
    record, statutes = search_groups(DEFAULT_REGISTRY, INDEXED)
    senate = record.narrowed({"senate"})
    assert isinstance(senate, Group) and senate.chambers == {"senate"} and senate.sources == record.sources
    assert record.narrowed({"treaty"}) is None and record.narrowed([]) is None
    assert statutes.narrowed({"private-law", "treaty", "senate"}).chambers == {"private-law", "treaty"}


def test_a_source_the_registry_does_not_know_joins_the_record_group():
    (record,) = search_groups(DEFAULT_REGISTRY, ["mystery", "globe"])
    assert record.title == RECORD_GROUP and record.sources == {"mystery", "globe"}


@pytest.mark.parametrize("name", DEFAULT_REGISTRY.available())
def test_every_source_describes_itself(name):
    info = source_info(DEFAULT_REGISTRY, name)
    assert isinstance(info, SourceInfo) and info.name == name
    assert info.label and info.about and info.text_from and info.cite and info.label != name
    assert info.about.endswith(".") and info.text_from.endswith(".")


def test_sample_citations_are_in_each_sources_own_format():
    bound = f.unit("U", source="CRECB-scanned", day=date(1873, 3, 6), edition="bound", volume=1)
    assert source_info(DEFAULT_REGISTRY, "CRECB-scanned").cite == citations.cite(bound, "5", "5") == "1 Cong. Rec. 5 (1873)"
    digital = f.unit("U", source="CRECB-digital", day=date(2005, 2, 3), edition="bound", volume=151)
    assert source_info(DEFAULT_REGISTRY, "CRECB-digital").cite == citations.cite(digital, "1234", "1234")
    daily = f.unit("U", source="CREC", day=date(2025, 9, 3), edition="daily", volume=171)
    assert source_info(DEFAULT_REGISTRY, "CREC").cite == citations.cite(daily, "S7609", "S7609")
    want = globe_mod.cite(date(1866, 5, 10), "2544", "2544")
    assert want == "Cong. Globe, 39th Cong., 1st Sess. 2544 (1866)"
    assert source_info(DEFAULT_REGISTRY, "globe").cite == source_info(DEFAULT_REGISTRY, "globe-paddle").cite == want
    act = {"meta": {"type": "Chap.", "docNumber": "386", "title": ""}, "kind": "public-law", "tag": "pLaw",
           "date": "1910-06-25", "page": "814"}
    assert source_info(DEFAULT_REGISTRY, "statutes").cite == statutes_mod.cite(act, 36, (), None, "814", "814")


def test_groups_kinds_and_index_pages_are_described():
    statutes = source_info(DEFAULT_REGISTRY, "statutes")
    assert statutes.group == "Statutes at Large" and not statutes.has_index_pages
    assert statutes.chamber_labels == {"public-law": "Public laws", "private-law": "Private laws",
                                       "resolution": "Resolutions", "proclamation": "Proclamations",
                                       "treaty": "Treaties", "other": "Other"}
    assert set(statutes.chamber_labels) == set(statutes_mod.KINDS)
    assert source_info(DEFAULT_REGISTRY, "globe").group == RECORD_GROUP
    assert source_info(DEFAULT_REGISTRY, "globe-paddle").has_index_pages
    assert not source_info(DEFAULT_REGISTRY, "globe").has_index_pages
    assert source_info(DEFAULT_REGISTRY, "globe").label != source_info(DEFAULT_REGISTRY, "globe-paddle").label


def test_unknown_source_falls_back_to_its_name():
    info = source_info(DEFAULT_REGISTRY, "mystery")
    assert (info.label, info.about, info.text_from, info.cite) == ("mystery", "", "", "")
    assert info.group == RECORD_GROUP and info.chamber_labels == {} and not info.has_index_pages
