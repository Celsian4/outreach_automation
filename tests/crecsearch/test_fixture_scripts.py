"""Pure helpers of scripts/record_crec_fixtures.py and scripts/crec_census.py."""
from __future__ import annotations

import importlib.util
import sys
from datetime import date
from pathlib import Path

import pytest

from crecsearch.govinfo import GovInfo
from tests.crecsearch.fakes import FakeTransport, ok, page

SCRIPTS = Path(__file__).resolve().parents[2] / "scripts"


def _load(name):
    sys.path.insert(0, str(SCRIPTS))
    try:
        spec = importlib.util.spec_from_file_location(name, SCRIPTS / f"{name}.py")
        mod = importlib.util.module_from_spec(spec)
        sys.modules[name] = mod
        spec.loader.exec_module(mod)
        return mod
    finally:
        sys.path.remove(str(SCRIPTS))


rec = _load("record_crec_fixtures")
census = _load("crec_census")


# -- key loading ------------------------------------------------------
def test_key_from_env(tmp_path):
    assert rec.load_key({"GOVINFO_API_KEY": " abc "}, tmp_path / "k") == "abc"


def test_key_from_file_first_line(tmp_path):
    f = tmp_path / "k"
    f.write_text("filekey\nsecond\n")
    assert rec.load_key({}, f) == "filekey"


def test_key_missing_exits_1(tmp_path, capsys):
    with pytest.raises(SystemExit) as e:
        rec.load_key({}, tmp_path / "none")
    assert e.value.code == 1
    assert "Set GOVINFO_API_KEY to your api.data.gov key." in capsys.readouterr().err


# -- granule choice ---------------------------------------------------
LISTING = [
    {"granuleId": "A-1", "granuleClass": "DAILYDIGEST", "title": "Digest"},
    {"granuleId": "A-2", "granuleClass": "HOUSE", "title": "H1"},
    {"granuleId": "A-3", "granuleClass": "SENATE", "title": "S1"},
    {"granuleId": "A-4-pt2-x", "granuleClass": "SENATE", "title": "S2"},
]


def test_pick_by_class():
    assert rec.pick_granule(LISTING, "SENATE")["granuleId"] == "A-3"
    assert rec.pick_granule(LISTING, "HOUSE")["granuleId"] == "A-2"
    assert rec.pick_granule(LISTING, None)["granuleId"] == "A-2"  # any article, not the digest
    assert rec.pick_granule(LISTING, "EXTENSIONS") is None


def test_pick_with_members():
    sums = {"A-3": {"title": "S1"}, "A-4-pt2-x": {"members": [{"memberName": "X"}]}}
    got = rec.pick_with_members(LISTING, lambda g: sums[g])
    assert got["granuleId"] == "A-4-pt2-x"
    assert rec.pick_with_members(LISTING[:3], lambda g: sums.get(g, {})) is None


def test_pick_pt2():
    assert rec.is_pt2("CREC-2025-09-02-pt2-PgS1")
    assert not rec.is_pt2("CREC-2025-09-02-pt1-PgS1")
    assert rec.pick_pt2(LISTING)["granuleId"] == "A-4-pt2-x"
    assert rec.pick_pt2(LISTING[:3]) is None


def test_choose_link_prefers_html_then_text():
    assert rec.choose_link({"txtLink": "t", "htmLink": "h", "pdfLink": "p"}) == ("htmLink", "h")
    assert rec.choose_link({"txtLink": "t", "pdfLink": "p"}) == ("txtLink", "t")
    assert rec.choose_link({"pdfLink": "p", "premisLink": "x"}) is None


def test_first_package_with_fake_transport():
    t = FakeTransport({"/published/1873-03-01/1873-03-31": page(["CRECB-1873-pt1", "CRECB-1873-pt2"])})
    g = GovInfo("k", transport=t, clock=lambda: 0.0, sleep=lambda s: None)
    assert rec.first_package(g, "CRECB", date(1873, 3, 1), date(1873, 3, 31)) == "CRECB-1873-pt1"
    assert t.calls[0][1]["collection"] == "CRECB"


def test_first_package_none():
    t = FakeTransport({"/published/1873-03-01/1873-03-31": ok({"packages": [], "nextPage": None})})
    g = GovInfo("k", transport=t, clock=lambda: 0.0, sleep=lambda s: None)
    assert rec.first_package(g, "CRECB", date(1873, 3, 1), date(1873, 3, 31)) is None


# -- census maths -----------------------------------------------------
def test_decades():
    d = census.decades(1873, 1895)
    assert d == [(1873, 1879), (1880, 1889), (1890, 1895)]


def test_sample_every():
    items = list(range(1000))
    s = census.sample_every(items, 1.0)
    assert len(s) == 10 and s[0] == 0
    assert census.sample_every([1, 2, 3], 1.0) == [1]  # always at least one
    assert census.sample_every([], 1.0) == []


def test_extrapolate():
    e = census.extrapolate(packages=100, sampled_packages=10, sampled_granules=50, mean_bytes=600)
    assert e.granules == 500
    assert e.words == 500 * 600 / 6
    assert e.passages == e.words / 300


def test_extrapolate_no_sample():
    e = census.extrapolate(packages=100, sampled_packages=0, sampled_granules=0, mean_bytes=0)
    assert e.granules == 0 and e.words == 0 and e.passages == 0


def test_budget_cap():
    b = census.Budget(2)
    b.spend()
    b.spend()
    with pytest.raises(census.BudgetExceeded):
        b.spend()


# -- end to end with a fake transport ----------------------------------
def _gov(routes):
    return GovInfo("k", transport=FakeTransport(routes), clock=lambda: 0.0, sleep=lambda s: None)


def test_record_era_writes_files(tmp_path):
    from tests.crecsearch.fakes import Response

    pkg = "CRECB-1873-pt1"
    gran = ok({"granules": [{"granuleId": "G1", "granuleClass": "SENATE", "title": "t"}], "nextPage": None})
    gov = _gov({
        "/published/1873-03-01/1873-03-31": page([pkg]),
        f"/packages/{pkg}/summary": ok({"packageId": pkg}),
        f"/packages/{pkg}/granules": gran,
        f"/packages/{pkg}/granules/G1/summary": ok(
            {"download": {"txtLink": "https://api.govinfo.gov/x/G1.htm", "pdfLink": "p"}}),
        "/x/G1.htm": Response(200, {}, b"<html>body</html>"),
    })
    m = rec.record_era(gov, "CRECB-1873", tmp_path)
    d = tmp_path / "CRECB-1873"
    assert m["granules"] == ["G1"] and m["link_keys"] == {"G1": "txtLink"}
    assert (d / "G1.htm").read_bytes() == b"<html>body</html>"
    assert (d / "manifest.json").is_file() and (d / "granules.json").is_file()


def test_census_decade_extrapolates():
    from tests.crecsearch.fakes import Response

    pkgs = [f"P{i}" for i in range(100)]
    routes = {"/published/1990-01-01/1999-12-31": page(pkgs, key="packages")}
    routes["/packages/P0/granules"] = ok({"granules": [{"granuleId": "a"}, {"granuleId": "b"}], "nextPage": None})
    routes["/packages/P0/granules/a/summary"] = ok({"download": {"htmLink": "https://api.govinfo.gov/c/a"}})
    routes["/c/a"] = Response(200, {}, b"x" * 600)
    row = census.census_decade(_gov(routes), census.Budget(100), "CREC", 1990, 1999, 1.0)
    # 100 packages, 1 sampled with 2 granules -> 200 granules; 1 sample of 600 bytes
    assert row["packages"] == 100 and row["granules"] == 200 and row["mean_bytes"] == 600
    assert "TOTAL" in census.format_table([row])
