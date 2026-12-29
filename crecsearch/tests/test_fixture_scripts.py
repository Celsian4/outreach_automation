"""Pure helpers of scripts/record_crec_fixtures.py and scripts/crec_census.py."""
from __future__ import annotations

import importlib.util
import sys
from datetime import date
from pathlib import Path

import pytest

from crecsearch.govinfo import GovInfo
from crecsearch.testing.fakes import FakeTransport, ok, page

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"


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
    from crecsearch.testing.fakes import FakeClock

    clock = FakeClock()  # sleeping advances the clock, so the rate limiter terminates
    return GovInfo("k", transport=FakeTransport(routes), clock=clock, sleep=clock.sleep)


def test_record_era_writes_files(tmp_path):
    from crecsearch.testing.fakes import Response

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
    from crecsearch.testing.fakes import Response

    pkgs = [f"P{i}" for i in range(100)]
    routes = {"/published/1990-01-01/1999-12-31": page(pkgs, key="packages")}
    routes["/packages/P0/granules"] = ok({"granules": [{"granuleId": "a"}, {"granuleId": "b"}], "nextPage": None})
    routes["/packages/P0/granules/a/summary"] = ok({"download": {"htmLink": "https://api.govinfo.gov/c/a"}})
    routes["/c/a"] = Response(200, {}, b"x" * 600)
    routes["/packages/P0/granules/b/summary"] = ok({"download": {"htmLink": "https://api.govinfo.gov/c/b"}})
    routes["/c/b"] = Response(200, {}, b"x" * 600)
    row = census.census_decade(_gov(routes), census.Budget(100), "CREC", 1990, 1999, 1.0)
    # 100 packages, 1 sampled with 2 granules -> 200 granules; 1 sample of 600 bytes
    assert row["packages"] == 100 and row["granules"] == 200 and row["mean_bytes"] == 600
    assert "TOTAL" in census.format_table([row])


# -- review fixes: loud failures ----------------------------------------
def _resp(body: bytes):
    from crecsearch.testing.fakes import Response

    return Response(200, {}, body)


BIG = b"<html><pre>" + b"word " * 600 + b"</pre></html>"  # > 2,000 chars


def _era_routes(pkg, granules, bodies, listing_extra=None):
    """Routes for one package: granules is a list of (id, class); bodies maps id -> bytes or None."""
    routes = {
        f"/packages/{pkg}/summary": ok({"packageId": pkg}),
        f"/packages/{pkg}/granules": ok({"granules": [
            {"granuleId": i, "granuleClass": c} for i, c in granules], "nextPage": None}),
    }
    for i, _ in granules:
        if bodies.get(i) is not None:
            routes[f"/packages/{pkg}/granules/{i}/summary"] = ok(
                {"download": {"htmLink": f"https://api.govinfo.gov/c/{i}"}})
            routes[f"/c/{i}"] = _resp(bodies[i])
    return routes


def test_prefers_largest_body_among_candidates(tmp_path):
    pkg = "CRECB-1873-pt1"
    routes = {"/published/1873-03-01/1873-03-31": page([pkg])}
    routes.update(_era_routes(pkg, [("G1", "SENATE"), ("G2", "SENATE"), ("G3", "SENATE")],
                              {"G1": b"<html>Prayer.</html>", "G2": BIG, "G3": b"<html>tiny</html>"}))
    m = rec.record_era(_gov(routes), "CRECB-1873", tmp_path)
    assert m["granules"] == ["G2"] and m["ok"] is True and m["warnings"] == []
    assert (tmp_path / "CRECB-1873" / "G2.htm").read_bytes() == BIG
    assert not (tmp_path / "CRECB-1873" / "G1.htm").exists()


def test_only_first_n_candidates_considered(tmp_path):
    pkg = "CRECB-1873-pt1"
    gr = [(f"G{i}", "SENATE") for i in range(1, 4)]
    routes = {"/published/1873-03-01/1873-03-31": page([pkg])}
    routes.update(_era_routes(pkg, gr, {"G1": b"<html>a</html>", "G2": b"<html>bb</html>", "G3": BIG}))
    m = rec.record_era(_gov(routes), "CRECB-1873", tmp_path, candidates=2)
    assert m["granules"] == ["G2"]


def test_warns_when_chosen_body_short_or_not_html(tmp_path, capsys):
    pkg = "CRECB-1873-pt1"
    routes = {"/published/1873-03-01/1873-03-31": page([pkg])}
    routes.update(_era_routes(pkg, [("G1", "SENATE")], {"G1": b"plain words only"}))
    m = rec.record_era(_gov(routes), "CRECB-1873", tmp_path)
    assert m["ok"] is True
    assert any("2,000" in w for w in m["warnings"]) and any("HTML" in w for w in m["warnings"])
    assert "WARNING" in capsys.readouterr().out


def test_failed_pick_prints_diagnostics_and_not_ok(tmp_path, capsys):
    pkg = "CRECB-1935-pt1"
    routes = {"/published/1935-03-01/1935-03-31": page([pkg])}
    routes.update(_era_routes(pkg, [("D1", "DAILYDIGEST"), ("S1", "SENATE")], {}))
    m = rec.record_era(_gov(routes), "CRECB-1935", tmp_path)
    out = capsys.readouterr().out
    assert m["ok"] is False and m["granules"] == []
    assert "['DAILYDIGEST', 'SENATE']" in out
    assert "['granuleClass', 'granuleId']" in out
    assert "listing count: 2" in out


def test_no_package_is_not_ok(tmp_path):
    gov = _gov({"/published/1873-03-01/1873-03-31": ok({"packages": [], "nextPage": None})})
    m = rec.record_era(gov, "CRECB-1873", tmp_path)
    assert m["ok"] is False and m["package"] is None


def test_record_era_no_html_link_is_not_ok(tmp_path, capsys):
    pkg = "CRECB-1873-pt1"
    routes = {"/published/1873-03-01/1873-03-31": page([pkg]),
              f"/packages/{pkg}/summary": ok({}),
              f"/packages/{pkg}/granules": ok({"granules": [{"granuleId": "G1", "granuleClass": "SENATE"}],
                                              "nextPage": None}),
              f"/packages/{pkg}/granules/G1/summary": ok({"download": {"pdfLink": "p"}})}
    m = rec.record_era(_gov(routes), "CRECB-1873", tmp_path)
    assert m["ok"] is False
    assert "no html/text link" in capsys.readouterr().out


def _empty_days(routes):
    for d in range(2, 32):
        routes[f"/published/2025-09-{d:02d}/2025-09-{d:02d}"] = ok({"packages": [], "nextPage": None})
    routes.setdefault("/published/2025-10-01/2025-10-01", ok({"packages": [], "nextPage": None}))


def test_crec_2025_members_and_pt2(tmp_path):
    pkg, pkg_b = "CREC-2025-09-01", "CREC-2025-09-02"
    routes = {"/published/2025-09-01/2025-09-30": page([pkg, pkg_b]),
              "/published/2025-09-02/2025-09-02": page([pkg_b])}
    routes.update(_era_routes(pkg, [("S1", "SENATE"), ("S2", "SENATE")], {"S1": b"<pre>x</pre>", "S2": BIG}))
    for gid in ("S1", "S2"):
        routes[f"/packages/{pkg}/granules/{gid}/summary"] = ok(
            {"members": [{"memberName": "X"}], "download": {"htmLink": f"https://api.govinfo.gov/c/{gid}"}})
    routes.update(_era_routes(pkg_b, [("CREC-2025-09-02-pt2-PgS1", "SENATE")],
                              {"CREC-2025-09-02-pt2-PgS1": BIG}))
    m = rec.record_era(_gov(routes), "CREC-2025", tmp_path)
    assert m["ok"] is True and m["granules"] == ["S2", "CREC-2025-09-02-pt2-PgS1"]
    assert (tmp_path / "CREC-2025" / "package-summary.pt2.json").is_file()


def test_crec_2025_missing_members_is_not_ok(tmp_path):
    pkg = "CREC-2025-09-01"
    routes = {"/published/2025-09-01/2025-09-30": page([pkg])}
    routes.update(_era_routes(pkg, [("S1", "SENATE")], {"S1": BIG}))
    _empty_days(routes)
    m = rec.record_era(_gov(routes), "CREC-2025", tmp_path)
    assert m["ok"] is False  # no Senate granule with members


def test_crec_2025_pt2_missing_is_still_ok(tmp_path):
    pkg = "CREC-2025-09-01"
    routes = {"/published/2025-09-01/2025-09-30": page([pkg])}
    routes.update(_era_routes(pkg, [("S1", "SENATE")], {"S1": BIG}))
    routes[f"/packages/{pkg}/granules/S1/summary"] = ok(
        {"members": [{"m": 1}], "download": {"htmLink": "https://api.govinfo.gov/c/S1"}})
    _empty_days(routes)
    m = rec.record_era(_gov(routes), "CREC-2025", tmp_path)
    assert m["ok"] is True and m["granules"] == ["S1"]


def test_main_exits_nonzero_when_an_era_recorded_nothing(tmp_path, monkeypatch, capsys):
    monkeypatch.setenv("GOVINFO_API_KEY", "k")
    monkeypatch.setattr(rec, "ERAS", {"CRECB-1873": rec.ERAS["CRECB-1873"]})
    gov = _gov({"/published/1873-03-01/1873-03-31": ok({"packages": [], "nextPage": None})})
    monkeypatch.setattr(rec, "GovInfo", lambda key: gov)
    assert rec.main(["--out", str(tmp_path)]) == 3
    assert "CRECB-1873" in capsys.readouterr().err


def test_main_zero_when_all_ok(tmp_path, monkeypatch):
    monkeypatch.setenv("GOVINFO_API_KEY", "k")
    monkeypatch.setattr(rec, "ERAS", {"CRECB-1873": rec.ERAS["CRECB-1873"]})
    pkg = "CRECB-1873-pt1"
    routes = {"/published/1873-03-01/1873-03-31": page([pkg])}
    routes.update(_era_routes(pkg, [("G1", "SENATE")], {"G1": BIG}))
    gov = _gov(routes)
    monkeypatch.setattr(rec, "GovInfo", lambda key: gov)
    assert rec.main(["--out", str(tmp_path)]) == 0


def test_missing_package_id_key_names_keys_present(tmp_path):
    gov = _gov({"/published/1873-03-01/1873-03-31": ok({"packages": [{"id": "x", "title": "t"}],
                                                       "nextPage": None})})
    with pytest.raises(SystemExit) as e:
        rec.first_package(gov, "CRECB", date(1873, 3, 1), date(1873, 3, 31))
    assert "packageId" in str(e.value) and "['id', 'title']" in str(e.value)


def test_missing_granule_id_key_names_keys_present(tmp_path):
    pkg = "CRECB-1873-pt1"
    routes = {"/published/1873-03-01/1873-03-31": page([pkg]),
              f"/packages/{pkg}/summary": ok({}),
              f"/packages/{pkg}/granules": ok({"granules": [{"id": "G1", "granuleClass": "SENATE"}],
                                              "nextPage": None})}
    with pytest.raises(SystemExit) as e:
        rec.record_era(_gov(routes), "CRECB-1873", tmp_path)
    assert "granuleId" in str(e.value) and "['granuleClass', 'id']" in str(e.value)


def test_scripts_runnable_from_repo_root_without_install():
    import subprocess

    root = SCRIPTS.parent
    for name in ("record_crec_fixtures", "crec_census"):
        r = subprocess.run([sys.executable, str(SCRIPTS / f"{name}.py"), "--help"], cwd=root,
                           env={"PATH": "/usr/bin:/bin", "HOME": str(root)},
                           capture_output=True, text=True)
        assert r.returncode == 0, r.stderr
        assert "GOVINFO_API_KEY" in r.stdout or "usage" in r.stdout


# -- census review fixes -------------------------------------------------
def test_sample_at_least_minimum():
    items = list(range(1000))
    s = census.sample_at_least(items, 10.0, 30)
    assert len(s) == 100
    s = census.sample_at_least(items, 1.0, 30)
    assert len(s) == 30 and s[0] == 0 and len(set(s)) == 30
    assert census.sample_at_least([1, 2, 3], 10.0, 30) == [1, 2, 3]
    assert census.sample_at_least([], 10.0, 30) == []


def _decade_routes(npkgs=100, granules_per=40):
    pkgs = [f"P{i}" for i in range(npkgs)]
    routes = {"/published/1990-01-01/1999-12-31": page(pkgs)}
    ids = [f"g{i}" for i in range(granules_per)]
    routes["/packages/P0/granules"] = ok({"granules": [{"granuleId": i} for i in ids], "nextPage": None})
    for i in ids:
        routes[f"/packages/P0/granules/{i}/summary"] = ok({"download": {"htmLink": f"https://api.govinfo.gov/c/{i}"}})
        routes[f"/c/{i}"] = _resp(b"x" * 600)
    return routes


def test_census_samples_granules_at_higher_rate_with_minimum():
    row = census.census_decade(_gov(_decade_routes()), census.Budget(1000), "CREC", 1990, 1999, 1.0,
                               granule_pct=10.0, min_sizes=30)
    # 40 granules in the one sampled package: 10% would be 4, minimum lifts it to 30
    assert row["sampled_packages"] == 1 and row["sizes"] == 30 and row["mean_bytes"] == 600
    assert row["granules"] == 4000 and row["partial"] is None
    table = census.format_table([row])
    assert "30" in table and "LOW" not in table


def test_census_flags_low_sample_rows():
    row = census.census_decade(_gov(_decade_routes(granules_per=5)), census.Budget(1000), "CREC", 1990, 1999,
                               1.0, granule_pct=10.0, min_sizes=30)
    assert row["sizes"] == 5
    assert "LOW" in census.format_table([row])


def test_census_budget_exceeded_returns_partial_row():
    row = census.census_decade(_gov(_decade_routes()), census.Budget(5), "CREC", 1990, 1999, 1.0,
                               granule_pct=10.0, min_sizes=30)
    assert row["partial"] and "max-requests" in row["partial"]
    assert row["packages"] == 100 and row["sampled_packages"] == 1
    assert row["sizes"] < 30


def test_census_govinfo_error_returns_partial_row():
    routes = _decade_routes()
    del routes["/packages/P0/granules"]  # 404 -> GovInfoError
    row = census.census_decade(_gov(routes), census.Budget(1000), "CREC", 1990, 1999, 1.0)
    assert row["partial"] and row["packages"] == 100


def test_total_line_names_partial_decade():
    ok_row = {"collection": "CRECB", "span": "1873-1879", "packages": 10, "granules": 5.0, "mean_bytes": 1.0,
              "words": 1.0, "passages": 1.0, "sampled_packages": 1, "sizes": 40, "partial": None}
    bad = dict(ok_row, collection="CREC", span="1990-1999", partial="reached --max-requests=5")
    table = census.format_table([ok_row, bad])
    total = [l for l in table.splitlines() if l.startswith("TOTAL")][0]
    assert "PARTIAL" in total and "CREC 1990-1999" in total
    assert "PARTIAL" not in [l for l in census.format_table([ok_row]).splitlines() if l.startswith("TOTAL")][0]


def test_census_main_exit_nonzero_on_partial(monkeypatch, capsys):
    monkeypatch.setenv("GOVINFO_API_KEY", "k")
    monkeypatch.setattr(census, "COLLECTIONS", (("CREC", 1990),))
    monkeypatch.setattr(census, "GovInfo", lambda key: _gov(_decade_routes()))
    assert census.main(["--last-year", "1999", "--max-requests", "5"]) == 2
    out = capsys.readouterr()
    assert "PARTIAL" in out.out


def test_census_main_zero_when_complete(monkeypatch):
    monkeypatch.setenv("GOVINFO_API_KEY", "k")
    monkeypatch.setattr(census, "COLLECTIONS", (("CREC", 1990),))
    monkeypatch.setattr(census, "GovInfo", lambda key: _gov(_decade_routes()))
    assert census.main(["--last-year", "1999"]) == 0


# -- fix round 2: shapes seen in the real govinfo listings ---------------
OLD_LISTING = [  # GPO-CRECB-1873-pt1-v1: every granule is CONTENT, chamber only in the title
    {"dateIssued": "1873-03-04", "granuleClass": "CONTENT", "granuleId": "GPO-CRECB-1873-pt1-v1-1",
     "granuleLink": "l", "title": "March 4, 1873"},
    {"dateIssued": "1873-03-04", "granuleClass": "CONTENT", "granuleId": "GPO-CRECB-1873-pt1-v1-1-1",
     "granuleLink": "l", "title": "Senate: March 4, 1873"},
    {"dateIssued": "1873-03-04", "granuleClass": "CONTENT", "granuleId": "GPO-CRECB-1873-pt1-v1-1-2",
     "granuleLink": "l", "title": "House of Representatives: March 4, 1873"},
    {"dateIssued": "1873-03-04", "granuleClass": "CONTENT", "granuleId": "GPO-CRECB-1873-pt1-v1-1-3",
     "granuleLink": "l", "title": "Extensions of Remarks: March 4, 1873"},
]


def test_section_of_old_content_granules_uses_title_prefix():
    assert [rec.section_of(g) for g in OLD_LISTING] == [None, "SENATE", "HOUSE", "EXTENSIONS"]
    assert rec.section_of({"granuleId": "x"}) is None
    assert rec.section_of({"granuleClass": "SENATE", "title": "Whatever"}) == "SENATE"


def test_pick_old_granule_skips_day_level_one():
    assert rec.pick_granule(OLD_LISTING, "SENATE")["granuleId"] == "GPO-CRECB-1873-pt1-v1-1-1"
    assert rec.pick_granule(OLD_LISTING, "HOUSE")["granuleId"] == "GPO-CRECB-1873-pt1-v1-1-2"
    assert rec.pick_granule(OLD_LISTING, None)["granuleId"] == "GPO-CRECB-1873-pt1-v1-1-1"


def test_is_senate_by_class_or_page_prefix_not_title():
    assert rec.is_senate({"granuleClass": "SENATE", "granuleId": "a"})
    assert rec.is_senate({"granuleClass": "HOUSE", "granuleId": "CREC-2025-09-23-pt1-PgS7609"})
    assert not rec.is_senate({"granuleClass": "HOUSE", "granuleId": "CREC-2025-09-23-pt1-PgH4491",
                              "title": "Senate"})


def test_choose_link_falls_back_to_htm_or_txt_named_keys():
    assert rec.choose_link({"pdfLink": "p", "otherHtmlLink": "h"}) == ("otherHtmlLink", "h")
    assert rec.choose_link({"pdfLink": "p", "fulltxtLink": "t"}) == ("fulltxtLink", "t")
    assert rec.choose_link({"pdfLink": "p", "txtPdfLink": "x"}) is None


def test_record_old_bound_volume_1873_picks_senate_by_title(tmp_path):
    pkg = "GPO-CRECB-1873-pt1-v1"
    routes = {"/published/1873-03-01/1873-03-31": page([pkg]),
              f"/packages/{pkg}/summary": ok({"packageId": pkg}),
              f"/packages/{pkg}/granules": ok({"granules": OLD_LISTING, "count": 4, "nextPage": None})}
    for g in OLD_LISTING:
        routes[f"/packages/{pkg}/granules/{g['granuleId']}/summary"] = ok(
            {"download": {"txtLink": f"https://api.govinfo.gov/c/{g['granuleId']}"}})
        routes[f"/c/{g['granuleId']}"] = _resp(BIG)
    m = rec.record_era(_gov(routes), "CRECB-1873", tmp_path)
    assert m["ok"] is True and m["granules"] == ["GPO-CRECB-1873-pt1-v1-1-1"]


def test_no_link_prints_download_keys_and_saves_summaries(tmp_path, capsys):
    pkg = "GPO-CRECB-1935-pt4-v79"
    listing = [{"granuleClass": "CONTENT", "granuleId": "GPO-CRECB-1935-pt4-v79-1-2",
                "title": "House of Representatives: March 13, 1935"}]
    routes = {"/published/1935-03-01/1935-03-31": page([pkg]),
              f"/packages/{pkg}/summary": ok({"packageId": pkg, "download": {"pdfLink": "p", "zipLink": "z"}}),
              f"/packages/{pkg}/granules": ok({"granules": listing, "nextPage": None}),
              f"/packages/{pkg}/granules/GPO-CRECB-1935-pt4-v79-1-2/summary": ok(
                  {"title": "t", "download": {"pdfLink": "p", "premisLink": "x"}})}
    m = rec.record_era(_gov(routes), "CRECB-1935", tmp_path)
    out = capsys.readouterr().out
    assert m["ok"] is False
    assert "['pdfLink', 'premisLink']" in out and "['pdfLink', 'zipLink']" in out
    assert (tmp_path / "CRECB-1935" / "GPO-CRECB-1935-pt4-v79-1-2.summary.json").is_file()


def test_package_level_text_link_saved_for_inspection(tmp_path):
    pkg = "GPO-CRECB-1935-pt4-v79"
    gid = "GPO-CRECB-1935-pt4-v79-1-2"
    routes = {"/published/1935-03-01/1935-03-31": page([pkg]),
              f"/packages/{pkg}/summary": ok({"download": {"txtLink": "https://api.govinfo.gov/c/pkg"}}),
              f"/packages/{pkg}/granules": ok({"granules": [
                  {"granuleClass": "CONTENT", "granuleId": gid, "title": "House of Representatives: x"}],
                  "nextPage": None}),
              f"/packages/{pkg}/granules/{gid}/summary": ok({"download": {"pdfLink": "p"}}),
              "/c/pkg": _resp(b"whole volume")}
    m = rec.record_era(_gov(routes), "CRECB-1935", tmp_path)
    assert m["ok"] is False
    assert (tmp_path / "CRECB-1935" / f"{pkg}.package.txt").read_bytes() == b"whole volume"


def test_crec_2025_tries_next_packages_and_senate_by_page_prefix(tmp_path, capsys):
    # real shape: first package's "Senate"-titled granule is class HOUSE, id -PgH
    p1, p2 = "CREC-2025-09-23", "CREC-2025-09-22"
    routes = {"/published/2025-09-01/2025-09-30": page([p1, p2])}
    routes[f"/packages/{p1}/summary"] = ok({"packageId": p1})
    routes[f"/packages/{p1}/granules"] = ok({"granules": [
        {"granuleId": "CREC-2025-09-23-pt1-PgD1", "granuleClass": "DAILYDIGEST", "title": "Daily Digest"},
        {"granuleId": "CREC-2025-09-23-pt1-PgH4491", "granuleClass": "HOUSE", "title": "Senate"},
        {"granuleId": "CREC-2025-09-23-pt1-PgE1", "granuleClass": "EXTENSIONS", "title": "E"}],
        "nextPage": None})
    sid = "CREC-2025-09-22-pt1-PgS7609"  # class missing: Senate by id
    routes[f"/packages/{p2}/summary"] = ok({"packageId": p2})
    routes[f"/packages/{p2}/granules"] = ok({"granules": [{"granuleId": sid, "title": "Senate"}],
                                             "nextPage": None})
    routes[f"/packages/{p2}/granules/{sid}/summary"] = ok(
        {"members": [{"memberName": "X"}], "download": {"htmLink": f"https://api.govinfo.gov/c/{sid}"}})
    routes[f"/c/{sid}"] = _resp(BIG)
    _empty_days(routes)
    m = rec.record_era(_gov(routes), "CREC-2025", tmp_path)
    assert m["ok"] is True and m["package"] == p2 and m["granules"] == [sid]
    assert "trying the next package" in capsys.readouterr().out


def test_crec_2025_gives_up_after_package_limit(tmp_path):
    pkgs = [f"CREC-2025-09-{d:02d}" for d in (23, 22, 19)]
    routes = {"/published/2025-09-01/2025-09-30": page(pkgs)}
    for p in pkgs:
        routes[f"/packages/{p}/summary"] = ok({})
        routes[f"/packages/{p}/granules"] = ok({"granules": [
            {"granuleId": f"{p}-pt1-PgH1", "granuleClass": "HOUSE"}], "nextPage": None})
    m = rec.record_era(_gov(routes), "CREC-2025", tmp_path, packages=2)
    assert m["ok"] is False and m["package"] == "CREC-2025-09-22"  # the 3rd package was never opened


def test_census_falls_back_to_htm_txt_keys_and_reports_unmatched():
    routes = _decade_routes(granules_per=4)
    routes["/packages/P0/granules/g0/summary"] = ok({"download": {"fulltxtLink": "https://api.govinfo.gov/c/g0"}})
    routes["/packages/P0/granules/g1/summary"] = ok({"download": {"pdfLink": "p", "premisLink": "x"}})
    row = census.census_decade(_gov(routes), census.Budget(1000), "CREC", 1990, 1999, 1.0,
                               granule_pct=10.0, min_sizes=30)
    assert row["sizes"] == 3  # g0 via fallback key, g2 and g3 via htmLink; g1 has none
    assert row["unmatched_keys"] == [("pdfLink", "premisLink")]


def test_census_main_prints_download_keys_when_none_match(monkeypatch, capsys):
    monkeypatch.setenv("GOVINFO_API_KEY", "k")
    monkeypatch.setattr(census, "COLLECTIONS", (("CREC", 1990),))
    routes = _decade_routes(granules_per=2)
    for i in ("g0", "g1"):
        routes[f"/packages/P0/granules/{i}/summary"] = ok({"download": {"pdfLink": "p"}})
    monkeypatch.setattr(census, "GovInfo", lambda key: _gov(routes))
    assert census.main(["--last-year", "1999"]) == 0
    out = capsys.readouterr().out
    assert "[('pdfLink',)]" in out and "0 sizes measured" in out


# -- fix round 3: pre-2000 bound granules offer only mods/pdf/premis/zip ---------------
import io  # noqa: E402
import json  # noqa: E402
import zipfile  # noqa: E402

from crecsearch.testing.fakes import make_pdf  # noqa: E402

OLD_PKG = "GPO-CRECB-1873-pt1-v1"
OLD_SENATE = ["GPO-CRECB-1873-pt1-v1-1-1", "GPO-CRECB-1873-pt1-v1-2-1"]
PAGE_WORDS = "Mr. SUMNER said " + "word " * 300  # ~1,500 chars a page
OLD_PDF = make_pdf([PAGE_WORDS + "one", PAGE_WORDS + "two"])


def _zip(members: dict) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for name, data in members.items():
            z.writestr(name, data)
    return buf.getvalue()


def _old_routes(pdfs: dict, zips: dict | None = None):
    """GPO-CRECB-1873 shape: two Senate granules whose summaries offer only mods/pdf/premis/zip."""
    zips = zips or {}
    listing = [{"granuleClass": "CONTENT", "granuleId": g, "title": f"Senate: March {i + 4}, 1873"}
               for i, g in enumerate(OLD_SENATE)]
    routes = {"/published/1873-03-01/1873-03-31": page([OLD_PKG]),
              f"/packages/{OLD_PKG}/summary": ok({"packageId": OLD_PKG, "download": {
                  "modsLink": "m", "pdfLink": "p", "premisLink": "x", "zipLink": "z"}}),
              f"/packages/{OLD_PKG}/granules": ok({"granules": listing, "nextPage": None})}
    for g in OLD_SENATE:
        routes[f"/packages/{OLD_PKG}/granules/{g}/summary"] = ok({"download": {
            "modsLink": f"https://api.govinfo.gov/mods/{g}", "pdfLink": f"https://api.govinfo.gov/pdf/{g}",
            "premisLink": f"https://api.govinfo.gov/premis/{g}", "zipLink": f"https://api.govinfo.gov/zip/{g}"}})
        if g in pdfs:
            routes[f"/pdf/{g}"] = _resp(pdfs[g])
        if g in zips:
            routes[f"/zip/{g}"] = _resp(zips[g])
    return routes


def _paths_called(gov):
    from urllib.parse import urlparse

    return [urlparse(c[0]).path for c in gov._transport.calls]


def test_pdf_only_granule_recorded_via_pdf_text(tmp_path):
    g0, g1 = OLD_SENATE
    small = make_pdf(["Prayer."])
    gov = _gov(_old_routes({g0: OLD_PDF, g1: small}))
    m = rec.record_era(gov, "CRECB-1873", tmp_path, try_zip=False)
    d = tmp_path / "CRECB-1873"
    assert m["ok"] is True and m["granules"] == [g0]
    text = (d / f"{g0}.pdf.txt").read_text(encoding="utf-8")
    assert text.count("\f") == 1 and "two" in text.split("\f")[1]
    assert (d / f"{g0}.pdf").read_bytes() == OLD_PDF  # under 2 MB: kept
    assert (d / f"{g0}.summary.json").is_file()
    assert m["link_keys"] == {g0: "pdfLink"} and m["extractors"] == {g0: "pypdf"}
    assert m["pdf_pages"] == {g0: 2} and m["pdf_saved"] == {g0: True}
    assert not any("HTML" in w for w in m["warnings"])  # extracted text is not expected to be HTML
    assert json.loads((d / "manifest.json").read_text())["pdf_pages"] == {g0: 2}
    assert not any(p.startswith("/zip/") for p in _paths_called(gov))


def test_large_pdf_not_saved_but_text_is(tmp_path, monkeypatch):
    monkeypatch.setattr(rec, "PDF_SAVE_MAX", 100)
    g0 = OLD_SENATE[0]
    m = rec.record_era(_gov(_old_routes({g0: OLD_PDF})), "CRECB-1873", tmp_path, try_zip=False)
    d = tmp_path / "CRECB-1873"
    assert m["ok"] is True and m["pdf_saved"] == {g0: False}
    assert not (d / f"{g0}.pdf").exists() and (d / f"{g0}.pdf.txt").is_file()


def test_zip_with_text_member_is_used(tmp_path):
    g0, g1 = OLD_SENATE
    z = _zip({f"{g0}/html/{g0}.htm": BIG, f"{g0}/pdf/{g0}.pdf": OLD_PDF, "mods.xml": b"<mods/>"})
    m = rec.record_era(_gov(_old_routes({}, {g0: z, g1: _zip({"mods.xml": b"<mods/>"})})),
                       "CRECB-1873", tmp_path, try_zip=True)
    d = tmp_path / "CRECB-1873"
    assert m["ok"] is True and m["granules"] == [g0]
    assert (d / f"{g0}.htm").read_bytes() == BIG
    assert m["link_keys"] == {g0: "zipLink"} and m["extractors"] == {g0: f"zip:{g0}/html/{g0}.htm"}


def test_zip_without_text_reuses_its_pdf_and_later_candidates_skip_zip(tmp_path, capsys):
    g0, g1 = OLD_SENATE
    z = _zip({f"{g0}/pdf/{g0}.pdf": OLD_PDF, "mods.xml": b"<mods/>"})
    gov = _gov(_old_routes({g1: make_pdf(["short"])}, {g0: z}))
    m = rec.record_era(gov, "CRECB-1873", tmp_path, try_zip=True)
    assert m["ok"] is True and m["granules"] == [g0]
    assert m["link_keys"] == {g0: "zipLink"} and m["extractors"] == {g0: f"zip:{g0}/pdf/{g0}.pdf+pypdf"}
    called = _paths_called(gov)
    assert f"/zip/{g0}" in called and f"/zip/{g1}" not in called  # one zip inspected per era
    assert f"/pdf/{g0}" not in called and f"/pdf/{g1}" in called
    assert "no .htm/.txt" in capsys.readouterr().out


def test_unreadable_pdf_candidate_skipped_with_message(tmp_path, capsys):
    g0, g1 = OLD_SENATE
    m = rec.record_era(_gov(_old_routes({g0: b"%PDF-1.4 broken", g1: OLD_PDF})), "CRECB-1873", tmp_path,
                       try_zip=False)
    assert m["ok"] is True and m["granules"] == [g1]
    assert "unreadable PDF" in capsys.readouterr().out


def test_no_usable_pdf_is_not_ok(tmp_path, capsys):
    m = rec.record_era(_gov(_old_routes({})), "CRECB-1873", tmp_path)  # zip and pdf 404
    assert m["ok"] is False
    out = capsys.readouterr().out
    assert "['modsLink', 'pdfLink', 'premisLink', 'zipLink']" in out


def test_main_zip_is_opt_in(tmp_path, monkeypatch):
    # M8: the volume zip (280 MB for 1873) is inspected only with --zip
    seen = []
    monkeypatch.setenv("GOVINFO_API_KEY", "k")
    monkeypatch.setattr(rec, "GovInfo", lambda key: None)
    monkeypatch.setattr(rec, "record_era", lambda gov, era, out, cand, try_zip=False: (
        seen.append(try_zip), {"ok": True})[1])
    assert rec.main(["--out", str(tmp_path)]) == 0
    assert rec.main(["--out", str(tmp_path), "--no-zip"]) == 0  # still accepted
    assert rec.main(["--out", str(tmp_path), "--zip"]) == 0
    n = len(rec.ERAS)
    assert seen == [False] * n + [False] * n + [True] * n
    import inspect
    assert inspect.signature(rec.record_era).parameters["try_zip"].default is False


# -- fix round 3: census estimates words from PDFs when no text link exists -------------
PDF_WORDS = 400
CENSUS_PDF = make_pdf(["word " * 200, "word " * 200])  # 400 words over two pages


def _pdf_decade_routes(granules_per=10, text_ids=(), pdf=CENSUS_PDF):
    """1990s decade, one sampled package; granules in text_ids have htmLink (600 B), the rest only pdf/zip."""
    routes = _decade_routes(granules_per=granules_per)
    for n in range(granules_per):
        i = f"g{n}"
        if i in text_ids:
            continue
        routes[f"/packages/P0/granules/{i}/summary"] = ok({"download": {
            "modsLink": "m", "pdfLink": f"https://api.govinfo.gov/pdf/{i}", "premisLink": "x", "zipLink": "z"}})
        routes[f"/pdf/{i}"] = _resp(pdf)
    return routes


def test_census_pdf_estimated_row_when_no_text_link():
    gov = _gov(_pdf_decade_routes())
    row = census.census_decade(gov, census.Budget(1000), "CRECB", 1990, 1999, 1.0, granule_pct=10.0,
                               min_sizes=30, pdf_per_decade=3)
    assert row["sizes"] == 0 and row["pdf_sizes"] == 3 and row["method"] == "pdf-estimated"
    assert sum(p.startswith("/pdf/") for p in _paths_called(gov)) == 3
    # 100 packages x 10 granules = 1,000 granules x 400 words
    assert row["granules"] == 1000 and row["words"] == pytest.approx(1000 * PDF_WORDS)
    table = census.format_table([row])
    assert "pdf-estimated" in table and "LOW" not in table


def test_census_mixed_decade_weights_text_and_pdf():
    gov = _gov(_pdf_decade_routes(granules_per=10, text_ids=("g0", "g1", "g2", "g3", "g4")))
    row = census.census_decade(gov, census.Budget(1000), "CRECB", 1990, 1999, 1.0, min_sizes=30,
                               pdf_per_decade=3)
    # half the granules: 600 B -> 100 words; half: 400 words from the PDFs -> mean 250 words
    assert row["sizes"] == 5 and row["pdf_sizes"] == 3
    assert row["words"] == pytest.approx(1000 * 250)


def test_census_pdf_per_decade_zero_keeps_old_behaviour():
    gov = _gov(_pdf_decade_routes())
    row = census.census_decade(gov, census.Budget(1000), "CRECB", 1990, 1999, 1.0, pdf_per_decade=0)
    assert row["pdf_sizes"] == 0 and row["method"] == "text" and row["words"] == 0
    assert not any(p.startswith("/pdf/") for p in _paths_called(gov))


def test_census_unreadable_or_missing_pdf_noted_not_partial():
    routes = _pdf_decade_routes(pdf=b"%PDF-1.4 broken")
    del routes["/pdf/g0"]  # 404
    row = census.census_decade(_gov(routes), census.Budget(1000), "CRECB", 1990, 1999, 1.0, pdf_per_decade=3)
    assert row["partial"] is None and row["pdf_sizes"] == 0 and row["pdf_failed"] == 3
    assert "3 PDFs failed" in census.format_table([row])


def test_census_pdf_requests_count_against_budget():
    # 1 published + 1 granules + 10 summaries = 12; the 13th request (first PDF) exceeds the cap
    row = census.census_decade(_gov(_pdf_decade_routes()), census.Budget(12), "CRECB", 1990, 1999, 1.0,
                               pdf_per_decade=3)
    assert row["partial"] and "max-requests" in row["partial"]


def test_census_main_pdf_per_decade_flag(monkeypatch, capsys):
    monkeypatch.setenv("GOVINFO_API_KEY", "k")
    monkeypatch.setattr(census, "COLLECTIONS", (("CRECB", 1990),))
    gov = _gov(_pdf_decade_routes())
    monkeypatch.setattr(census, "GovInfo", lambda key: gov)
    assert census.main(["--last-year", "1999", "--pdf-per-decade", "2"]) == 0
    assert sum(p.startswith("/pdf/") for p in _paths_called(gov)) == 2
    assert "pdf-estimated" in capsys.readouterr().out
