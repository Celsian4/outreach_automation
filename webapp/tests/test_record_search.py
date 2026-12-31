"""The Record search page: routes, tabs, kept lists and paging, export, settings (no model, no
network). The indexes, apps and clients are in conftest.py and webapp.testing."""
import html
import io
import re
import shutil
import threading
from dataclasses import replace
from datetime import date

import openpyxl
import pytest

from crecsearch.index import Index, swap_in
from crecsearch.testing import factories as f
from crecsearch.testing.fakes import FakeEmbedder
from webapp import db
from webapp import search as ws
from webapp.testing import (RECORD_DIMS as DIMS, TOPIC, XLSX, add_units, new_client, post, signed_in_client,
                            wool_unit)

NOT_YET = "The Record index isn't on this server yet. Run crecsearch sync from the Mac."
SCANNED = "Scanned text: check the page before quoting."
CARD = 'class="result"'


def build_index(home, *, scanned=False, tag=""):
    add_units(home, [wool_unit(tag, scanned=scanned)])


def results(c, **params):
    return c.get("/record/results", params={"q": "wool tariff", **params})


def headings(page: str) -> list[str]:
    """The results' headings, in the order shown."""
    return re.findall(r"HEADING \d+ OF \w+", "\n".join(re.findall(r"<h2[^>]*>(.*?)</h2>", page, re.S)))


def set_settings(c, **values):
    assert post(c, "/settings", **full_form(**values)).status_code == 303


def test_record_requires_login(make_app, indexed):
    c = new_client(make_app(indexed))
    for path in ("/record", "/record/results?q=wool", "/record/debate/x", "/record/more?q=wool"):
        r = c.get(path)
        assert r.status_code == 303 and r.headers["location"] == "/login"
    assert c.get("/record/export.xlsx?q=wool").status_code == 401


def test_form_page_and_header_link(rec):
    r = rec.get("/record")
    assert r.status_code == 200 and 'action="/record/results"' in r.text
    assert 'href="/record"' in r.text and "Record search" in r.text
    assert "1875" in r.text  # coverage


def test_results_show_citation_excerpt_and_links(rec):
    r = results(rec)
    assert r.status_code == 200
    assert "HEADING 0 OF U1" in r.text
    assert "166 Cong. Rec. S1 (daily ed. Mar. 4, 2020)" in r.text  # stored citation, verbatim
    assert "https://example.test/x.pdf" in r.text and "https://example.test/U1" in r.text
    assert "Senate" in r.text and "Feb. 3, 1875" in r.text and "43rd Cong., 2d Sess." in r.text
    assert "1 of 2 passages are on your topic" in r.text
    assert "Congressional Record (bound volumes" in r.text  # the source by its label, not its code name
    assert "Whole debate" in r.text and "Whole statute" not in r.text
    assert "<mark>wool</mark>" in r.text.lower() or "<mark>Wool</mark>" in r.text
    assert "<b>wool</b>" not in r.text and "&lt;b&gt;" in r.text  # excerpt text is escaped
    assert "/record/debate/" in r.text


def test_scanned_result_shows_label(make_app, record_home):
    build_index(record_home, scanned=True)
    c = signed_in_client(make_app(record_home))
    assert SCANNED in results(c).text


def test_unscanned_result_has_no_label(rec):
    assert SCANNED not in results(rec).text


def test_no_index_shows_message_not_500(rec_empty):
    for path in ("/record", "/record/results?q=wool", "/record/debate/x", "/record/export.xlsx?q=wool",
                 "/record/more?q=wool&start=25"):
        r = rec_empty.get(path)
        assert r.status_code == 200, path
        assert NOT_YET in html.unescape(r.text), path
    assert NOT_YET in html.unescape(rec_empty.get("/settings").text)


@pytest.mark.parametrize("name", ["index.db", "record.db"])
def test_corrupt_index_shows_message_not_500(make_app, record_home, name):
    record_home.mkdir(parents=True)
    (record_home / name).write_bytes(b"this is not a database" * 100)
    c = signed_in_client(make_app(record_home))
    for path in ("/record", "/record/results?q=wool"):
        r = c.get(path)
        assert r.status_code == 200 and NOT_YET in html.unescape(r.text)


def test_index_swapped_mid_request_no_500(make_app, indexed, tmp_path):
    new_dir = tmp_path / "data" / "record" / "incoming"
    build_index(new_dir, tag="B")

    class Swapper(FakeEmbedder):
        done = False

        def query(self, text):
            if not Swapper.done:  # the sync swaps the index while this search is running
                Swapper.done = True
                swap_in(new_dir, indexed)
            return super().query(text)

    c = signed_in_client(make_app(indexed, lambda model, dims: Swapper(DIMS)))
    r = results(c)
    assert r.status_code == 200 and "HEADING 0 OF U1" in r.text and Swapper.done
    assert "HEADING 0 OF U1B" in results(c).text  # the next search sees the new index


def test_export_xlsx_columns_and_rows(rec):
    r = rec.get("/record/export.xlsx", params={"q": "wool tariff"})
    assert r.status_code == 200 and r.headers["content-type"].startswith(XLSX)
    assert r.headers["content-disposition"] == 'attachment; filename="record-search-2026-12-03.xlsx"'
    ws = openpyxl.load_workbook(io.BytesIO(r.content)).active
    rows = list(ws.iter_rows(values_only=True))
    assert rows[0] == ("Citation", "Heading", "Date", "Chamber", "Source", "Excerpt", "PDF link",
                       "govinfo link")
    assert len(rows) >= 2
    cit, heading, day, chamber, source, excerpt, pdf, gov = rows[1]
    assert cit.startswith("166 Cong. Rec. S1") and heading == "HEADING 0 OF U1"
    assert day == "1875-02-03" and chamber == "Senate" and source == "CRECB-digital"
    assert "wool" in excerpt and pdf == "https://example.test/x.pdf" and gov == "https://example.test/U1"


def build_hostile_index(home):
    u = f.unit("UH", source="CRECB-digital", day=date(1875, 2, 3), edition="bound", chamber="senate")
    add_units(home, [f.unit_with(u, ["=HYPERLINK(\"http://evil.test\",\"wool\") wool tariff"],
                                 ["=1+1 wool\x0c tariff"])])


def test_export_cells_are_text_not_formulas(make_app, record_home):
    build_hostile_index(record_home)
    c = signed_in_client(make_app(record_home))
    r = c.get("/record/export.xlsx", params={"q": "wool tariff"})
    assert r.status_code == 200
    ws = openpyxl.load_workbook(io.BytesIO(r.content)).active
    cells = [c for row in ws.iter_rows(min_row=2) for c in row]
    hostile = [c for c in cells if isinstance(c.value, str) and c.value.startswith(("=", "+", "-", "@"))]
    assert hostile, "fixture must have text starting with a formula character"
    assert all(c.data_type in ("s", "inlineStr") for c in hostile)
    assert all(c.data_type != "f" for c in cells)
    assert any("\x0c" not in c.value and "wool" in c.value for c in cells if isinstance(c.value, str))


def test_copy_citations_text_present(rec):
    page = results(rec).text
    m = re.search(r'<pre id="citations"[^>]*>(.*?)</pre>', page, re.S)
    assert m, page
    lines = html.unescape(m.group(1)).strip().splitlines()
    assert lines and all(l.startswith("166 Cong. Rec.") for l in lines)
    assert 'id="copy-citations"' in page and "/static/record.js" in page


def test_query_longer_than_2000_chars_rejected_with_message(rec):
    r = results(rec, q="wool " * 500)
    assert r.status_code == 400 and "2,000" in r.text
    assert rec.get("/record/export.xlsx", params={"q": "a" * 2001}).status_code == 400


def test_empty_query_shows_form_with_message(rec):
    r = results(rec, q="  ")
    assert r.status_code == 200 and "Enter a topic" in r.text


def test_odd_queries_and_bad_filters_are_not_500(rec):
    for q in ['"', "*", "AND", "NEAR(", "(((", "§ 1983", "42 U.S.C.", "😀", "a b c"]:
        assert results(rec, q=q).status_code == 200, q
    assert results(rec, **{"from": "abc"}).status_code == 400
    assert results(rec, chamber="bogus").status_code == 400
    assert results(rec, **{"from": "1870", "to": "1880", "chamber": "senate",
                           "source": "CRECB-digital"}).status_code == 200
    assert "HEADING" not in results(rec, chamber="house").text


def test_slow_search_note(rec, monkeypatch):
    set_settings(rec, search_slow_ms="100")
    real = ws.search_mod.rank

    def slow(*a, **k):
        ranking = real(*a, **k)
        return replace(ranking, timings=replace(ranking.timings, scan=4200.0))

    with monkeypatch.context() as m:
        m.setattr(ws.search_mod, "rank", slow)
        page = results(rec).text
        assert "This search took 4.2 seconds." in page and "meaning 4.2 s" in page
    assert "This search took" not in results(rec).text  # the same search again: from the kept list
    assert "This search took" not in results(rec, q="nothing relevant").text  # a quick one


def test_debate_page_shows_all_passages(rec):
    page = results(rec).text
    path = re.search(r'href="(/record/debate/[^"?#]+)', page).group(1)
    r = rec.get(path, params={"q": "wool"})
    assert r.status_code == 200 and "other words entirely here" in r.text and "wool" in r.text
    assert rec.get("/record/debate/nope").status_code == 404


def test_embedder_built_once_lazily(make_app, indexed):
    made = []

    def factory(model, dims):
        made.append((model, dims))
        return FakeEmbedder(DIMS)

    c = signed_in_client(make_app(indexed, factory))
    c.get("/record")
    assert made == []
    results(c)
    results(c, q="nothing relevant")
    assert len(made) == 1 and made[0][1] == 256 and made[0][0]


def test_embedder_failure_is_a_message_not_500(make_app, indexed):
    def factory(model, dims):
        raise RuntimeError("model missing")

    c = signed_in_client(make_app(indexed, factory))
    r = results(c)
    assert r.status_code == 503 and "search model" in r.text
    assert c.get("/record/more", params={"q": "wool"}).status_code == 503


# --- settings -------------------------------------------------------------------------------

def full_form(**kw):
    form = {k: db.DEFAULTS[k] for k in db.DEFAULTS}
    form.update(kw)
    return form


def test_search_settings_editable_and_validated(rec, data_dir):
    page = rec.get("/settings").text
    for name in ("search_meaning_pct", "search_candidates", "search_results", "search_focus_pct",
                 "search_match_threshold_pct", "search_year_from", "search_slow_ms", "update_hour"):
        assert f'name="{name}"' in page
    assert post(rec, "/settings", **full_form(search_meaning_pct="0", search_focus_pct="0",
                                              update_hour="0")).status_code == 303
    conn = db.connect(db.db_path(data_dir))
    assert db.get_setting(conn, "search_meaning_pct") == "0"
    conn.close()
    bad = [("search_meaning_pct", "101"), ("search_meaning_pct", "-1"), ("search_candidates", "0"),
           ("search_candidates", "10001"), ("search_results", "0"), ("search_results", "201"),
           ("search_focus_pct", "101"), ("search_match_threshold_pct", "0"),
           ("search_match_threshold_pct", "101"), ("search_year_from", "-1"),
           ("search_year_from", "2101"), ("search_slow_ms", "99"), ("update_hour", "24"),
           ("search_results", "x")]
    for name, value in bad:
        assert post(rec, "/settings", **full_form(**{name: value})).status_code == 400, (name, value)
    assert post(rec, "/settings", **full_form(search_year_from="1789", update_hour="23",
                                              search_match_threshold_pct="100")).status_code == 303


def test_neighbors_together_is_a_setting_and_a_changed_one_searches_again(rec, monkeypatch):
    asked = []
    real = ws.search_mod.rank
    monkeypatch.setattr(ws.search_mod, "rank", lambda *a, settings, **kw: asked.append(settings) or real(*a, settings=settings, **kw))
    assert "neighboring passages also scored together" in rec.get("/settings").text
    results(rec, q="wool tariff")
    results(rec, q="wool tariff")                                  # the kept list answers
    assert {(s.run_length, s.run_weight_pct) for s in asked} == {(1, 50)}
    for values in ({"search_run_length": "3"}, {"search_run_length": "3", "search_run_weight_pct": "80"}):
        asked.clear()
        set_settings(rec, **values)
        results(rec, q="wool tariff")
        assert {(s.run_length, s.run_weight_pct) for s in asked} == {(3, int(values.get("search_run_weight_pct", 50)))}
    for bad in ({"search_run_length": "0"}, {"search_run_length": "11"}, {"search_run_weight_pct": "101"}):
        assert post(rec, "/settings", **full_form(**bad)).status_code == 400, bad


def test_search_settings_change_results(rec):
    both = "wool tariff nothing relevant"
    assert results(rec, q=both).text.count(CARD) == 2
    set_settings(rec, search_results="1")
    assert results(rec, q=both).text.count(CARD) == 1


def test_index_settings_shown_read_only(rec):
    page = rec.get("/settings").text
    assert "Record index (change with crecsearch config on the Mac)" in page
    assert "passage_words" in page and "300" in page and 'name="passage_words"' not in page
    assert 'name="dims"' not in page
    assert "embed_dtype" in page and "auto" in page and 'name="embed_batch"' not in page


# --- robustness -----------------------------------------------------------------------------

def test_unexpected_search_error_is_friendly_page_and_logged(rec, monkeypatch, caplog):
    def boom(*a, **k):
        raise RuntimeError("secret internals")

    monkeypatch.setattr(ws.search_mod, "rank", boom)
    c = rec
    with caplog.at_level("ERROR", logger="webapp"):
        r = results(c)
    assert r.status_code == 500 and "secret internals" not in r.text and "Traceback" not in r.text
    assert ws.SEARCH_FAILED in html.unescape(r.text)
    assert "secret internals" in caplog.text


def test_database_error_during_search_is_not_indexed_message(rec, monkeypatch):
    import sqlite3

    def boom(*a, **k):
        raise sqlite3.DatabaseError("malformed")

    monkeypatch.setattr(ws.search_mod, "rank", boom)
    r = results(rec)
    assert r.status_code == 200 and NOT_YET in html.unescape(r.text)


def test_database_error_in_coverage_is_not_indexed_message(rec, monkeypatch):
    import sqlite3
    monkeypatch.setattr(Index, "coverage", lambda self: (_ for _ in ()).throw(sqlite3.DatabaseError("bad")))
    r = rec.get("/record")
    assert r.status_code == 200 and NOT_YET in html.unescape(r.text)


def test_not_indexed_page_still_has_the_form(rec_empty):
    page = rec_empty.get("/record").text
    assert 'name="q"' in page and 'name="chamber"' in page and 'action="/record/results"' in page


def test_embedder_queries_are_serialised(make_app, indexed):
    state = {"in": 0, "max": 0}
    guard = threading.Lock()

    class Spy(FakeEmbedder):
        def query(self, text):
            with guard:
                state["in"] += 1
                state["max"] = max(state["max"], state["in"])
            import time
            time.sleep(0.05)
            with guard:
                state["in"] -= 1
            return super().query(text)

    c = signed_in_client(make_app(indexed, lambda m, d: Spy(DIMS)))
    ts = [threading.Thread(target=lambda n=n: results(c, q=f"wool tariff {n}")) for n in range(4)]
    [t.start() for t in ts]
    [t.join() for t in ts]
    assert state["max"] == 1


def test_model_failure_logged_and_cached_for_a_minute(make_app, indexed, caplog):
    calls = []

    def factory(model, dims):
        calls.append(1)
        raise RuntimeError("model missing")

    c = signed_in_client(make_app(indexed, factory))
    with caplog.at_level("ERROR", logger="webapp"):
        assert results(c).status_code == 503
        assert results(c).status_code == 503
    assert len(calls) == 1 and "model missing" in caplog.text


def test_model_not_installed_says_so_and_stays_cached(make_app, indexed):
    from crecsearch.embed import ModelNotInstalled
    from webapp.search import MODEL_NOT_INSTALLED
    calls = []

    def factory(model, dims):
        calls.append(1)
        raise ModelNotInstalled(model)

    c = signed_in_client(make_app(indexed, factory))
    for _ in range(2):
        r = results(c)
        assert r.status_code == 503
        assert "Search model not installed" in html.unescape(r.text)
        assert MODEL_NOT_INSTALLED in html.unescape(r.text)
    assert len(calls) == 1


def test_dims_mismatch_message_is_fixed_text(make_app, indexed):
    c = signed_in_client(make_app(indexed, lambda m, d: FakeEmbedder(DIMS + 1)))
    r = results(c)
    assert r.status_code == 503 and "doesn't match the index" in html.unescape(r.text)
    assert "expected" not in r.text.lower() and "shape" not in r.text.lower()


def test_query_embedder_loads_the_index_model_revision():
    # I4: the server embeds queries with the exact model revision the Mac built the index with
    from webapp.search import _Embedders

    class Ix:
        def __init__(self, revision):
            self.values = {"model": "google/embeddinggemma-2", "dims": "8", "model_revision": revision}

        def setting(self, name):
            return self.values[name]

    calls = []

    def factory(model, dims, **kw):
        calls.append((model, dims, kw))
        return FakeEmbedder(8)
    e = _Embedders(factory)
    e.get(Ix(""))
    e.get(Ix(""))
    e.get(Ix("0123abc"))
    assert calls == [("google/embeddinggemma-2", 8, {}),
                     ("google/embeddinggemma-2", 8, {"revision": "0123abc"})]


# --- tabs: each group of sources is ranked alone ------------------------------------------

def test_debates_and_statutes_are_two_tabs_each_ranked_alone(rec_both, count_ranks):
    page = results(rec_both).text
    assert 'role="tablist"' in page
    tabs = re.findall(r'<a role="tab"[^>]*href="([^"]+)"[^>]*aria-selected="(true|false)"[^>]*>\s*([^<]+?)\s*<', page)
    assert [(label, selected) for _, selected, label in tabs] == [("Debates", "true"), ("Statutes at Large", "false")]
    assert "tab=debates" in tabs[0][0] and "tab=statutes-at-large" in html.unescape(tabs[1][0])
    assert {"HEADING 0 OF U1", "HEADING 0 OF G1"} <= set(headings(page))
    assert not [h for h in headings(page) if h.endswith(("S1", "S2"))]  # no statute among the debates
    statutes = results(rec_both, tab="statutes-at-large").text
    assert headings(statutes) == ["HEADING 0 OF S1"] and "1. HEADING 0 OF S1" in statutes
    assert "Whole statute" in statutes and "Whole debate" not in statutes
    assert "Statutes at Large" in statutes and "Public laws" in statutes
    assert count_ranks() == 2  # one ranking per group, kept for the second page


def test_one_query_embedding_serves_every_group(make_app, record_home):
    from webapp.testing import globe_unit, statute_units

    add_units(record_home, [wool_unit(), globe_unit(), *statute_units()])
    asked = []

    class Spy(FakeEmbedder):
        def query(self, text):
            asked.append(text)
            return super().query(text)

    c = signed_in_client(make_app(record_home, lambda model, dims: Spy(DIMS)))
    assert results(c).status_code == 200 and asked == ["wool tariff"]


def test_one_group_means_no_tabs(rec):
    assert 'role="tablist"' not in results(rec).text


def test_a_tab_with_nothing_is_skipped_at_first_and_says_so_when_opened(rec_both):
    words = {"q": "relief merchant", "kind": "private-law", "mix": "0"}  # exact words only
    page = results(rec_both, **words).text
    assert headings(page) == ["HEADING 0 OF S2"]  # no debate has those words: the Statutes tab opens
    empty = results(rec_both, tab="debates", **words).text
    assert headings(empty) == [] and "Nothing matched" in empty and 'role="tablist"' in empty
    assert headings(results(rec_both, tab="no-such-tab").text)[0] in ("HEADING 0 OF U1", "HEADING 0 OF G1")


def test_choosing_sources_narrows_the_groups(rec_both):
    only_globe = results(rec_both, source="globe").text
    assert headings(only_globe) == ["HEADING 0 OF G1"] and 'role="tablist"' not in only_globe
    two = rec_both.get("/record/results", params=[("q", "wool tariff"), ("source", "globe"), ("source", "statutes")]).text
    assert 'role="tablist"' in two and "HEADING 0 OF U1" not in two
    assert headings(results(rec_both, source="not-a-source").text)  # an unknown name: as if none were given


def test_default_sources_setting(rec_both):
    set_settings(rec_both, search_default_sources="globe,gone-source")
    assert headings(results(rec_both).text) == ["HEADING 0 OF G1"]
    assert "HEADING 0 OF U1" in results(rec_both, source="CRECB-digital").text  # the address wins


# --- the kept list: paging without searching again ----------------------------------------

def test_show_the_next_results_come_from_the_kept_list(rec_many, count_ranks):
    first = results(rec_many)
    assert first.text.count(CARD) == 25 and "1 to 25 of 30 matches" in first.text
    more = rec_many.get("/record/more", params={"q": "wool tariff", "start": "25"})
    assert more.status_code == 200 and more.text.count(CARD) == 5 and more.headers["X-Record-Total"] == "30"
    assert "<html" not in more.text and re.search(r'id="result-26"', more.text) and "26. HEADING" in more.text
    assert set(headings(first.text)).isdisjoint(headings(more.text))
    assert count_ranks() == 1  # ranked once, not again for "more"


def test_shown_in_the_address_restores_the_list(rec_many):
    page = results(rec_many, shown="50").text
    assert page.count(CARD) == 30 and "1 to 30 of 30 matches" in page
    assert results(rec_many, shown="26").text.count(CARD) == 26


def test_most_results_kept_setting_caps_the_list(rec_many):
    set_settings(rec_many, search_keep="12", search_results="10")
    page = results(rec_many).text
    assert page.count(CARD) == 10 and "1 to 10 of the 12 best matches" in page
    assert results(rec_many, shown="999").text.count(CARD) == 12
    more = rec_many.get("/record/more", params={"q": "wool tariff", "start": "10"})
    assert more.text.count(CARD) == 2 and more.headers["X-Record-Total"] == "12"


def test_results_at_a_time_in_the_address(rec_many):
    page = results(rec_many, per="5").text
    assert page.count(CARD) == 5 and "1 to 5 of 30 matches" in page
    more = rec_many.get("/record/more", params={"q": "wool tariff", "per": "5", "start": "5"})
    assert more.text.count(CARD) == 5 and 'id="result-6"' in more.text


@pytest.mark.parametrize("params", [{"shown": "x"}, {"shown": "-5"}, {"shown": "0"}, {"per": "0"}, {"per": "abc"},
                                    {"per": "9999"}, {"mix": "200"}, {"mix": "x"}, {"mix": "-5"}, {"idx": "maybe"},
                                    {"tab": "<b>"}, {"kind": "no-such-kind"}])
def test_odd_numbers_in_the_address_do_not_error(rec_many, params):
    r = results(rec_many, **params)
    assert r.status_code == 200 and r.text.count(CARD) == 25, params


@pytest.mark.parametrize("start, cards", [("abc", 0), ("99999", 0), ("-3", 0), ("30", 0), ("29", 1), ("", 0)])
def test_odd_starts_give_an_empty_fragment(rec_many, start, cards):
    r = rec_many.get("/record/more", params={"q": "wool tariff", "start": start})
    assert r.status_code == 200 and r.text.count(CARD) == cards and r.headers["X-Record-Total"] == "30"


def test_a_forgotten_list_is_ranked_again(rec_many, count_ranks):
    set_settings(rec_many, search_kept_lists="1")
    results(rec_many)
    results(rec_many, q="duties question")  # pushes the first search's list out
    assert count_ranks() == 2
    more = rec_many.get("/record/more", params={"q": "wool tariff", "start": "25"})
    assert more.text.count(CARD) == 5 and count_ranks() == 3


def test_a_change_of_ranking_settings_is_a_new_search(rec_many, count_ranks):
    results(rec_many)
    set_settings(rec_many, search_focus_pct="10")
    results(rec_many)
    assert count_ranks() == 2
    results(rec_many, mix="35")
    results(rec_many, **{"from": "1880"})
    assert count_ranks() == 4
    results(rec_many, per="50", shown="50")  # how many are shown is not a new search
    assert count_ranks() == 4


def test_a_replaced_index_never_serves_the_old_list(make_app, record_home, tmp_path):
    build_index(record_home)
    c = signed_in_client(make_app(record_home))
    assert headings(results(c).text) == ["HEADING 0 OF U1", "HEADING 1 OF U1"]
    incoming = tmp_path / "data" / "record" / "incoming"
    build_index(incoming, tag="B")
    swap_in(incoming, record_home)
    assert headings(results(c).text) == ["HEADING 0 OF U1B", "HEADING 1 OF U1B"]
    more = c.get("/record/more", params={"q": "wool tariff", "start": "0"})
    assert headings(more.text) == ["HEADING 0 OF U1B", "HEADING 1 OF U1B"]


def test_index_gone_while_running_says_so(rec, record_home):
    assert headings(results(rec).text)
    shutil.rmtree(record_home)
    for path in ("/record/results?q=wool+tariff", "/record", "/record/more?q=wool+tariff&start=0"):
        r = rec.get(path)
        assert r.status_code == 200 and NOT_YET in html.unescape(r.text) and CARD not in r.text, path


def test_two_searches_at_once_both_answer(rec):
    asks = [("wool tariff", "HEADING 0 OF U1"), ("nothing relevant", "HEADING 1 OF U1")] * 4
    got = {}

    def ask(n, q):
        got[n] = headings(results(rec, q=q).text)

    threads = [threading.Thread(target=ask, args=(n, q)) for n, (q, _) in enumerate(asks)]
    [t.start() for t in threads]
    [t.join() for t in threads]
    assert [got[n][0] for n in range(len(asks))] == [first for _, first in asks]


# --- filters -------------------------------------------------------------------------------

def test_chamber_switch_lists_only_chambers_present(rec_both, site_for):
    page = site_for([wool_unit()]).get("/record").text
    assert re.search(r'name="chamber" value=""[^>]*checked', page)
    assert 'name="chamber" value="senate"' in page and 'name="chamber" value="house"' not in page
    assert "Extensions" not in page
    both = rec_both.get("/record").text  # the Globe unit is a House one; kinds of statute are not chambers
    assert 'name="chamber" value="house"' in both and 'name="chamber" value="public-law"' not in both


def test_chamber_applies_to_debates_only(rec_both):
    assert headings(results(rec_both, chamber="house").text) == ["HEADING 0 OF G1"]
    assert headings(results(rec_both, chamber="house", tab="statutes-at-large").text) == ["HEADING 0 OF S1"]
    assert headings(results(rec_both, chamber="extensions", tab="debates").text) == []  # no such debates
    assert 'role="tablist"' in results(rec_both, chamber="extensions", tab="debates").text


def test_a_chamber_the_debates_do_not_have_is_not_ranked(rec_both, count_ranks):
    # the index knows it has no such debates: the Debates tab is empty without a search of them
    page = results(rec_both, chamber="extensions", tab="debates").text
    assert headings(page) == [] and 'role="tablist"' in page
    assert count_ranks() == 1                       # the Statutes alone
    assert headings(results(rec_both, chamber="extensions", tab="statutes-at-large").text) == ["HEADING 0 OF S1"]
    assert count_ranks() == 1                       # and both lists were kept
    assert headings(results(rec_both, chamber="house").text) == ["HEADING 0 OF G1"]     # a chamber they do have
    assert count_ranks() == 3


def test_years_in_either_order(rec_both):
    assert headings(results(rec_both, **{"from": "1860", "to": "1870"}).text) == ["HEADING 0 OF G1"]
    assert headings(results(rec_both, **{"from": "1870", "to": "1860"}).text) == ["HEADING 0 OF G1"]


def test_private_laws_hidden_unless_ticked_or_set(rec_both):
    def statutes(**params):
        return headings(results(rec_both, tab="statutes-at-large", **params).text)

    assert statutes() == ["HEADING 0 OF S1"]
    assert statutes(kind="private-law") == ["HEADING 0 OF S2"]
    both = rec_both.get("/record/results", params=[("q", "wool tariff"), ("tab", "statutes-at-large"),
                                                   ("kind", "public-law"), ("kind", "private-law")]).text
    assert set(headings(both)) == {"HEADING 0 OF S1", "HEADING 0 OF S2"}
    set_settings(rec_both, search_private_laws="1")
    assert set(statutes()) == {"HEADING 0 OF S1", "HEADING 0 OF S2"}
    form = rec_both.get("/record").text
    assert re.search(r'name="kind" value="private-law"[^>]*checked', form)


def test_kinds_of_statute_on_the_form(rec_both, site_for):
    form = rec_both.get("/record").text
    assert re.search(r'name="kind" value="public-law"[^>]*checked', form)
    assert 'name="kind" value="private-law"' in form
    assert not re.search(r'name="kind" value="private-law"[^>]*checked', form)
    assert "Private laws" in form and "All but private laws" in form
    assert 'name="kind"' not in site_for([wool_unit()]).get("/record").text  # no Statutes: no menu


def test_hide_index_pages_default_and_switch(rec_globe_paddle):
    def got(*idx):
        params = [("q", "wool tariff bill")] + [("idx", v) for v in idx]
        return set(headings(rec_globe_paddle.get("/record/results", params=params).text))

    assert "HEADING 0 OF P2" not in got() and "HEADING 0 OF P1" in got()
    assert "HEADING 0 OF P2" in got("0")
    assert "HEADING 0 OF P2" not in got("0", "1")  # the form sends 0, then 1 when the box is ticked
    set_settings(rec_globe_paddle, search_hide_index_pages="0")
    assert "HEADING 0 OF P2" in got() and "HEADING 0 OF P2" not in got("1")


def test_hide_index_pages_is_offered_only_when_a_source_has_them(rec_globe_paddle, site_for):
    page = rec_globe_paddle.get("/record").text
    assert re.search(r'name="idx" value="0".*name="idx" value="1"[^>]*checked', page, re.S)
    assert 'name="idx"' not in site_for([wool_unit()]).get("/record").text


def test_mix_zero_never_calls_the_model(make_app, indexed):
    def factory(model, dims):
        raise AssertionError("the model is not needed for exact words only")

    c = signed_in_client(make_app(indexed, factory))
    page = results(c, mix="0")
    assert page.status_code == 200 and headings(page.text) == ["HEADING 0 OF U1"]
    assert re.search(r"Took \d+\.\d s: exact words \d+\.\d s, ranking", page.text)
    assert results(c, mix="5").status_code == 503


def test_mix_is_rounded_to_the_nearest_five_and_shown(rec):
    page = results(rec, mix="33").text
    assert "Meaning 0.35, exact words 0.65" in page
    assert "Meaning 0.70, exact words 0.30" in results(rec).text


# --- what a result shows -------------------------------------------------------------------

def test_step_times_are_on_the_page(rec):
    page = results(rec).text
    assert re.search(r"Took \d+\.\d s: reading your words \d+\.\d s, meaning \d+\.\d s, looking up matches \d+\.\d s, "
                     r"exact words \d+\.\d s, ranking \d+\.\d s, opening results \d+\.\d s\.", page)
    again = results(rec).text
    assert re.search(r"Took \d+\.\d s, from the ranked list kept for this search\.", again)


def test_results_line_wording(rec):
    one = results(rec, mix="0").text  # exact words only: the other debate has none of them
    assert "<strong id=\"results-line\">1 match</strong>" in one and "1 to 1" not in one
    assert "1 to 2 of 2 matches" in results(rec).text
    none = results(rec, q="zebra", mix="0").text
    assert "Nothing matched" in none and CARD not in none and "Took" in none and 'id="copy-citations"' not in none


def test_excerpt_and_passages_settings(rec_long):
    def quotes(page):
        found = re.findall(r"<blockquote[^>]*>(.*?)</blockquote>", page, re.S)
        return found, [html.unescape(re.sub(r"<[^>]+>", "", q)).strip() for q in found]

    page = results(rec_long).text
    marked, plain = quotes(page)
    assert len(plain) == 1 and 250 < len(plain[0]) <= 300 + 2 and plain[0].endswith("…")
    assert "<mark>wool</mark>" in marked[0] and "<mark>tariff</mark>" in marked[0]
    assert "3 of 3 passages are on your topic" in page
    set_settings(rec_long, search_passages="3", search_excerpt_chars="80")
    assert len(quotes(results(rec_long).text)[1]) == 1     # three passages in a row: one text (test_record_joined)
    set_settings(rec_long, search_passages="3", search_excerpt_chars="80", search_join_passages="0")
    marked, plain = quotes(results(rec_long).text)
    assert len(plain) == 3 and all(len(text) <= 82 and text.endswith("…") for text in plain)
    assert all("<mark>wool</mark>" in q for q in marked)
    cut_at_start = sorted(text.startswith("…") for text in plain)
    assert cut_at_start == [False, True, True]  # a passage's own start is not marked as cut
    assert [text for text in plain if text.startswith("wool tariff opening words")]


def test_each_passage_carries_what_the_page_pane_needs(rec):
    page = results(rec).text
    m = re.search(r'<button[^>]*class="see-page"[^>]*>', page)
    assert m and 'data-passage="U1-d0-p0"' in m.group(0)
    assert 'data-citation="166 Cong. Rec. S1 (daily ed. Mar. 4, 2020)"' in m.group(0)


def test_export_covers_what_is_shown(rec_many):
    def rows(**params):
        r = rec_many.get("/record/export.xlsx", params={"q": "wool tariff", **params})
        assert r.status_code == 200
        return list(openpyxl.load_workbook(io.BytesIO(r.content)).active.iter_rows(values_only=True))[1:]

    assert len(rows()) == 25 and len(rows(shown="50")) == 30 and len(rows(per="5")) == 5
    page = results(rec_many, shown="50").text
    assert re.search(r'href="/record/export\.xlsx\?[^"]*shown=50', page)


def test_export_and_citations_are_the_open_tabs(rec_both):
    r = rec_both.get("/record/export.xlsx", params={"q": "wool tariff", "tab": "statutes-at-large"})
    rows = list(openpyxl.load_workbook(io.BytesIO(r.content)).active.iter_rows(values_only=True))[1:]
    assert [(row[1], row[3], row[4]) for row in rows] == [("HEADING 0 OF S1", "Public laws", "statutes")]
    debates = rec_both.get("/record/export.xlsx", params={"q": "wool tariff"})
    rows = list(openpyxl.load_workbook(io.BytesIO(debates.content)).active.iter_rows(values_only=True))[1:]
    assert {row[4] for row in rows} == {"CRECB-digital", "globe"}


# --- small pieces --------------------------------------------------------------------------

def test_excerpt_function():
    words = " ".join(f"w{i:03d}" for i in range(200))  # 200 four-character words, 999 characters
    at = words.index("w100")
    cut, spans, before, after = ws.excerpt(words, [(at, at + 4), (at + 500, at + 504)], 120)
    assert before and after and len(cut) <= 120
    assert cut[spans[0][0]:spans[0][1]] == "w100" and len(spans) == 1  # the far span fell outside
    assert cut.startswith("w0") and cut.endswith(tuple("0123456789")) and "  " not in cut  # whole words
    assert 20 <= spans[0][0] <= 50  # some lead-in before the first marked word
    assert ws.excerpt("short text", [(0, 5)], 300) == ("short text", [(0, 5)], False, False)
    start_cut = ws.excerpt(words, [(2, 4)], 50)
    assert start_cut[0].startswith("w000") and not start_cut[2] and start_cut[3] and start_cut[1] == [(2, 4)]
    near_end = words.index("w198")
    end_cut = ws.excerpt(words, [(near_end, near_end + 4)], 50)
    assert end_cut[0].endswith("w199") and end_cut[2] and not end_cut[3]
    none = ws.excerpt(words, [], 50)
    assert none[0].startswith("w000") and none[1] == [] and not none[2] and none[3]
    long_word = ws.excerpt("x" * 500, [], 60)
    assert len(long_word[0]) == 60 and long_word[3]  # nowhere to cut at a word end: a plain cut


def test_tab_slug():
    assert ws.tab_slug("Congressional Record") == "debates"
    assert ws.tab_slug("Statutes at Large") == "statutes-at-large"
    assert ws.tab_slug("  Journals: House & Senate ") == "journals-house-senate"


def test_index_stamp_changes_with_the_index(indexed, tmp_path):
    first = ws.index_stamp(indexed)
    assert first == ws.index_stamp(indexed) and isinstance(first, tuple)
    incoming = tmp_path / "incoming"
    build_index(incoming, tag="B")
    swap_in(incoming, indexed)
    assert ws.index_stamp(indexed) != first
    with pytest.raises(ws.IndexMissing):
        ws.index_stamp(tmp_path / "nowhere")


def test_what_the_index_holds_is_read_once_per_index(make_app, record_home, tmp_path, monkeypatch):
    build_index(record_home)
    c = signed_in_client(make_app(record_home))
    calls = []
    real = Index.coverage
    monkeypatch.setattr(Index, "coverage", lambda self: (calls.append(1), real(self))[1])
    c.get("/record")
    results(c)
    results(c, q="nothing relevant")
    c.get("/record/more", params={"q": "wool tariff", "start": "0"})
    assert len(calls) == 1  # counting five million passages is not repeated for every page
    incoming = tmp_path / "incoming"
    build_index(incoming, tag="B")
    swap_in(incoming, record_home)
    assert "1875" in c.get("/record").text and len(calls) == 2  # a new index is read afresh


# ---- words in quotes -----------------------------------------------------------------------------
def test_quoted_words_are_required_and_the_page_says_so(rec):
    loose = results(rec).text
    assert "Every passage has" not in loose
    page = results(rec, q='"imported wool"').text
    assert CARD in page and "Every passage has \u201cimported wool\u201d." in page
    texts = [html.unescape(re.sub(r"<[^>]+>", "", q)) for q in re.findall(r"<blockquote[^>]*>(.*?)</blockquote>", page, re.S)]
    assert texts and all("imported wool" in t.lower() for t in texts)
    assert re.search(r"<mark>imported wool</mark>", page, re.I)


def test_quoted_words_found_nowhere_say_how_to_widen(rec):
    page = results(rec, q='"tariff <b>zebra" "wool" wool').text
    assert CARD not in page
    assert "Nothing matched with \u201ctariff &lt;b&gt;zebra\u201d and \u201cwool\u201d required. Take the quotes off, or widen what is searched." in page


def test_the_form_says_what_quotes_do(rec):
    assert "Put words in quotes to see only passages that have them." in rec.get("/record").text


def test_an_excerpt_opens_at_the_quoted_phrase():
    text = "wool " + "filler words here " * 60 + "the free silver men " + "more words here " * 60
    at = text.index("free silver")
    cut, spans, _before, _after = ws.excerpt(text, [(0, 4), (at, at + 11)], 120, at=(at, at + 11))
    assert "free silver" in cut and [cut[a:b] for a, b in spans] == ["free silver"]


def test_the_page_pane_and_whole_debate_light_the_phrase(rec):
    params = {"p": "U1-d0-p0", "q": '"imported wool"'}
    assert "<mark>imported wool</mark>" in rec.get("/record/pane", params=params).json()["text"].lower()
    whole = rec.get("/record/debate/U1-d0", params={"q": '"imported wool"'}).text
    assert "<mark>imported wool</mark>" in whole.lower()
