"""The Record search page: routes, results, export, settings (no model, no network)."""
import html
import io
import re
from datetime import date

import openpyxl
import pytest

from crecsearch.embed import quantize
from crecsearch.index import Index, swap_in
from tests.crecsearch import factories as f
from tests.crecsearch.fakes import FakeEmbedder
from tests.webapp.test_app import (clock, data_dir, SECRET, XLSX, AnyTemplateOutlook, csrf_from, new_client, post,
                                   signed_in_client)
from webapp import db
from webapp.app import create_app

DIMS = 16
NOT_YET = "The Record index isn't on this server yet. Run crecsearch sync from the Mac."
SCANNED = "Scanned text: check the PDF before quoting."
TOPIC = "tariff duties on imported wool"


def build_index(home, *, scanned=False, tag=""):
    emb = FakeEmbedder(DIMS)
    u = f.unit("U1" + tag, source="CRECB-digital", day=date(1875, 2, 3), edition="bound",
               chamber="senate", scanned=scanned, congress=43, session=2, volume=3)
    u, dps = f.unit_with(u, [f"{TOPIC} and the <b>wool</b> trade & more", "other words entirely here"],
                         ["nothing relevant at all"])
    texts = [p.text for _, ps in dps for p in ps]
    with Index(home) as ix:
        ix.add(u, dps, quantize(emb.documents(texts)).reshape(len(texts), -1))
        ix.flush_shards()


@pytest.fixture
def record_home(tmp_path):
    return tmp_path / "data" / "record" / "current"


@pytest.fixture
def indexed(record_home):
    build_index(record_home)
    return record_home


def make_app(data_dir, clock, record_home, factory=None):
    return create_app(data_dir, secret=SECRET, adapter_factory=AnyTemplateOutlook, clock=clock,
                      record_home=record_home,
                      embedder_factory=factory or (lambda model, dims: FakeEmbedder(DIMS)))


@pytest.fixture
def rec(data_dir, clock, indexed):
    return signed_in_client(make_app(data_dir, clock, indexed))


@pytest.fixture
def rec_empty(data_dir, clock, record_home):
    return signed_in_client(make_app(data_dir, clock, record_home))


def results(c, **params):
    return c.get("/record/results", params={"q": "wool tariff", **params})


def test_record_requires_login(data_dir, clock, indexed):
    c = new_client(make_app(data_dir, clock, indexed))
    for path in ("/record", "/record/results?q=wool", "/record/debate/x"):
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
    assert "Debate focus" in r.text and "passages match" in r.text
    assert "<mark>wool</mark>" in r.text.lower() or "<mark>Wool</mark>" in r.text
    assert "<b>wool</b>" not in r.text and "&lt;b&gt;" in r.text  # excerpt text is escaped
    assert "/record/debate/" in r.text


def test_scanned_result_shows_label(data_dir, clock, tmp_path):
    home = tmp_path / "data" / "record" / "current"
    build_index(home, scanned=True)
    c = signed_in_client(make_app(data_dir, clock, home))
    assert SCANNED in results(c).text


def test_unscanned_result_has_no_label(rec):
    assert SCANNED not in results(rec).text


def test_no_index_shows_message_not_500(rec_empty):
    for path in ("/record", "/record/results?q=wool", "/record/debate/x", "/record/export.xlsx?q=wool"):
        r = rec_empty.get(path)
        assert r.status_code == 200, path
        assert NOT_YET in html.unescape(r.text), path
    assert NOT_YET in html.unescape(rec_empty.get("/settings").text)


def test_corrupt_index_shows_message_not_500(data_dir, clock, record_home):
    record_home.mkdir(parents=True)
    (record_home / "index.db").write_bytes(b"this is not a database" * 100)
    c = signed_in_client(make_app(data_dir, clock, record_home))
    r = results(c)
    assert r.status_code == 200 and NOT_YET in html.unescape(r.text)


def test_index_swapped_mid_request_no_500(data_dir, clock, indexed, tmp_path):
    new_dir = tmp_path / "data" / "record" / "incoming"
    build_index(new_dir, tag="B")

    class Swapper(FakeEmbedder):
        done = False

        def query(self, text):
            if not Swapper.done:  # the sync swaps the index while this search is running
                Swapper.done = True
                swap_in(new_dir, indexed)
            return super().query(text)

    c = signed_in_client(make_app(data_dir, clock, indexed, lambda model, dims: Swapper(DIMS)))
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
    emb = FakeEmbedder(DIMS)
    u = f.unit("UH", source="CRECB-digital", day=date(1875, 2, 3), edition="bound", chamber="senate")
    u, dps = f.unit_with(u, ["=HYPERLINK(\"http://evil.test\",\"wool\") wool tariff", "=1+1 wool\x0c tariff"])
    texts = [p.text for _, ps in dps for p in ps]
    with Index(home) as ix:
        ix.add(u, dps, quantize(emb.documents(texts)).reshape(len(texts), -1))
        ix.flush_shards()
    return dps


def test_export_cells_are_text_not_formulas(data_dir, clock, tmp_path):
    home = tmp_path / "data" / "record" / "hostile"
    build_hostile_index(home)
    c = signed_in_client(make_app(data_dir, clock, home))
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


def test_slow_search_note(data_dir, clock, indexed, monkeypatch):
    app = make_app(data_dir, clock, indexed)
    c = signed_in_client(app)
    assert post(c, "/settings", **full_form(search_slow_ms="100")).status_code == 303
    import crecsearch.search as cs
    real = cs.search

    def slow(*a, **k):
        res = real(*a, **k)
        res.elapsed_ms = 4200
        return res

    import webapp.search as ws
    with monkeypatch.context() as m:
        m.setattr(ws.search_mod, "search", slow)
        assert "This search took 4.2 seconds." in results(c).text
    assert "This search took" not in results(c).text


def test_debate_page_shows_all_passages(rec):
    page = results(rec).text
    path = re.search(r'href="(/record/debate/[^"?#]+)', page).group(1)
    r = rec.get(path, params={"q": "wool"})
    assert r.status_code == 200 and "other words entirely here" in r.text and "wool" in r.text
    assert rec.get("/record/debate/nope").status_code == 404


def test_embedder_built_once_lazily(data_dir, clock, indexed):
    made = []

    def factory(model, dims):
        made.append((model, dims))
        return FakeEmbedder(DIMS)

    c = signed_in_client(make_app(data_dir, clock, indexed, factory))
    c.get("/record")
    assert made == []
    results(c)
    results(c)
    assert len(made) == 1 and made[0][1] == 256 and made[0][0]


def test_embedder_failure_is_a_message_not_500(data_dir, clock, indexed):
    def factory(model, dims):
        raise RuntimeError("model missing")

    c = signed_in_client(make_app(data_dir, clock, indexed, factory))
    r = results(c)
    assert r.status_code == 503 and "search model" in r.text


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
           ("search_match_threshold_pct", "101"), ("search_year_from", "1872"),
           ("search_year_from", "2101"), ("search_slow_ms", "99"), ("update_hour", "24"),
           ("search_results", "x")]
    for name, value in bad:
        assert post(rec, "/settings", **full_form(**{name: value})).status_code == 400, (name, value)
    assert post(rec, "/settings", **full_form(search_year_from="1873", update_hour="23",
                                              search_match_threshold_pct="100")).status_code == 303


def test_search_settings_change_results(rec):
    both = "wool tariff nothing relevant"
    assert results(rec, q=both).text.count('class="card result"') == 2
    assert post(rec, "/settings", **full_form(search_results="1")).status_code == 303
    assert results(rec, q=both).text.count('class="card result"') == 1


def test_index_settings_shown_read_only(rec):
    page = rec.get("/settings").text
    assert "Record index (change with crecsearch config on the Mac)" in page
    assert "passage_words" in page and "300" in page and 'name="passage_words"' not in page
    assert 'name="dims"' not in page
    assert "embed_dtype" in page and "auto" in page and 'name="embed_batch"' not in page


# --- robustness -----------------------------------------------------------------------------

def test_unexpected_search_error_is_friendly_page_and_logged(data_dir, clock, indexed, monkeypatch, caplog):
    import webapp.search as ws

    def boom(*a, **k):
        raise RuntimeError("secret internals")

    monkeypatch.setattr(ws.search_mod, "search", boom)
    c = signed_in_client(make_app(data_dir, clock, indexed))
    with caplog.at_level("ERROR", logger="webapp"):
        r = results(c)
    assert r.status_code == 500 and "secret internals" not in r.text and "Traceback" not in r.text
    assert ws.SEARCH_FAILED in html.unescape(r.text)
    assert "secret internals" in caplog.text


def test_database_error_during_search_is_not_indexed_message(data_dir, clock, indexed, monkeypatch):
    import sqlite3
    import webapp.search as ws

    def boom(*a, **k):
        raise sqlite3.DatabaseError("malformed")

    monkeypatch.setattr(ws.search_mod, "search", boom)
    c = signed_in_client(make_app(data_dir, clock, indexed))
    r = results(c)
    assert r.status_code == 200 and NOT_YET in html.unescape(r.text)


def test_database_error_in_coverage_is_not_indexed_message(data_dir, clock, indexed, monkeypatch):
    import sqlite3
    monkeypatch.setattr(Index, "coverage", lambda self: (_ for _ in ()).throw(sqlite3.DatabaseError("bad")))
    c = signed_in_client(make_app(data_dir, clock, indexed))
    r = c.get("/record")
    assert r.status_code == 200 and NOT_YET in html.unescape(r.text)


def test_not_indexed_page_still_has_chamber_choices(rec_empty):
    assert "Extensions of Remarks" in rec_empty.get("/record").text


def test_embedder_queries_are_serialised(data_dir, clock, indexed):
    import threading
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

    c = signed_in_client(make_app(data_dir, clock, indexed, lambda m, d: Spy(DIMS)))
    ts = [threading.Thread(target=lambda: results(c)) for _ in range(4)]
    [t.start() for t in ts]
    [t.join() for t in ts]
    assert state["max"] == 1


def test_model_failure_logged_and_cached_for_a_minute(data_dir, clock, indexed, caplog):
    calls = []

    def factory(model, dims):
        calls.append(1)
        raise RuntimeError("model missing")

    c = signed_in_client(make_app(data_dir, clock, indexed, factory))
    with caplog.at_level("ERROR", logger="webapp"):
        assert results(c).status_code == 503
        assert results(c).status_code == 503
    assert len(calls) == 1 and "model missing" in caplog.text


def test_model_not_installed_says_so_and_stays_cached(data_dir, clock, indexed):
    from crecsearch.embed import ModelNotInstalled
    from webapp.search import MODEL_NOT_INSTALLED
    calls = []

    def factory(model, dims):
        calls.append(1)
        raise ModelNotInstalled(model)

    c = signed_in_client(make_app(data_dir, clock, indexed, factory))
    for _ in range(2):
        r = results(c)
        assert r.status_code == 503
        assert "Search model not installed" in html.unescape(r.text)
        assert MODEL_NOT_INSTALLED in html.unescape(r.text)
    assert len(calls) == 1


def test_dims_mismatch_message_is_fixed_text(data_dir, clock, indexed):
    c = signed_in_client(make_app(data_dir, clock, indexed, lambda m, d: FakeEmbedder(DIMS + 1)))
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
