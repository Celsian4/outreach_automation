"""The status line in the page's header and the model's warm-up at start: what state the search
is in (loading, ready, no index, model trouble), on the page and at /record/status for the script."""
import html
import re
import threading

import pytest
from fastapi.testclient import TestClient

from crecsearch.embed import ModelNotInstalled
from crecsearch.index import swap_in
from crecsearch.testing.fakes import FakeEmbedder
from webapp import local
from webapp.app import create_app
from webapp.search import (MODEL_MISMATCH, MODEL_NOT_INSTALLED, MODEL_UNAVAILABLE, NOT_INDEXED, about_passages,
                           ready_text)
from webapp.testing import (RECORD_DIMS, SECRET, add_units, fake_embedder_factory, globe_unit, many_units,
                            signed_in_client, wool_unit)

LOADING = "Loading the search model"


def status(c):
    r = c.get("/record/status")
    assert r.status_code == 200 and r.headers["cache-control"] == "no-store"
    return r.json()


def on_page(c, path="/record"):
    """(state, text) of the status line as the page is sent."""
    m = re.search(r'<span id="status" class="status" role="status" data-state="([a-z]+)">(.*?)</span>',
                  c.get(path).text, re.S)
    assert m, "no status line on the page"
    return m.group(1), html.unescape(m.group(2))


def local_client(app):
    return TestClient(app, base_url="http://127.0.0.1:8766", follow_redirects=False, client=("127.0.0.1", 50000))


def local_app(tmp_path, home, factory=fake_embedder_factory, **kw):
    return create_app(tmp_path / "site", secret=SECRET, record_home=home, embedder_factory=factory, local=True, **kw)


def wait_for_warm_up(app):
    thread = app.state.record.warm_thread
    assert thread is not None
    thread.join(10)
    assert not thread.is_alive()


@pytest.mark.parametrize("n, text", [(5_012_345, "About 5 million"), (3_607_207, "About 3.6 million"),
                                     (792_628, "792,628"), (999_999, "999,999"), (1_000_000, "About 1 million"),
                                     (12_340_000, "About 12.3 million"), (0, "0"), (7, "7")])
def test_about_passages(n, text):
    assert about_passages(n) == text


@pytest.mark.parametrize("n, span, text", [
    (5_012_345, (1789, 2024), "Ready. About 5 million passages, 1789 to 2024"),
    (792_628, (1833, 1873), "Ready. 792,628 passages, 1833 to 1873"),
    (3, (1875, 1875), "Ready. 3 passages, 1875"),
    (1, (1875, 1875), "Ready. 1 passage, 1875"),
    (0, None, "Ready. Nothing is indexed yet"),
])
def test_ready_text(n, span, text):
    assert ready_text(n, span) == text


def test_ready_says_how_much_is_indexed(rec):
    assert status(rec) == {"state": "ready", "text": "Ready. 3 passages, 1875"}
    assert on_page(rec) == ("ready", "Ready. 3 passages, 1875")
    assert on_page(rec, "/record/results?q=wool+tariff") == ("ready", "Ready. 3 passages, 1875")
    assert on_page(rec, "/record/history")[0] == "ready"


def test_ready_covers_every_source(rec_both):
    assert status(rec_both) == {"state": "ready", "text": "Ready. 6 passages, 1866 to 1891"}


def test_missing_on_the_server(rec_empty):
    assert status(rec_empty) == {"state": "missing", "text": NOT_INDEXED}
    assert on_page(rec_empty) == ("missing", NOT_INDEXED)


def test_missing_in_local_mode_names_the_folder(tmp_path):
    home = tmp_path / "CRECSearch"
    c = local_client(local_app(tmp_path, home, warm=True))
    wait_for_warm_up(c.app)
    text = f"No index found at {home}. Start the site with --index and your index folder."
    assert status(c) == {"state": "missing", "text": text}
    assert on_page(c) == ("missing", text)
    assert not home.exists()


def test_the_status_needs_a_sign_in_on_the_server(make_app, indexed):
    c = TestClient(make_app(indexed), base_url="https://testserver", follow_redirects=False)
    r = c.get("/record/status")
    assert r.status_code in (303, 401) and "passages" not in r.text


def test_loading_until_the_model_is_warm_then_ready(tmp_path, small_index):
    go, calls, queries = threading.Event(), [], []

    class Counting(FakeEmbedder):
        def query(self, text):
            queries.append(text)
            return super().query(text)

    def factory(model, dims, **kw):
        calls.append(model)
        assert go.wait(10)
        return Counting(RECORD_DIMS)

    app = local_app(tmp_path, small_index, factory, warm=True)
    c = local_client(app)
    try:
        assert status(c) == {"state": "loading", "text": LOADING}
        assert on_page(c) == ("loading", LOADING)                 # the pages answer while it loads
    finally:
        go.set()
    wait_for_warm_up(app)
    assert status(c) == {"state": "ready", "text": "Ready. 3 passages, 1875"}
    assert len(calls) == 1 and len(queries) == 1                  # loaded once, one short query read
    assert c.get("/record/results", params={"q": "wool tariff"}).status_code == 200
    assert len(calls) == 1 and len(queries) == 2                  # the search used the warm model


def test_the_warm_up_reads_the_passage_table_so_no_search_has_to(tmp_path, small_index, monkeypatch):
    from crecsearch import table as table_mod

    reads = []
    real = table_mod.PassageTable.read.__func__
    monkeypatch.setattr(table_mod.PassageTable, "read",
                        classmethod(lambda cls, conn: reads.append(1) or real(cls, conn)))
    table_mod._tables.clear()
    app = local_app(tmp_path, small_index, fake_embedder_factory, warm=True)
    wait_for_warm_up(app)
    assert len(reads) == 1                                        # read while the model loaded
    c = local_client(app)
    for q in ("wool tariff", "duties on wool"):
        assert c.get("/record/results", params={"q": q}).status_code == 200
    assert len(reads) == 1                                        # and shared by every search after


def test_the_passage_table_is_read_even_when_the_model_cannot_load(tmp_path, small_index, monkeypatch):
    from crecsearch import table as table_mod

    reads = []
    real = table_mod.PassageTable.read.__func__
    monkeypatch.setattr(table_mod.PassageTable, "read",
                        classmethod(lambda cls, conn: reads.append(1) or real(cls, conn)))
    table_mod._tables.clear()

    def factory(model, dims, **kw):
        raise ModelNotInstalled("no model here")

    app = local_app(tmp_path, small_index, factory, warm=True)
    wait_for_warm_up(app)
    assert len(reads) == 1 and status(local_client(app))["state"] == "error"   # exact words can still be searched


def test_a_search_during_warm_up_waits_for_the_one_model(tmp_path, small_index):
    go, calls = threading.Event(), []

    def factory(model, dims, **kw):
        calls.append(model)
        assert go.wait(10)
        return FakeEmbedder(RECORD_DIMS)

    app = local_app(tmp_path, small_index, factory, warm=True)
    c = local_client(app)
    answers = []
    asker = threading.Thread(target=lambda: answers.append(c.get("/record/results", params={"q": "wool tariff"})))
    asker.start()
    asker.join(0.3)
    assert asker.is_alive()                                       # waiting for the model, not loading a second
    go.set()
    asker.join(10)
    wait_for_warm_up(app)
    assert answers[0].status_code == 200 and len(calls) == 1


@pytest.mark.parametrize("error, text", [(RuntimeError("no such file"), MODEL_UNAVAILABLE),
                                         (ModelNotInstalled("google/model"), MODEL_NOT_INSTALLED)])
def test_a_model_that_cannot_load_is_an_error_and_the_site_keeps_answering(tmp_path, small_index, error, text):
    def factory(model, dims, **kw):
        raise error

    app = local_app(tmp_path, small_index, factory, warm=True)
    wait_for_warm_up(app)
    c = local_client(app)
    assert status(c) == {"state": "error", "text": text}
    assert on_page(c) == ("error", text)
    r = c.get("/record/results", params={"q": "wool tariff", "mix": "0"})    # exact words need no model
    assert r.status_code == 200 and 'id="results-line"' in r.text
    assert status(c)["state"] == "error"                          # and do not clear the model's trouble
    assert c.get("/settings").status_code == 200


def test_a_model_of_the_wrong_size_is_an_error(tmp_path, small_index):
    app = local_app(tmp_path, small_index, lambda model, dims, **kw: FakeEmbedder(RECORD_DIMS + 1), warm=True)
    wait_for_warm_up(app)
    assert status(local_client(app)) == {"state": "error", "text": MODEL_MISMATCH}


def test_model_trouble_at_a_search_shows_and_clears(make_app, indexed, monkeypatch):
    from webapp import search as ws

    broken = [True]

    def factory(model, dims, **kw):
        if broken[0]:
            raise RuntimeError("model missing")
        return FakeEmbedder(RECORD_DIMS)

    c = signed_in_client(make_app(indexed, factory))
    assert status(c)["state"] == "ready"                          # on the server the model loads at the first search
    assert c.get("/record/results", params={"q": "wool tariff"}).status_code == 503
    assert status(c) == {"state": "error", "text": MODEL_UNAVAILABLE}
    broken[0] = False
    monkeypatch.setattr(ws, "MODEL_RETRY_SECONDS", 0)
    assert c.get("/record/results", params={"q": "wool tariff"}).status_code == 200
    assert status(c)["state"] == "ready"


def test_no_warm_up_on_the_server_or_unless_asked(make_app, indexed, tmp_path, small_index):
    calls = []

    def factory(model, dims, **kw):
        calls.append(model)
        return FakeEmbedder(RECORD_DIMS)

    server = make_app(indexed, factory, warm=True)                # warm is for the local site only
    assert server.state.record.warm_thread is None
    assert status(signed_in_client(server))["state"] == "ready"
    quiet = local_app(tmp_path, small_index, factory)             # local, not asked to warm up
    assert quiet.state.record.warm_thread is None
    assert status(local_client(quiet))["state"] == "ready" and calls == []


def test_a_bigger_index_swapped_in_shows_its_own_count(make_app, record_home, tmp_path):
    add_units(record_home, [wool_unit()])
    c = signed_in_client(make_app(record_home))
    assert status(c)["text"] == "Ready. 3 passages, 1875"
    incoming = tmp_path / "data" / "record" / "incoming"
    add_units(incoming, [wool_unit(), globe_unit(), *many_units(4)])
    swap_in(incoming, record_home)
    assert status(c) == {"state": "ready", "text": "Ready. 8 passages, 1866 to 1880"}
    assert on_page(c) == ("ready", "Ready. 8 passages, 1866 to 1880")


def test_an_index_that_goes_missing_says_so(rec, record_home):
    import shutil

    assert status(rec)["state"] == "ready"
    shutil.rmtree(record_home)
    assert status(rec) == {"state": "missing", "text": NOT_INDEXED}


def test_the_start_command_warms_the_model_up(tmp_path, monkeypatch):
    seen = {}

    def fake_create_app(data, **kw):
        seen.update(kw)
        return object()

    monkeypatch.setattr(local, "create_app", fake_create_app)
    assert local.main(["--index", str(tmp_path / "ix"), "--no-browser"], serve=lambda app, **kw: None) == 0
    assert seen["local"] is True and seen["warm"] is True
