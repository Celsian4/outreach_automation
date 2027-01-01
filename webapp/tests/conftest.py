from datetime import datetime, timezone

import pytest

from webapp import auth, db
from webapp.testing import PW, Clock


@pytest.fixture
def conn(tmp_path):
    c = db.connect(tmp_path / "site.db")
    yield c
    c.close()


@pytest.fixture
def now():
    return datetime(2026, 12, 3, 9, 0, 0, tzinfo=timezone.utc)


@pytest.fixture
def secret(monkeypatch):
    monkeypatch.setenv("TEMPLATEMERGE_SECRET", "test-secret-" + "x" * 32)
    return "test-secret-" + "x" * 32


# The site's clock and a data folder with two users (ann, bob), for test_app and
# test_record_search.
@pytest.fixture
def clock():
    return Clock()


@pytest.fixture
def data_dir(tmp_path):
    d = tmp_path / "data"
    conn = db.connect(db.db_path(d))
    auth.add_user(conn, "ann", PW, totp=False)
    auth.add_user(conn, "bob", PW, totp=False)
    conn.close()
    return d


# A small Record index (one 1875 Senate debate about the wool tariff) and the fake query model,
# for the tests of the search site.
INDEX_DIMS = 16


@pytest.fixture
def small_index(tmp_path):
    from datetime import date

    from crecsearch.embed import quantize
    from crecsearch.index import Index
    from crecsearch.testing import factories as f
    from crecsearch.testing.fakes import FakeEmbedder

    home = tmp_path / "CRECSearch"
    unit = f.unit("U1", source="CRECB-digital", day=date(1875, 2, 3), edition="bound", chamber="senate",
                  congress=43, session=2, volume=3)
    unit, debates = f.unit_with(unit, ["tariff duties on imported wool and the wool trade",
                                       "other words entirely here"], ["nothing relevant at all"])
    texts = [p.text for _, passages in debates for p in passages]
    with Index(home) as ix:
        ix.add(unit, debates, quantize(FakeEmbedder(INDEX_DIMS).documents(texts)).reshape(len(texts), -1))
        ix.flush_shards()
    return home


@pytest.fixture
def fake_embedder():
    from crecsearch.testing.fakes import FakeEmbedder

    return lambda model, dims: FakeEmbedder(INDEX_DIMS)


# ---- the search site: indexes, apps and signed-in clients --------------------------------

@pytest.fixture
def record_home(tmp_path):
    return tmp_path / "data" / "record" / "current"


def _site(data_dir, clock, home, units):
    from webapp import testing as t
    from webapp.app import create_app

    t.add_units(home, units)
    app = create_app(data_dir, secret=t.SECRET, adapter_factory=t.AnyTemplateOutlook, clock=clock,
                     record_home=home, embedder_factory=t.fake_embedder_factory)
    return t.signed_in_client(app)


@pytest.fixture
def indexed(record_home):
    from webapp import testing as t

    t.add_units(record_home, [t.wool_unit()])
    return record_home


@pytest.fixture
def make_app(data_dir, clock):
    """make_app(record_home, factory=None): the site over that index folder."""
    from webapp import testing as t
    from webapp.app import create_app

    def make(home, factory=None, **kw):
        return create_app(data_dir, secret=t.SECRET, adapter_factory=t.AnyTemplateOutlook, clock=clock,
                          record_home=home, embedder_factory=factory or t.fake_embedder_factory, **kw)

    return make


@pytest.fixture
def rec(make_app, indexed):
    from webapp.testing import signed_in_client

    return signed_in_client(make_app(indexed))


@pytest.fixture
def rec_empty(make_app, record_home):
    from webapp.testing import signed_in_client

    return signed_in_client(make_app(record_home))


@pytest.fixture
def rec_both(data_dir, clock, record_home):
    """Three sources in two groups: the bound Record and the Globe (debates), and the Statutes."""
    from webapp import testing as t

    return _site(data_dir, clock, record_home, [t.wool_unit(), t.globe_unit(), *t.statute_units()])


@pytest.fixture
def rec_many(data_dir, clock, record_home):
    from webapp import testing as t

    return _site(data_dir, clock, record_home, t.many_units(30))


@pytest.fixture
def rec_globe_paddle(data_dir, clock, record_home):
    from webapp import testing as t

    return _site(data_dir, clock, record_home, [t.wool_unit(), *t.globe_paddle_units()])


@pytest.fixture
def rec_sort(data_dir, clock, record_home):
    """Debates and statutes that differ in day, chamber and source (`webapp.testing.SORT_FACTS`)."""
    from webapp import testing as t

    return _site(data_dir, clock, record_home, t.sort_units())


@pytest.fixture
def site_for(data_dir, clock, tmp_path):
    """site_for(units): a signed-in client on an index of its own (for a test that needs two)."""
    made = []

    def make(units):
        made.append(1)
        return _site(data_dir, clock, tmp_path / f"index-{len(made)}", units)

    return make


@pytest.fixture
def rec_long(data_dir, clock, record_home):
    from webapp import testing as t

    return _site(data_dir, clock, record_home, [t.long_unit()])


@pytest.fixture
def count_ranks(monkeypatch):
    """How many times the search engine has ranked since the test began."""
    import webapp.search as ws

    calls = []
    real = ws.search_mod.rank

    def counting(*args, **kw):
        calls.append(kw.get("filters"))
        return real(*args, **kw)

    monkeypatch.setattr(ws.search_mod, "rank", counting)
    return lambda: len(calls)
