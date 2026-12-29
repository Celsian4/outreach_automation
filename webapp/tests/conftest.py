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
