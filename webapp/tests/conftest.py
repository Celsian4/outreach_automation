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
