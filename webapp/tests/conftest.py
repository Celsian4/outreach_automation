from datetime import datetime, timezone

import pytest

from webapp import db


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
