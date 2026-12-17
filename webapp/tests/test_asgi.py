import pytest
from fastapi import FastAPI

from webapp import db
from webapp.asgi import create_app_from_env


def test_asgi_factory_reads_data_dir_and_secret_from_env(tmp_path, monkeypatch, secret):
    monkeypatch.setenv("TEMPLATEMERGE_DATA", str(tmp_path / "site"))
    app = create_app_from_env()
    assert isinstance(app, FastAPI)
    assert db.db_path(tmp_path / "site").exists()


def test_asgi_factory_refuses_without_secret(tmp_path, monkeypatch):
    monkeypatch.delenv("TEMPLATEMERGE_SECRET", raising=False)
    monkeypatch.setenv("TEMPLATEMERGE_DATA", str(tmp_path))
    with pytest.raises(RuntimeError, match="TEMPLATEMERGE_SECRET"):
        create_app_from_env()
    assert not db.db_path(tmp_path).exists()
