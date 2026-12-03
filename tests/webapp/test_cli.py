import subprocess
import sys
from datetime import datetime, timezone

import pytest

from webapp import auth, db
from webapp.cli import main

PW = "correct horse battery"


@pytest.fixture
def passwords(monkeypatch):
    answers = []
    monkeypatch.setattr("webapp.cli.getpass.getpass", lambda prompt="": answers.pop(0))
    return answers


def _conn(tmp_path):
    return db.connect(db.db_path(tmp_path))


def test_cli_add_user_prints_otpauth_uri(tmp_path, capsys, secret, passwords):
    passwords[:] = [PW, PW]
    assert main(["--data", str(tmp_path), "add-user", "carter"]) == 0
    out = capsys.readouterr().out
    assert "otpauth://totp/" in out and "carter" in out
    assert PW not in out
    conn = _conn(tmp_path)
    assert conn.execute("SELECT totp_secret FROM users WHERE username='carter'").fetchone()[0]
    assert any("user added carter" in r[0] for r in conn.execute("SELECT event FROM audit"))


def test_cli_add_user_no_totp(tmp_path, capsys, secret, passwords):
    passwords[:] = [PW, PW]
    assert main(["--data", str(tmp_path), "add-user", "ann", "--no-totp"]) == 0
    assert "otpauth" not in capsys.readouterr().out
    now = datetime(2026, 12, 3, tzinfo=timezone.utc)
    auth.verify_login(_conn(tmp_path), "ann", PW, "", now=now)


def test_cli_passwords_must_match(tmp_path, capsys, secret, passwords):
    passwords[:] = [PW, PW + "x"]
    assert main(["--data", str(tmp_path), "add-user", "ann"]) != 0
    assert "match" in capsys.readouterr().err
    assert _conn(tmp_path).execute("SELECT COUNT(*) FROM users").fetchone()[0] == 0


def test_cli_database_is_private(tmp_path, secret):
    main(["--data", str(tmp_path), "cleanup"])
    assert db.db_path(tmp_path).stat().st_mode & 0o077 == 0


def test_cli_rejects_duplicate_and_short_password(tmp_path, capsys, secret, passwords):
    passwords[:] = ["short", "short"]
    assert main(["--data", str(tmp_path), "add-user", "ann"]) != 0
    passwords[:] = [PW, PW, PW, PW]
    assert main(["--data", str(tmp_path), "add-user", "ann"]) == 0
    assert main(["--data", str(tmp_path), "add-user", "ann"]) != 0
    assert "exists" in capsys.readouterr().err


def test_cli_reset_password_and_set_totp(tmp_path, capsys, secret, passwords):
    passwords[:] = [PW, PW, "a new long password", "a new long password"]
    main(["--data", str(tmp_path), "add-user", "ann", "--no-totp"])
    assert main(["--data", str(tmp_path), "reset-password", "ann"]) == 0
    now = datetime(2026, 12, 3, tzinfo=timezone.utc)
    auth.verify_login(_conn(tmp_path), "ann", "a new long password", "", now=now)
    capsys.readouterr()
    assert main(["--data", str(tmp_path), "set-totp", "ann", "on"]) == 0
    assert "otpauth://totp/" in capsys.readouterr().out
    assert main(["--data", str(tmp_path), "set-totp", "ann", "off"]) == 0
    assert main(["--data", str(tmp_path), "set-totp", "nobody", "off"]) != 0
    passwords[:] = []  # no password is asked for an unknown user
    assert main(["--data", str(tmp_path), "reset-password", "nobody"]) != 0
    assert "No such user: nobody" in capsys.readouterr().err


def test_cli_cleanup(tmp_path, capsys, secret):
    assert main(["--data", str(tmp_path), "cleanup"]) == 0
    assert "0" in capsys.readouterr().out


def test_cli_refuses_without_secret(tmp_path, capsys, monkeypatch):
    monkeypatch.delenv("TEMPLATEMERGE_SECRET", raising=False)
    assert main(["--data", str(tmp_path), "cleanup"]) != 0
    assert "TEMPLATEMERGE_SECRET" in capsys.readouterr().err
    assert not db.db_path(tmp_path).exists()


def test_cli_runs_as_module(tmp_path):
    env = {"PATH": "/usr/bin:/bin"}
    r = subprocess.run([sys.executable, "-m", "webapp.cli", "--data", str(tmp_path), "cleanup"],
                       capture_output=True, text=True, env=env, cwd=str(__import__("pathlib").Path(__file__).parents[2]))
    assert r.returncode != 0 and "TEMPLATEMERGE_SECRET" in r.stderr


def test_cli_cleanup_deletes_idle_batches(tmp_path, capsys, secret):
    import time as _time

    from webapp.batches import BatchStore
    conn = _conn(tmp_path)
    db.set_setting(conn, "batch_hours", "2")
    conn.close()
    store = BatchStore(tmp_path / "batches")
    now = _time.time()
    old = store.create("ann", now=now - 3 * 3600)
    fresh = store.create("ann", now=now - 1 * 3600)
    assert main(["--data", str(tmp_path), "cleanup"]) == 0
    assert [b.id for b in store.list("ann")] == [fresh]
    assert old not in [b.id for b in store.list("ann")]
    assert "1 idle batch" in capsys.readouterr().out
