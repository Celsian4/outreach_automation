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


# --- final review ---------------------------------------------------------------------------

def test_cleanup_prunes_audit_log_after_audit_days(tmp_path, capsys, secret):
    import time as _time

    conn = _conn(tmp_path)
    now = _time.time()
    db.audit(conn, "old event", at=now - 15 * 86400)
    db.audit(conn, "recent event", at=now - 13 * 86400)
    conn.close()
    assert main(["--data", str(tmp_path), "cleanup"]) == 0
    assert "1 audit log entr" in capsys.readouterr().out
    conn = _conn(tmp_path)
    assert [r[0] for r in conn.execute("SELECT event FROM audit")] == ["recent event"]
    db.set_setting(conn, "audit_days", "10")
    conn.close()
    assert main(["--data", str(tmp_path), "cleanup"]) == 0
    conn = _conn(tmp_path)
    assert conn.execute("SELECT COUNT(*) FROM audit").fetchone()[0] == 0


def test_prune_audit_uses_setting(conn, now):
    ts = now.timestamp()
    db.audit(conn, "a", at=ts - 3 * 86400)
    db.audit(conn, "b", at=ts - 1 * 86400)
    db.set_setting(conn, "audit_days", "2")
    assert db.prune_audit(conn, now=now) == 1
    assert [r[0] for r in conn.execute("SELECT event FROM audit")] == ["b"]


def test_remove_user_deletes_account_sessions_and_batches(tmp_path, capsys, secret, passwords):
    from webapp.batches import BatchStore

    passwords[:] = [PW, PW, PW, PW]
    main(["--data", str(tmp_path), "add-user", "ann", "--no-totp"])
    main(["--data", str(tmp_path), "add-user", "bob", "--no-totp"])
    now = datetime.now(timezone.utc)
    auth.verify_login(_conn(tmp_path), "ann", PW, "", now=now)
    auth.verify_login(_conn(tmp_path), "bob", PW, "", now=now)
    store = BatchStore(tmp_path / "batches")
    ann_batch = store.create("ann")
    bob_batch = store.create("bob")
    capsys.readouterr()
    assert main(["--data", str(tmp_path), "remove-user", "Ann"]) == 0
    out = capsys.readouterr().out
    assert "Removed ann" in out and "1 batch" in out
    conn = _conn(tmp_path)
    assert not auth.user_exists(conn, "ann") and auth.user_exists(conn, "bob")
    assert conn.execute("SELECT COUNT(*) FROM sessions WHERE username='ann'").fetchone()[0] == 0
    assert conn.execute("SELECT COUNT(*) FROM sessions WHERE username='bob'").fetchone()[0] == 1
    assert any("user removed ann" in r[0] for r in conn.execute("SELECT event FROM audit"))
    assert not (tmp_path / "batches" / ann_batch).exists()
    assert (tmp_path / "batches" / bob_batch).exists()
    with pytest.raises(auth.LoginFailed):
        auth.verify_login(conn, "ann", PW, "", now=now)


def test_remove_user_unknown(tmp_path, capsys, secret):
    assert main(["--data", str(tmp_path), "remove-user", "nobody"]) == 1
    assert "No such user: nobody" in capsys.readouterr().err


def test_remove_user_signs_them_out_of_the_site(tmp_path, secret, passwords):
    from fastapi.testclient import TestClient

    from webapp.app import create_app

    passwords[:] = [PW, PW]
    main(["--data", str(tmp_path), "add-user", "ann", "--no-totp"])
    app = create_app(tmp_path, secret=secret)
    c = TestClient(app, base_url="https://testserver", follow_redirects=False)
    page = c.get("/login").text
    import re
    csrf = re.search(r'name="csrf" value="([^"]+)"', page).group(1)
    assert c.post("/login", data={"username": "ann", "password": PW, "code": "", "csrf": csrf}).status_code == 303
    assert c.get("/").status_code == 200
    assert main(["--data", str(tmp_path), "remove-user", "ann"]) == 0
    r = c.get("/")
    assert r.status_code == 303 and r.headers["location"] == "/login"


def test_add_user_can_write_the_uri_to_a_private_file(tmp_path, capsys, secret, passwords):
    passwords[:] = [PW, PW]
    target = tmp_path / "uri.txt"
    assert main(["--data", str(tmp_path), "add-user", "carter", "--uri-file", str(target)]) == 0
    out = capsys.readouterr().out
    assert "otpauth://" not in out and "Added carter." in out
    assert target.read_text().startswith("otpauth://totp/")
    assert target.stat().st_mode & 0o777 == 0o600


def test_set_totp_can_write_the_uri_to_a_private_file(tmp_path, capsys, secret, passwords):
    passwords[:] = [PW, PW]
    main(["--data", str(tmp_path), "add-user", "ann", "--no-totp"])
    target = tmp_path / "uri.txt"
    target.write_text("stale")
    target.chmod(0o644)
    assert main(["--data", str(tmp_path), "set-totp", "ann", "on", "--uri-file", str(target)]) == 0
    assert "otpauth://" not in capsys.readouterr().out
    assert target.read_text().startswith("otpauth://totp/")
    assert target.stat().st_mode & 0o777 == 0o600
