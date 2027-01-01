from datetime import timedelta
from urllib.parse import parse_qs, urlparse

import pyotp
import pytest

from webapp import auth, db
from webapp.auth import (
    LoginFailed,
    add_user,
    check_csrf,
    csrf_token,
    logout,
    user_for_session,
    verify_login,
)

PW = "correct horse battery"


def _totp(uri):
    return pyotp.TOTP(parse_qs(urlparse(uri).query)["secret"][0])


def _audit(conn):
    return [r["event"] for r in conn.execute("SELECT event FROM audit ORDER BY id")]


# --- settings -------------------------------------------------------------

def test_settings_defaults_and_override(conn):
    assert db.DEFAULTS == {"batch_hours": "24", "session_hours": "12", "lockout_failures": "5",
                           "lockout_minutes": "15", "max_file_mb": "50", "max_batch_mb": "200",
                           "helo_name": "", "max_zip_entries": "2000",
                           "login_rate_attempts": "10", "login_rate_minutes": "10",
                           "audit_days": "14", "search_meaning_pct": "70",
                           "search_candidates": "500", "search_results": "25",
                           "search_focus_pct": "50", "search_match_threshold_pct": "60",
                           "search_run_length": "1", "search_run_weight_pct": "50",
                           "search_year_from": "0", "search_slow_ms": "3000",
                           "update_hour": "3", "search_year_to": "0", "search_keep": "500",
                           "search_default_sources": "", "search_hide_index_pages": "1",
                           "search_private_laws": "0", "search_history_keep": "200",
                           "search_kept_lists": "20", "search_page_cache_mb": "2000",
                           "search_page_sharp_px": "2200", "search_pane_pct": "0",
                           "search_passages": "1", "search_excerpt_chars": "300",
                           "search_page_wait_s": "120",
                           "search_corrector_name": "Carter",
                           "search_sort": "relevance", "search_sort_then": "relevance",
                           "search_join_passages": "1", "search_join_excerpt": "between"}
    assert db.get_setting(conn, "session_hours") == "12"
    db.set_setting(conn, "session_hours", "8")
    assert db.get_setting(conn, "session_hours") == "8"
    db.set_setting(conn, "session_hours", "6")
    assert db.get_setting(conn, "session_hours") == "6"
    with pytest.raises(KeyError):
        db.get_setting(conn, "nope")
    with pytest.raises(KeyError):
        db.set_setting(conn, "nope", "1")


def test_connect_creates_tables_and_reopens(tmp_path):
    c = db.connect(tmp_path / "sub" / "site.db")
    names = {r[0] for r in c.execute("SELECT name FROM sqlite_master WHERE type='table'")}
    assert {"users", "sessions", "settings", "audit"} <= names
    db.set_setting(c, "batch_hours", "48")
    c.close()
    c = db.connect(tmp_path / "sub" / "site.db")
    assert db.get_setting(c, "batch_hours") == "48"
    c.close()


# --- login ------------------------------------------------------------------

def test_login_needs_password_and_code(conn, now):
    uri = add_user(conn, "carter", "correct horse battery", totp=True)
    code = pyotp.TOTP(parse_qs(urlparse(uri).query)["secret"][0]).at(now)
    assert user_for_session(conn, verify_login(conn, "carter", "correct horse battery", code, now=now), now=now) == "carter"
    with pytest.raises(LoginFailed):
        verify_login(conn, "carter", "correct horse battery", "000000", now=now)


def test_otpauth_uri_names_user_and_site(conn):
    uri = add_user(conn, "carter", PW)
    assert uri.startswith("otpauth://totp/")
    assert "carter" in uri and "issuer=" in uri


def test_no_totp_user_logs_in_with_password_only(conn, now):
    assert add_user(conn, "ann", PW, totp=False) is None
    token = verify_login(conn, "ann", PW, "", now=now)
    assert user_for_session(conn, token, now=now) == "ann"


def test_failure_message_is_the_same_for_every_cause(conn, now):
    uri = add_user(conn, "carter", PW)
    good = _totp(uri).at(now)
    messages = []
    for user, pw, code in [("nobody", PW, good), ("carter", "wrong password!", good),
                           ("carter", PW, "000000"), ("carter", PW, "")]:
        with pytest.raises(LoginFailed) as e:
            verify_login(conn, user, pw, code, now=now)
        messages.append(str(e.value))
    assert len(set(messages)) == 1


def test_totp_code_cannot_be_replayed(conn, now):
    uri = add_user(conn, "carter", PW)
    code = _totp(uri).at(now)
    verify_login(conn, "carter", PW, code, now=now)
    with pytest.raises(LoginFailed):
        verify_login(conn, "carter", PW, code, now=now + timedelta(seconds=5))
    # an older code (previous step) is also refused once a newer step was used
    with pytest.raises(LoginFailed):
        verify_login(conn, "carter", PW, _totp(uri).at(now - timedelta(seconds=30)), now=now)
    # the next step's code works
    later = now + timedelta(seconds=30)
    verify_login(conn, "carter", PW, _totp(uri).at(later), now=later)


def test_totp_allows_one_step_of_clock_drift(conn, now):
    uri = add_user(conn, "carter", PW)
    verify_login(conn, "carter", PW, _totp(uri).at(now - timedelta(seconds=30)), now=now)
    with pytest.raises(LoginFailed):
        verify_login(conn, "carter", PW, _totp(uri).at(now - timedelta(seconds=90)), now=now)


def test_lockout_after_five_failures(conn, now):
    uri = add_user(conn, "carter", PW)
    for _ in range(5):
        with pytest.raises(LoginFailed):
            verify_login(conn, "carter", "bad password", "", now=now)
    t = now + timedelta(minutes=1)
    with pytest.raises(LoginFailed) as locked:
        verify_login(conn, "carter", PW, _totp(uri).at(t), now=t)
    with pytest.raises(LoginFailed) as unknown:
        verify_login(conn, "nobody", PW, "123456", now=t)
    assert str(locked.value) == str(unknown.value)
    t = now + timedelta(minutes=15, seconds=1)
    token = verify_login(conn, "carter", PW, _totp(uri).at(t), now=t)
    assert user_for_session(conn, token, now=t) == "carter"


def test_four_failures_then_success_resets_count(conn, now):
    add_user(conn, "ann", PW, totp=False)
    for _ in range(4):
        with pytest.raises(LoginFailed):
            verify_login(conn, "ann", "bad password", "", now=now)
    verify_login(conn, "ann", PW, "", now=now)
    for _ in range(4):
        with pytest.raises(LoginFailed):
            verify_login(conn, "ann", "bad password", "", now=now)
    verify_login(conn, "ann", PW, "", now=now)


def test_lockout_reads_settings(conn, now):
    db.set_setting(conn, "lockout_failures", "2")
    db.set_setting(conn, "lockout_minutes", "60")
    add_user(conn, "ann", PW, totp=False)
    for _ in range(2):
        with pytest.raises(LoginFailed):
            verify_login(conn, "ann", "bad password", "", now=now)
    with pytest.raises(LoginFailed):
        verify_login(conn, "ann", PW, "", now=now + timedelta(minutes=59))
    verify_login(conn, "ann", PW, "", now=now + timedelta(minutes=60, seconds=1))


def test_unknown_user_runs_a_password_hash_check(conn, now, monkeypatch):
    calls = []
    real = auth._check_password
    monkeypatch.setattr(auth, "_check_password", lambda h, p: calls.append(h) or real(h, p))
    with pytest.raises(LoginFailed):
        verify_login(conn, "nobody", PW, "", now=now)
    assert calls and calls[0].startswith("$argon2")


def test_username_is_case_insensitive(conn, now):
    add_user(conn, "Carter", PW, totp=False)
    assert user_for_session(conn, verify_login(conn, "CARTER", PW, "", now=now), now=now) == "carter"


def test_add_user_rejects_duplicates_and_bad_input(conn):
    add_user(conn, "carter", PW)
    with pytest.raises(ValueError):
        add_user(conn, "carter", PW)
    with pytest.raises(ValueError):
        add_user(conn, "bad name", PW)
    with pytest.raises(ValueError):
        add_user(conn, "", PW)
    with pytest.raises(ValueError):
        add_user(conn, "short", "too short")


# --- sessions ---------------------------------------------------------------

def test_session_expires_after_setting(conn, now):
    add_user(conn, "ann", PW, totp=False)
    token = verify_login(conn, "ann", PW, "", now=now)
    assert user_for_session(conn, token, now=now + timedelta(hours=12)) == "ann"
    assert user_for_session(conn, token, now=now + timedelta(hours=12, seconds=1)) is None


def test_session_length_reads_setting(conn, now):
    db.set_setting(conn, "session_hours", "1")
    add_user(conn, "ann", PW, totp=False)
    token = verify_login(conn, "ann", PW, "", now=now)
    assert user_for_session(conn, token, now=now + timedelta(hours=1, seconds=1)) is None


def test_session_tokens_are_stored_hashed(conn, now):
    add_user(conn, "ann", PW, totp=False)
    token = verify_login(conn, "ann", PW, "", now=now)
    stored = [tuple(r) for r in conn.execute("SELECT * FROM sessions")]
    assert stored and token not in repr(stored)
    assert len(token) >= 40


def test_unknown_and_empty_tokens(conn, now):
    assert user_for_session(conn, "nope", now=now) is None
    assert user_for_session(conn, "", now=now) is None
    assert user_for_session(conn, None, now=now) is None


def test_logout_ends_session(conn, now):
    add_user(conn, "ann", PW, totp=False)
    token = verify_login(conn, "ann", PW, "", now=now)
    logout(conn, token)
    assert user_for_session(conn, token, now=now) is None
    logout(conn, token)  # twice is harmless


def test_reset_password_ends_sessions(conn, now):
    add_user(conn, "ann", PW, totp=False)
    token = verify_login(conn, "ann", PW, "", now=now)
    auth.reset_password(conn, "ann", "a brand new password")
    assert user_for_session(conn, token, now=now) is None
    with pytest.raises(LoginFailed):
        verify_login(conn, "ann", PW, "", now=now)
    verify_login(conn, "ann", "a brand new password", "", now=now)


def test_set_totp_on_and_off(conn, now):
    add_user(conn, "ann", PW, totp=False)
    uri = auth.set_totp(conn, "ann", True)
    with pytest.raises(LoginFailed):
        verify_login(conn, "ann", PW, "", now=now)
    verify_login(conn, "ann", PW, _totp(uri).at(now), now=now)
    assert auth.set_totp(conn, "ann", False) is None
    verify_login(conn, "ann", PW, "", now=now)
    with pytest.raises(KeyError):
        auth.set_totp(conn, "nobody", True)


def test_cleanup_removes_expired_sessions(conn, now):
    add_user(conn, "ann", PW, totp=False)
    verify_login(conn, "ann", PW, "", now=now)
    fresh = verify_login(conn, "ann", PW, "", now=now + timedelta(hours=10))
    assert auth.cleanup(conn, now=now + timedelta(hours=13)) == 1
    assert conn.execute("SELECT COUNT(*) FROM sessions").fetchone()[0] == 1
    assert user_for_session(conn, fresh, now=now + timedelta(hours=13)) == "ann"


# --- hashing, CSRF, audit ---------------------------------------------------

def test_passwords_are_argon2_hashed(conn):
    add_user(conn, "carter", PW)
    stored = conn.execute("SELECT password_hash FROM users WHERE username='carter'").fetchone()[0]
    assert stored.startswith("$argon2")
    assert PW not in stored


def test_csrf_token_bound_to_session(secret):
    a, b = "session-a-token", "session-b-token"
    ta = csrf_token(a)
    assert check_csrf(a, ta)
    assert not check_csrf(b, ta)
    assert not check_csrf(a, "")
    assert not check_csrf(a, None)
    assert not check_csrf("", csrf_token(""))


def test_csrf_depends_on_secret(monkeypatch):
    monkeypatch.setenv("TEMPLATEMERGE_SECRET", "one-secret-" + "y" * 32)
    t = csrf_token("s")
    monkeypatch.setenv("TEMPLATEMERGE_SECRET", "two-secret-" + "y" * 32)
    assert not check_csrf("s", t)
    assert check_csrf("s", csrf_token("s", secret="one-secret-" + "y" * 32), secret="one-secret-" + "y" * 32)


def test_csrf_needs_a_secret(monkeypatch):
    monkeypatch.delenv("TEMPLATEMERGE_SECRET", raising=False)
    with pytest.raises(RuntimeError):
        csrf_token("s")


def test_audit_log_has_no_passwords(conn, now):
    uri = add_user(conn, "carter", PW)
    with pytest.raises(LoginFailed):
        verify_login(conn, "carter", "my secret guess", "", now=now)
    with pytest.raises(LoginFailed):
        verify_login(conn, "hunter2-typed-as-name", PW, "", now=now)
    token = verify_login(conn, "carter", PW, _totp(uri).at(now), now=now)
    logout(conn, token)
    auth.reset_password(conn, "carter", "another long password")
    events = _audit(conn)
    text = "\n".join(events)
    assert any("login failed carter" in e for e in events)
    assert any(e.startswith("login carter") for e in events)
    assert any("logout carter" in e for e in events)
    assert any("password reset carter" in e for e in events)
    assert any("user added carter" in e for e in events)
    for secret_text in (PW, "my secret guess", "another long password", "hunter2-typed-as-name", token):
        assert secret_text not in text
    rows = conn.execute("SELECT at FROM audit").fetchall()
    assert all(r[0] for r in rows)
