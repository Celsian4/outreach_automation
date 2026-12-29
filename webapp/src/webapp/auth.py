"""Accounts, sign-in (password + authenticator code), sessions and CSRF tokens.

Logic never reads the clock itself: callers pass ``now`` (an aware ``datetime``
or a POSIX timestamp), so tests control time.
"""
from __future__ import annotations

import hashlib
import hmac
import os
import re
import secrets
import sqlite3
import time
from datetime import datetime

import pyotp
from argon2 import PasswordHasher
from argon2.exceptions import InvalidHashError, VerificationError, VerifyMismatchError

from webapp import db

SECRET_ENV = "TEMPLATEMERGE_SECRET"
MIN_SECRET_LENGTH = 16
MIN_PASSWORD_LENGTH = 12
MAX_PASSWORD_LENGTH = 1024
TOTP_ISSUER = "TemplateMerge"
TOTP_STEP = 30
LOGIN_FAILED_MESSAGE = "Sign-in failed. Check your username, password and code, or try again later."

_USERNAME = re.compile(r"^[a-z0-9][a-z0-9._@-]{0,63}$")
_hasher = PasswordHasher()
_dummy_hash: str | None = None


class LoginFailed(Exception):
    """Sign-in refused. The message is the same whatever the cause; the cause goes to the audit log."""

    def __init__(self, reason: str = ""):
        super().__init__(LOGIN_FAILED_MESSAGE)
        self.reason = reason


# --- helpers ----------------------------------------------------------------

def _ts(now) -> float:
    if isinstance(now, datetime):
        return now.timestamp()
    return float(now)


def _wall_clock(now) -> float:
    # Only for account changes made from the CLI, where the caller has no clock to pass.
    return time.time() if now is None else _ts(now)


def normalise_username(username: str) -> str:
    return (username or "").strip().lower()


def _valid_username(username: str) -> str:
    name = normalise_username(username)
    if not _USERNAME.match(name):
        raise ValueError("Usernames are 1-64 characters: letters, digits, '.', '_', '-', '@' "
                         "(starting with a letter or digit).")
    return name


def _valid_password(password: str) -> str:
    if not isinstance(password, str) or len(password) < MIN_PASSWORD_LENGTH:
        raise ValueError(f"Passwords need at least {MIN_PASSWORD_LENGTH} characters.")
    if len(password) > MAX_PASSWORD_LENGTH:
        raise ValueError(f"Passwords can have at most {MAX_PASSWORD_LENGTH} characters.")
    return password


def _check_password(stored_hash: str, password: str) -> bool:
    if not isinstance(password, str) or len(password) > MAX_PASSWORD_LENGTH:
        password = ""
    try:
        return _hasher.verify(stored_hash, password)
    except (VerifyMismatchError, VerificationError, InvalidHashError):
        return False


def _burn_password_check(password: str) -> None:
    """Spend the same argon2 work as a real check, so unknown users take as long as known ones."""
    global _dummy_hash
    if _dummy_hash is None:
        _dummy_hash = _hasher.hash(secrets.token_urlsafe(16))
    _check_password(_dummy_hash, password)


def _matching_totp_step(secret: str, code: str, ts: float, last_step: int) -> int | None:
    """The time step whose code matches (current step +/- 1), never one at or before last_step."""
    code = (code or "").replace(" ", "")
    if not (code.isascii() and code.isdigit() and len(code) == 6):
        return None
    totp = pyotp.TOTP(secret)
    step = int(ts // TOTP_STEP)
    found = None
    for candidate in (step - 1, step, step + 1):
        expected = totp.at(candidate * TOTP_STEP)
        if hmac.compare_digest(expected.encode(), code.encode()) and candidate > last_step:
            found = candidate
    return found


def _hash_token(token: str) -> str:
    return hashlib.sha256(token.encode("utf-8")).hexdigest()


def _hours(conn, name: str) -> float:
    return float(db.get_setting(conn, name)) * 3600


def _user(conn, username: str):
    return conn.execute("SELECT * FROM users WHERE username = ?", (username,)).fetchone()


def _require_user(conn, username: str):
    name = normalise_username(username)
    row = _user(conn, name)
    if row is None:
        raise KeyError(name)
    return row


def _new_totp_secret() -> str:
    return pyotp.random_base32()


def _otpauth_uri(username: str, secret: str) -> str:
    return pyotp.TOTP(secret).provisioning_uri(name=username, issuer_name=TOTP_ISSUER)


# --- accounts ---------------------------------------------------------------

def user_exists(conn: sqlite3.Connection, username: str) -> bool:
    return _user(conn, normalise_username(username)) is not None


def add_user(conn: sqlite3.Connection, username: str, password: str, *, totp: bool = True,
             now=None) -> str | None:
    """Create an account. Returns the otpauth:// URI to scan when TOTP is on, else None."""
    name = _valid_username(username)
    _valid_password(password)
    if _user(conn, name) is not None:
        raise ValueError(f"User {name} already exists.")
    secret = _new_totp_secret() if totp else None
    conn.execute("INSERT INTO users(username, password_hash, totp_secret) VALUES(?, ?, ?)",
                 (name, _hasher.hash(password), secret))
    db.audit(conn, f"user added {name}" + ("" if totp else " (no authenticator code)"),
             at=_wall_clock(now))
    return _otpauth_uri(name, secret) if secret else None


def reset_password(conn: sqlite3.Connection, username: str, password: str, *, now=None) -> None:
    """Set a new password, clear any lockout and end the user's sessions."""
    name = _require_user(conn, username)["username"]
    _valid_password(password)
    conn.execute("UPDATE users SET password_hash = ?, failed_count = 0, locked_until = 0 "
                 "WHERE username = ?", (_hasher.hash(password), name))
    conn.execute("DELETE FROM sessions WHERE username = ?", (name,))
    db.audit(conn, f"password reset {name}", at=_wall_clock(now))


def set_totp(conn: sqlite3.Connection, username: str, on: bool, *, now=None) -> str | None:
    """Turn the authenticator code on (a fresh secret; returns its URI) or off (returns None)."""
    name = _require_user(conn, username)["username"]
    secret = _new_totp_secret() if on else None
    conn.execute("UPDATE users SET totp_secret = ?, last_totp_step = -1 WHERE username = ?",
                 (secret, name))
    db.audit(conn, f"authenticator code {'on' if on else 'off'} {name}", at=_wall_clock(now))
    return _otpauth_uri(name, secret) if secret else None


def set_correct(conn: sqlite3.Connection, username: str, on: bool, *, now=None) -> None:
    """Allow an account to correct misread text on the search site, or stop allowing it."""
    name = _require_user(conn, username)["username"]
    conn.execute("UPDATE users SET can_correct = ? WHERE username = ?", (int(on), name))
    db.audit(conn, f"correcting text {'allowed' if on else 'not allowed'} {name}", at=_wall_clock(now))


def may_correct(conn: sqlite3.Connection, username: str | None) -> bool:
    row = _user(conn, normalise_username(username or ""))
    return row is not None and bool(row["can_correct"])


def remove_user(conn: sqlite3.Connection, username: str, *, now=None) -> str:
    """Delete an account and end its sessions. Returns the stored name (KeyError if none)."""
    name = _require_user(conn, username)["username"]
    conn.execute("DELETE FROM sessions WHERE username = ?", (name,))
    conn.execute("DELETE FROM users WHERE username = ?", (name,))
    db.audit(conn, f"user removed {name}", at=_wall_clock(now))
    return name


# --- sign-in and sessions ---------------------------------------------------

def _record_failure(conn, name: str, ts: float, reason: str) -> None:
    conn.execute("UPDATE users SET failed_count = failed_count + 1 WHERE username = ?", (name,))
    db.audit(conn, f"login failed {name} ({reason})", at=ts)
    count = conn.execute("SELECT failed_count FROM users WHERE username = ?", (name,)).fetchone()[0]
    if count >= int(db.get_setting(conn, "lockout_failures")):
        until = ts + float(db.get_setting(conn, "lockout_minutes")) * 60
        conn.execute("UPDATE users SET failed_count = 0, locked_until = ? WHERE username = ?",
                     (until, name))
        db.audit(conn, f"account locked {name}", at=ts)


def verify_login(conn: sqlite3.Connection, username: str, password: str, code: str, *, now) -> str:
    """Check username + password (+ authenticator code when on). Returns a new session token.

    Raises LoginFailed with one message for every cause (unknown user, wrong password,
    wrong or reused code, locked account).
    """
    ts = _ts(now)
    name = normalise_username(username)
    row = _user(conn, name) if _USERNAME.match(name) else None
    if row is None:
        _burn_password_check(password)
        db.audit(conn, "login failed (unknown user)", at=ts)
        raise LoginFailed("unknown user")
    password_ok = _check_password(row["password_hash"], password)
    if row["locked_until"] > ts:
        db.audit(conn, f"login refused {name} (locked)", at=ts)
        raise LoginFailed("locked")
    step = None
    if row["totp_secret"]:
        step = _matching_totp_step(row["totp_secret"], code, ts, row["last_totp_step"])
    if not password_ok or (row["totp_secret"] and step is None):
        reason = "wrong password" if not password_ok else "wrong code"
        _record_failure(conn, name, ts, reason)
        raise LoginFailed(reason)
    if step is not None:
        # Claim the time step atomically, so two requests can't both use the same code.
        claimed = conn.execute("UPDATE users SET last_totp_step = ? "
                               "WHERE username = ? AND last_totp_step < ?", (step, name, step))
        if claimed.rowcount != 1:
            _record_failure(conn, name, ts, "wrong code")
            raise LoginFailed("wrong code")
    updates = "failed_count = 0, locked_until = 0"
    params: list = []
    if _hasher.check_needs_rehash(row["password_hash"]):
        updates += ", password_hash = ?"
        params.append(_hasher.hash(password))
    conn.execute(f"UPDATE users SET {updates} WHERE username = ?", (*params, name))
    token = secrets.token_urlsafe(32)
    conn.execute("INSERT INTO sessions(token_hash, username, created) VALUES(?, ?, ?)",
                 (_hash_token(token), name, ts))
    db.audit(conn, f"login {name}", at=ts)
    return token


def user_for_session(conn: sqlite3.Connection, token: str | None, *, now) -> str | None:
    """The username signed in with this session token, or None (unknown or expired)."""
    if not token or not isinstance(token, str):
        return None
    hashed = _hash_token(token)
    row = conn.execute("SELECT token_hash, username, created FROM sessions WHERE token_hash = ?",
                       (hashed,)).fetchone()
    if row is None or not hmac.compare_digest(row["token_hash"], hashed):
        return None
    if _ts(now) > row["created"] + _hours(conn, "session_hours"):
        conn.execute("DELETE FROM sessions WHERE token_hash = ?", (hashed,))
        return None
    return row["username"]


def logout(conn: sqlite3.Connection, token: str | None, *, now=None) -> None:
    if not token or not isinstance(token, str):
        return
    hashed = _hash_token(token)
    row = conn.execute("SELECT username FROM sessions WHERE token_hash = ?", (hashed,)).fetchone()
    if row is None:
        return
    conn.execute("DELETE FROM sessions WHERE token_hash = ?", (hashed,))
    db.audit(conn, f"logout {row['username']}", at=_wall_clock(now))


def cleanup(conn: sqlite3.Connection, *, now) -> int:
    """Delete expired sessions. Returns how many were removed."""
    cutoff = _ts(now) - _hours(conn, "session_hours")
    return conn.execute("DELETE FROM sessions WHERE created < ?", (cutoff,)).rowcount


# --- CSRF -------------------------------------------------------------------

def server_secret(secret: str | None = None) -> str:
    """The server secret: the given one, else $TEMPLATEMERGE_SECRET. Refuses a missing/short one."""
    value = secret if secret is not None else os.environ.get(SECRET_ENV, "")
    if len(value) < MIN_SECRET_LENGTH:
        raise RuntimeError(f"Set {SECRET_ENV} to a random value of at least "
                           f"{MIN_SECRET_LENGTH} characters.")
    return value


def csrf_token(session_token: str, *, secret: str | None = None) -> str:
    """Form token bound to one session: HMAC-SHA256(server secret, session token)."""
    key = server_secret(secret).encode("utf-8")
    return hmac.new(key, b"csrf\x00" + (session_token or "").encode("utf-8"),
                    hashlib.sha256).hexdigest()


def check_csrf(session_token: str | None, value: str | None, *, secret: str | None = None) -> bool:
    if not session_token or not value or not isinstance(value, str):
        return False
    expected = csrf_token(session_token, secret=secret)
    return hmac.compare_digest(expected.encode("utf-8"), value.encode("utf-8"))
