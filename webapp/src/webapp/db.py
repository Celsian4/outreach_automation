"""SQLite storage for the website: users, sessions, site settings, past searches, audit log."""
from __future__ import annotations

import os
import sqlite3
from datetime import datetime
from pathlib import Path

DB_NAME = "site.db"

# Every site default is a setting (editable on the Settings page), never a constant in logic.
DEFAULTS = {
    "batch_hours": "24",
    "session_hours": "12",
    "lockout_failures": "5",
    "lockout_minutes": "15",
    "max_file_mb": "50",
    "max_batch_mb": "200",
    "helo_name": "",
    "max_zip_entries": "2000",
    "login_rate_attempts": "10",
    "login_rate_minutes": "10",
    "audit_days": "14",
    # Record search (search-time; the index-build settings live in the index itself)
    "search_meaning_pct": "70",
    "search_candidates": "500",
    "search_results": "25",
    "search_focus_pct": "50",
    "search_match_threshold_pct": "60",
    "search_run_length": "1",          # neighbouring passages also scored together (1: off)
    "search_run_weight_pct": "50",
    "search_year_from": "0",
    "search_slow_ms": "3000",
    "update_hour": "3",
    # what the search page starts from (0 = no limit; flags are "0" or "1")
    "search_year_to": "0",
    "search_keep": "500",
    "search_default_sources": "",
    "search_hide_index_pages": "1",
    "search_private_laws": "0",
    "search_history_keep": "200",
    "search_kept_lists": "20",
    "search_page_cache_mb": "2000",
    "search_page_sharp_px": "2200",   # most pixels across a page picture (a widened page is drawn sharper, up to this)
    "search_pane_pct": "0",           # how wide the page opens beside the results, in percent (0 = the standard width)
    "search_passages": "1",
    "search_excerpt_chars": "300",
    # a result's passages that follow each other in the debate are shown as one text with one citation;
    # of such a text: "between" (everything from its first match to its last) or "matches" (an
    # excerpt around each match)
    "search_join_passages": "1",
    "search_join_excerpt": "between",
    "search_page_wait_s": "120",
    "search_corrector_name": "Carter",  # who a correction is by on a site without accounts
    # the order results start in: "relevance" (best match), "oldest", "newest", "chamber" or "source";
    # the second sets the order of results level on the first
    "search_sort": "relevance",
    "search_sort_then": "relevance",
}

_SCHEMA = """
CREATE TABLE IF NOT EXISTS users (
    username        TEXT PRIMARY KEY,
    password_hash   TEXT NOT NULL,
    totp_secret     TEXT,
    last_totp_step  INTEGER NOT NULL DEFAULT -1,
    failed_count    INTEGER NOT NULL DEFAULT 0,
    locked_until    REAL NOT NULL DEFAULT 0,
    can_correct     INTEGER NOT NULL DEFAULT 0
);
CREATE TABLE IF NOT EXISTS sessions (
    token_hash  TEXT PRIMARY KEY,
    username    TEXT NOT NULL REFERENCES users(username) ON DELETE CASCADE,
    created     REAL NOT NULL
);
CREATE INDEX IF NOT EXISTS sessions_user ON sessions(username);
CREATE TABLE IF NOT EXISTS settings (
    name   TEXT PRIMARY KEY,
    value  TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS searches (
    id        INTEGER PRIMARY KEY AUTOINCREMENT,
    username  TEXT NOT NULL,
    at        REAL NOT NULL,
    query     TEXT NOT NULL,
    params    TEXT NOT NULL,
    summary   TEXT NOT NULL,
    took_ms   INTEGER NOT NULL,
    steps     TEXT NOT NULL DEFAULT ''
);
CREATE INDEX IF NOT EXISTS searches_user ON searches(username, id);
CREATE TABLE IF NOT EXISTS audit (
    id     INTEGER PRIMARY KEY AUTOINCREMENT,
    at     REAL NOT NULL,
    event  TEXT NOT NULL
);
"""


def db_path(data_dir: Path) -> Path:
    """Where the site database lives inside the data directory."""
    return Path(data_dir) / DB_NAME


def connect(path: Path) -> sqlite3.Connection:
    """Open (creating if needed) the site database and make sure all tables exist."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    is_new = not path.exists()
    conn = sqlite3.connect(str(path), isolation_level=None, timeout=10)
    if is_new:
        os.chmod(path, 0o600)  # holds password hashes and authenticator secrets
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode = WAL")
    conn.execute("PRAGMA foreign_keys = ON")
    conn.executescript(_SCHEMA)
    if "steps" not in {row["name"] for row in conn.execute("PRAGMA table_info(searches)")}:
        try:  # a list made before each search's step times were kept
            conn.execute("ALTER TABLE searches ADD COLUMN steps TEXT NOT NULL DEFAULT ''")
        except sqlite3.OperationalError:  # another connection added it just now
            pass
    if "can_correct" not in {row["name"] for row in conn.execute("PRAGMA table_info(users)")}:
        try:  # accounts made before text could be corrected: none may until told so
            conn.execute("ALTER TABLE users ADD COLUMN can_correct INTEGER NOT NULL DEFAULT 0")
        except sqlite3.OperationalError:
            pass
    return conn


def get_setting(conn: sqlite3.Connection, name: str) -> str:
    """The stored value of a site setting, or its default. Unknown names raise KeyError."""
    if name not in DEFAULTS:
        raise KeyError(name)
    row = conn.execute("SELECT value FROM settings WHERE name = ?", (name,)).fetchone()
    return DEFAULTS[name] if row is None else row["value"]


def set_setting(conn: sqlite3.Connection, name: str, value: str) -> None:
    if name not in DEFAULTS:
        raise KeyError(name)
    conn.execute("INSERT INTO settings(name, value) VALUES(?, ?) "
                 "ON CONFLICT(name) DO UPDATE SET value = excluded.value", (name, str(value)))


def audit(conn: sqlite3.Connection, event: str, *, at: float) -> None:
    """Record a sign-in or account event. Callers never pass passwords, codes or tokens."""
    conn.execute("INSERT INTO audit(at, event) VALUES(?, ?)", (at, event))


def prune_audit(conn: sqlite3.Connection, *, now) -> int:
    """Delete audit entries older than the audit_days setting; returns how many went."""
    ts = now.timestamp() if isinstance(now, datetime) else float(now)
    cutoff = ts - float(get_setting(conn, "audit_days")) * 86400
    return conn.execute("DELETE FROM audit WHERE at < ?", (cutoff,)).rowcount
