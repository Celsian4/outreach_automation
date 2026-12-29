"""Past searches: each person's own list of the searches they ran, newest first, kept in the
site's database (on the Mac in local mode, where every search belongs to `local`). A row holds
the topic's words, the address that runs the search again, a line saying what it was narrowed
to, and how long it took, step by step as the results page said it. Nothing here leaves the
machine."""
from __future__ import annotations

import sqlite3
from datetime import datetime, timezone

from fastapi import Form, Request
from fastapi.responses import RedirectResponse

from . import db

TURNED_OFF = "Past searches are turned off in Settings."
NONE_YET = "No past searches yet."


def record(conn: sqlite3.Connection, user: str, *, at: float, query: str, params: str, summary: str,
           took_ms: float, keep: int, steps: str = "") -> bool:
    """Remember one search for `user`, unless it is their newest one again (a reload, the next
    results, another tab) or `keep` is 0. Entries beyond the newest `keep` are deleted.
    `steps`: the results page's line on how long each step took."""
    if keep <= 0:
        return False
    conn.execute("BEGIN IMMEDIATE")  # look and add in one step: two tabs at once add it once
    try:
        newest = conn.execute("SELECT params FROM searches WHERE username = ? ORDER BY id DESC LIMIT 1",
                              (user,)).fetchone()
        if newest is not None and newest["params"] == params:
            conn.execute("ROLLBACK")
            return False
        conn.execute("INSERT INTO searches(username, at, query, params, summary, took_ms, steps) "
                     "VALUES(?, ?, ?, ?, ?, ?, ?)",
                     (user, float(at), query, params, summary, int(round(took_ms)), steps))
        conn.execute("DELETE FROM searches WHERE username = ? AND id NOT IN "
                     "(SELECT id FROM searches WHERE username = ? ORDER BY id DESC LIMIT ?)", (user, user, keep))
        conn.execute("COMMIT")
    except BaseException:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    return True


def recent(conn: sqlite3.Connection, user: str) -> list[sqlite3.Row]:
    """`user`'s past searches, newest first."""
    return conn.execute("SELECT id, at, query, params, summary, took_ms, steps FROM searches WHERE username = ? "
                        "ORDER BY id DESC", (user,)).fetchall()


def clear(conn: sqlite3.Connection, user: str) -> int:
    """Forget every past search of `user`; returns how many there were."""
    return conn.execute("DELETE FROM searches WHERE username = ?", (user,)).rowcount


def _when(at: float) -> tuple[str, str]:
    """A time as the page carries it: for the script (which shows it in the reader's own time
    zone) and as text for a page without the script."""
    t = datetime.fromtimestamp(at, tz=timezone.utc)
    hour = t.hour % 12 or 12
    months = ("Jan.", "Feb.", "Mar.", "Apr.", "May", "June", "July", "Aug.", "Sept.", "Oct.", "Nov.", "Dec.")
    return (t.strftime("%Y-%m-%dT%H:%M:%SZ"),
            f"{months[t.month - 1]} {t.day}, {t.year}, {hour}:{t.minute:02d} {'AM' if t.hour < 12 else 'PM'} UTC")


def add_routes(app, *, site, render, require_csrf) -> None:
    @app.get("/record/history")
    def history_page(request: Request):
        conn = site.connect()
        try:
            rows = recent(conn, request.state.user)
            keep = int(db.get_setting(conn, "search_history_keep"))
        finally:
            conn.close()
        entries = []
        for row in rows:
            stamp, text = _when(row["at"])
            entries.append({"query": row["query"], "href": "/record/results?" + row["params"],
                            "summary": row["summary"], "stamp": stamp, "when": text,
                            "steps": row["steps"], "took": f"{row['took_ms'] / 1000:.1f} s"})
        return render(request, "record_history.html", {"entries": entries, "off": TURNED_OFF if keep <= 0 else None,
                                                       "none_yet": NONE_YET})

    @app.post("/record/history/clear")
    def history_clear(request: Request, csrf: str = Form("")):
        require_csrf(request, csrf)
        conn = site.connect()
        try:
            clear(conn, request.state.user)
        finally:
            conn.close()
        return RedirectResponse("/record/history", status_code=303)
