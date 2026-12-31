"""Projects: named collections a person saves passages to, to come back to later.

They are kept in a file of their own (`projects.db`) in the site's data folder, apart from the
index. An item is a copy of the passage as it read when it was saved, with its citation, heading,
date and links, so it outlives an index rebuild. The page shows the copy with any corrections
made to that text since, and says so when the index no longer has the passage or reads it
differently. An item can be several passages in a row, joined into one text with one citation; it
keeps a copy of each, since corrections are made passage by passage. Everyone has their own projects; nobody else sees them.

Removing an item only marks it, so it can be put back; it is deleted for good after a month.
"""
from __future__ import annotations

import json
import logging
import os
import re
import sqlite3
from contextlib import closing
from dataclasses import asdict, astuple, dataclass, replace
from datetime import date, datetime
from functools import cached_property
from pathlib import Path
from typing import Iterable, Sequence
from urllib.parse import urlencode

from fastapi import Form, Request
from fastapi.responses import JSONResponse, RedirectResponse
from starlette.exceptions import HTTPException

from crecsearch import joined
from crecsearch import search as search_mod
from crecsearch.corrections import Effective, fingerprint
from crecsearch.groups import RECORD_GROUP, source_info
from crecsearch.index import IndexMissing
from crecsearch.model import Passage

from .history import _when
from .search import (MAX_QUERY, RecordSearch, _Helpers, chamber_label, congress_label, count_text, long_date,
                     spreadsheet)

log = logging.getLogger(__name__)

FILE_NAME = "projects.db"
MAX_NAME = 100
MAX_NOTE = 5_000
KEEP_REMOVED_DAYS = 30
SAVE_LABEL = "Save to project"
GONE = "This passage isn't in the search index now. This is the text as you saved it."
DIFFERS = "The search index now reads this passage differently. This is the text as you saved it."
NO_NAME = "Type a name for the project."
LONG_NAME = f"That name is too long: at most {MAX_NAME} characters."
LONG_NOTE = f"That note is too long: at most {MAX_NOTE:,} characters. It wasn't saved."
CHANGED = ("This note was changed in another window since you opened this page. It wasn't saved. Copy your version, then "
           "reload the page to see the other one.")
TAKEN = "You already have a project with that name."
ORDERS = {"saved": "Last saved first", "date": "Oldest first"}
EXPORT_COLUMNS = ("Citation", "Heading", "Date", "Chamber", "Source", "Passage", "Note", "Found with", "Saved",
                  "PDF link", "govinfo link")
_CHUNK = 500

_SCHEMA = """
CREATE TABLE IF NOT EXISTS projects(
    id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT NOT NULL, name TEXT NOT NULL,
    folded TEXT NOT NULL, created REAL NOT NULL, UNIQUE(username, folded));
CREATE TABLE IF NOT EXISTS items(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    project INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
    passage_id TEXT NOT NULL, debate_id TEXT NOT NULL, source TEXT NOT NULL,
    ordinal INTEGER NOT NULL, text TEXT NOT NULL, citation TEXT NOT NULL, heading TEXT NOT NULL, day TEXT NOT NULL,
    chamber TEXT NOT NULL, congress INTEGER NOT NULL, session INTEGER NOT NULL,
    scanned INTEGER NOT NULL, pdf_url TEXT NOT NULL, details_url TEXT NOT NULL,
    query TEXT NOT NULL, note TEXT NOT NULL DEFAULT '', saved_at REAL NOT NULL, removed_at REAL,
    joined TEXT NOT NULL DEFAULT '');   -- the passages a joined text is made of, as JSON; '' for one passage
CREATE INDEX IF NOT EXISTS items_project ON items(project, id);
CREATE INDEX IF NOT EXISTS items_passage ON items(passage_id);
"""


class Refused(ValueError):
    """Something that can't be saved; the message is for the person who asked."""


class Changed(Refused):
    """A note that is no longer the one the page was opened with."""


@dataclass(frozen=True)
class Project:
    id: int
    name: str
    count: int = 0
    last: float | None = None     # when a passage was last saved to it


@dataclass(frozen=True)
class Item:
    id: int
    project: int
    passage_id: str
    debate_id: str
    source: str
    ordinal: int                  # its place in the debate
    text: str
    citation: str
    heading: str
    day: str                      # the debate's date, as 1875-02-03
    chamber: str
    congress: int
    session: int
    scanned: bool
    pdf_url: str
    details_url: str
    query: str                    # the words searched for when it was saved ("" for none)
    note: str
    saved_at: float
    joined: str = ""              # what a joined text is made of, as JSON ("" for one passage)
    project_name: str = ""

    @cached_property
    def _made_of(self) -> dict:
        return json.loads(self.joined) if self.joined else {}

    @cached_property
    def parts(self) -> tuple[Passage, ...]:
        """The passages this is a copy of, each as it read when it was saved."""
        if self.joined:
            return tuple(Passage(**part) for part in self._made_of["parts"])
        return (self._alone,)

    @property
    def ids(self) -> tuple[str, ...]:
        return tuple(p.passage_id for p in self.parts)

    @property
    def before(self) -> str:
        """The text of the passage before the first, `last` whether the debate ended with the last
        one, `cutting` how the index cut them: what joining them again needs to know."""
        return self._made_of["before"]

    @property
    def last(self) -> bool:
        return self._made_of["last"]

    @property
    def cutting(self) -> tuple[int, ...]:
        return tuple(self._made_of["cutting"])

    @property
    def _alone(self) -> Passage:
        return Passage(source=self.source, passage_id=self.passage_id, debate_id=self.debate_id, ordinal=self.ordinal,
                       text=self.text, page_start="", page_end="", citation=self.citation, pdf_url=self.pdf_url,
                       scanned=self.scanned)


_ITEM_COLS = ("id", "project", "passage_id", "debate_id", "source", "ordinal", "text", "citation", "heading", "day",
              "chamber", "congress", "session", "scanned", "pdf_url", "details_url", "query", "note", "saved_at",
              "joined")
_COPIED = ("passage_id", "debate_id", "source", "ordinal", "text", "citation", "heading", "day", "chamber", "congress",
           "session", "scanned", "pdf_url", "details_url", "joined")


def tidy_name(name: str) -> str:
    name = " ".join("".join(c if c.isprintable() else " " for c in name).split())
    if not name:
        raise Refused(NO_NAME)
    if len(name) > MAX_NAME:
        raise Refused(LONG_NAME)
    return name


def _item(row: sqlite3.Row) -> Item:
    values = {name: row[name] for name in _ITEM_COLS}
    values["scanned"] = bool(values["scanned"])
    return Item(**values, project_name=row["project_name"])


class Store:
    """The projects file at `path`, made when the first project is. Every call names the person
    whose projects it is about; another's project is as good as not there (KeyError)."""

    def __init__(self, path: Path):
        self.path = Path(path)

    def _connect(self) -> sqlite3.Connection:
        fresh = not self.path.exists()
        self.path.parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(self.path, isolation_level=None, timeout=30)
        if fresh:
            os.chmod(self.path, 0o600)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        conn.executescript(_SCHEMA)
        if "joined" not in {row["name"] for row in conn.execute("PRAGMA table_info(items)")}:
            try:  # a file made before joined texts could be saved
                conn.execute("ALTER TABLE items ADD COLUMN joined TEXT NOT NULL DEFAULT ''")
            except sqlite3.OperationalError:  # another connection added it just now
                pass
        return conn

    @staticmethod
    def _own(conn: sqlite3.Connection, user: str, project: int) -> None:
        if conn.execute("SELECT 1 FROM projects WHERE id=? AND username=?", (project, user)).fetchone() is None:
            raise KeyError(project)

    # ---- projects ----------------------------------------------------------------------------
    def projects(self, user: str) -> list[Project]:
        """`user`'s projects, the one last saved to (or made) first."""
        if not self.path.exists():
            return []
        with closing(self._connect()) as conn:
            rows = conn.execute(
                "SELECT p.id, p.name, COUNT(i.id) AS n, MAX(i.saved_at) AS last FROM projects p "
                "LEFT JOIN items i ON i.project = p.id AND i.removed_at IS NULL WHERE p.username=? "
                "GROUP BY p.id ORDER BY MAX(p.created, COALESCE(MAX(i.saved_at), 0)) DESC, p.id DESC", (user,)).fetchall()
        return [Project(r["id"], r["name"], r["n"], r["last"]) for r in rows]

    def project(self, user: str, number: int) -> Project:
        for found in self.projects(user):
            if found.id == number:
                return found
        raise KeyError(number)

    def create(self, user: str, name: str, at: float, *, existing: bool = False) -> int:
        """A new project's id. A name already used is refused, or with `existing` means that project."""
        name = tidy_name(name)
        with closing(self._connect()) as conn:
            try:
                return conn.execute("INSERT INTO projects(username, name, folded, created) VALUES (?,?,?,?)",
                                    (user, name, name.casefold(), at)).lastrowid
            except sqlite3.IntegrityError:
                if not existing:
                    raise Refused(TAKEN) from None
                return conn.execute("SELECT id FROM projects WHERE username=? AND folded=?",
                                    (user, name.casefold())).fetchone()["id"]

    def rename(self, user: str, number: int, name: str) -> None:
        name = tidy_name(name)
        with closing(self._connect()) as conn:
            self._own(conn, user, number)
            try:
                conn.execute("UPDATE projects SET name=?, folded=? WHERE id=?", (name, name.casefold(), number))
            except sqlite3.IntegrityError:
                raise Refused(TAKEN) from None

    def delete(self, user: str, number: int) -> None:
        with closing(self._connect()) as conn:
            self._own(conn, user, number)
            conn.execute("DELETE FROM projects WHERE id=?", (number,))

    def clear(self, user: str) -> int:
        """Delete every project of `user` (an account being removed); returns how many."""
        if not self.path.exists():
            return 0
        with closing(self._connect()) as conn:
            return conn.execute("DELETE FROM projects WHERE username=?", (user,)).rowcount

    # ---- what is in them ---------------------------------------------------------------------
    _ITEMS = (f"SELECT {', '.join('i.' + c for c in _ITEM_COLS)}, p.name AS project_name FROM items i "
              "JOIN projects p ON p.id = i.project WHERE p.username=? ")

    def items(self, user: str, number: int) -> list[Item]:
        """What a project holds, last saved first."""
        with closing(self._connect()) as conn:
            self._own(conn, user, number)
            rows = conn.execute(self._ITEMS + "AND i.project=? AND i.removed_at IS NULL "
                                "ORDER BY i.saved_at DESC, i.id DESC", (user, number)).fetchall()
        return [_item(r) for r in rows]

    def holding(self, user: str, passage_ids: Iterable[str], *, removed: bool = False) -> list[Item]:
        """The items of `user`'s projects saved from any of these passages (`removed`: the ones
        taken out of a project and not yet deleted)."""
        if not self.path.exists():
            return []
        ids, rows = list(dict.fromkeys(passage_ids)), []
        with closing(self._connect()) as conn:
            for start in range(0, len(ids), _CHUNK):
                chunk = ids[start:start + _CHUNK]
                rows += conn.execute(self._ITEMS + f"AND i.removed_at IS {'NOT ' if removed else ''}NULL "
                                     f"AND i.passage_id IN ({','.join('?' * len(chunk))}) ORDER BY i.id",
                                     (user, *chunk)).fetchall()
        return [_item(r) for r in rows]

    def add(self, user: str, number: int, copy: dict, query: str, at: float, same: Sequence[int] = ()) -> int:
        """Save a passage (`copy`: the _COPIED values); returns the item's id. `same`: items known
        to be this very passage. One of them already in the project is left as it is, and one taken
        out of it comes back, with its note."""
        with closing(self._connect()) as conn:
            conn.execute("BEGIN IMMEDIATE")     # look and add in one step: two tabs at once save it once
            try:
                self._own(conn, user, number)
                known = conn.execute(
                    "SELECT id, removed_at FROM items WHERE project=? AND passage_id=? "
                    f"AND (text=? OR id IN ({','.join('?' * len(same))})) ORDER BY removed_at IS NOT NULL, id DESC",
                    (number, copy["passage_id"], copy["text"], *same)).fetchone()
                if known is None:
                    names = (*_COPIED, "project", "query", "saved_at")
                    item = conn.execute(f"INSERT INTO items({', '.join(names)}) VALUES ({','.join('?' * len(names))})",
                                        (*(copy[c] for c in _COPIED), number, query, at)).lastrowid
                else:
                    item = known["id"]
                    if known["removed_at"] is not None:
                        conn.execute("UPDATE items SET removed_at=NULL, saved_at=? WHERE id=?", (at, item))
                conn.execute("COMMIT")
            except BaseException:
                conn.execute("ROLLBACK")
                raise
        return item

    @staticmethod
    def _plain(text: str) -> str:
        return text.replace("\r\n", "\n").replace("\r", "\n").strip()

    def _change(self, user: str, number: int, item: int, sql: str, *values) -> None:
        with closing(self._connect()) as conn:
            self._own(conn, user, number)
            if not conn.execute(f"UPDATE items SET {sql} WHERE id=? AND project=?", (*values, item, number)).rowcount:
                raise KeyError(item)

    def note(self, user: str, number: int, item: int, text: str, base: str) -> str:
        """Keep `text` as the item's note, unless the note is no longer the one with the
        fingerprint `base`; returns the new one's fingerprint."""
        text = self._plain(text)
        if len(text) > MAX_NOTE:
            raise Refused(LONG_NOTE)
        with closing(self._connect()) as conn:
            conn.execute("BEGIN IMMEDIATE")     # look and write in one step: two windows can't both win
            try:
                self._own(conn, user, number)
                row = conn.execute("SELECT note FROM items WHERE id=? AND project=?", (item, number)).fetchone()
                if row is None:
                    raise KeyError(item)
                if row["note"] != text and fingerprint(row["note"]) != base:
                    raise Changed(CHANGED)
                conn.execute("UPDATE items SET note=? WHERE id=?", (text, item))
                conn.execute("COMMIT")
            except BaseException:
                conn.execute("ROLLBACK")
                raise
        return fingerprint(text)

    def remove(self, user: str, number: int, item: int, at: float) -> None:
        self._change(user, number, item, "removed_at=?", at)
        with closing(self._connect()) as conn:
            conn.execute("DELETE FROM items WHERE removed_at < ?", (at - KEEP_REMOVED_DAYS * 86400,))

    def put_back(self, user: str, number: int, item: int) -> None:
        self._change(user, number, item, "removed_at=NULL")


def _number(text: str) -> int:
    if not (text.isascii() and text.isdigit() and len(text) < 16):
        raise HTTPException(404)
    return int(text)


class Projects:
    def __init__(self, site, search: RecordSearch):
        self.site, self.search = site, search
        self.store = Store(Path(site.data_dir) / FILE_NAME)

    def now(self) -> float:
        now = self.site.now()
        return now.timestamp() if isinstance(now, datetime) else float(now)

    def effective(self, passages: Sequence[Passage]) -> list[Effective]:
        """What each of these texts says with the corrections made to it (one passage may be here
        more than once, in more than one reading)."""
        if self.search.corrections is None:
            return [Effective(p.text) for p in passages]
        out = [Effective(p.text) for p in passages]
        left = list(range(len(passages)))
        while left:
            turn: dict[str, int] = {}             # each passage once per round
            for i in left:
                turn.setdefault(passages[i].passage_id, i)
            found = self.search.corrections.store.effective([passages[i] for i in turn.values()])
            for pid, i in turn.items():
                out[i] = found[pid]
            done = set(turn.values())
            left = [i for i in left if i not in done]
        return out

    def parts_now(self, items: Sequence[Item]) -> list[list[Effective]]:
        """For each item, what the copies it is made of say with the corrections made since."""
        flat = iter(self.effective([p for item in items for p in item.parts]))
        return [[next(flat) for _p in item.parts] for item in items]

    def text_now(self, item: Item, parts: Sequence[Effective]) -> str:
        """An item's text with the corrections made since it was saved."""
        if all(now.text == p.text for now, p in zip(parts, item.parts)):
            return item.text
        if len(parts) == 1:
            return parts[0].text
        try:
            return joined.join([replace(p, text=now.text) for p, now in zip(item.parts, parts)], before=item.before,
                               last=item.last, cutting=joined.Cutting(*item.cutting),
                               originals={p.passage_id: now.original for p, now in zip(item.parts, parts)}).text
        except ValueError:                        # joined by rules of another day: the copy is still right
            log.exception("projects: item %s could not be joined again", item.id)
            return item.text

    def same(self, items: Sequence[Item], groups: Iterable[Sequence[Passage]]) -> list[Item]:
        """Those of `items` that are a copy of one of `groups` as it reads now. A group is the
        passages joined into one text, or a passage alone."""
        groups = [tuple(group) for group in groups]
        asked = {tuple(p.passage_id for p in group) for group in groups}
        items = [item for item in items if item.ids in asked]
        if not items:
            return []
        flat = list({p.passage_id: p for group in groups for p in group}.values())
        now = {p.passage_id: e.text for p, e in zip(flat, self.effective(flat))}
        return [item for item, parts in zip(items, self.parts_now(items))
                if all(now[p.passage_id] in (e.text, p.text) for p, e in zip(item.parts, parts))]

    def saved(self, user: str, groups: Iterable[Sequence[Passage]]) -> dict[tuple[str, ...], str]:
        """{passage ids: what its button says} for those of `groups` in one of `user`'s projects."""
        groups = [tuple(group) for group in groups]
        names: dict[tuple[str, ...], dict[int, str]] = {}   # by project: one may hold two readings that now say the same
        for item in self.same(self.store.holding(user, [group[0].passage_id for group in groups]), groups):
            names.setdefault(item.ids, {})[item.project] = item.project_name
        return {ids: f"Saved in {next(iter(found.values()))}" if len(found) == 1 else f"Saved in {len(found)} projects"
                for ids, found in names.items()}

    def copy(self, first: str, to: str = "") -> tuple[Passage, tuple[Passage, ...], dict]:
        """(what is saved as one passage as it reads now, the passages it is made of, what an item
        keeps of it), for the passage `first` or, with `to`, for all from it to that one in their
        debate, joined; 404 when there is none."""
        try:
            ix, _stamp = self.search.open()
        except IndexMissing:
            raise HTTPException(404) from None
        try:
            passage = ix.passage(first) if first else None
            if passage is None:
                raise HTTPException(404)
            debate, unit, whole = ix.debate(passage.debate_id)
            cutting = joined.Cutting.of(ix.setting)
        except (KeyError, sqlite3.DatabaseError):
            raise HTTPException(404) from None
        finally:
            ix.close()
        ids = [p.passage_id for p in whole]
        start = ids.index(first)
        try:
            stop = ids.index(to, start) if to else start
        except ValueError:
            raise HTTPException(404) from None
        chosen, extra = whole[start:stop + 1], ""
        now = self.effective(chosen)
        members = tuple(replace(p, text=e.text) for p, e in zip(chosen, now))
        if len(members) == 1:
            passage = members[0]
        else:
            before, last = "", stop == len(whole) - 1
            if start:
                earlier = self.effective([whole[start - 1]])[0]
                before = earlier.original or earlier.text
            try:
                passage = joined.join(members, before=before, last=last, cutting=cutting,
                                      originals={p.passage_id: e.original for p, e in zip(members, now)}).as_passage()
            except ValueError:
                raise HTTPException(404) from None
            extra = json.dumps({"parts": [asdict(p) for p in members], "before": before, "last": last,
                                "cutting": astuple(cutting)})
        return passage, members, {
            "passage_id": passage.passage_id, "debate_id": debate.debate_id, "source": debate.source, "ordinal": passage.ordinal,
            "text": passage.text, "citation": passage.citation, "heading": debate.heading,
            "day": debate.date.isoformat(), "chamber": debate.chamber, "congress": unit.congress,
            "session": unit.session, "scanned": int(unit.scanned or any(p.scanned for p in members)),
            "pdf_url": passage.pdf_url, "details_url": unit.details_url, "joined": extra}

    def view(self, items: Sequence[Item]) -> list[dict]:
        """A project's items as the page and the spreadsheet show them."""
        stored: dict[str, Passage] = {}
        there = True
        try:
            ix, _stamp = self.search.open()
            try:
                stored = {pid: p for i in items for pid in i.ids if (p := ix.passage(pid)) is not None}
            except sqlite3.DatabaseError:
                there = False
            finally:
                ix.close()
        except IndexMissing:
            there = False
        whole = [i for i in items if all(pid in stored for pid in i.ids)]
        same = {item.id for item in self.same(whole, [[stored[pid] for pid in i.ids] for i in whole])}
        labels = self.search.corrected_labels(list(stored.values()))
        entries = []
        for item, parts in zip(items, self.parts_now(items)):
            text = self.text_now(item, parts)
            info = source_info(self.search.registry, item.source)
            passage = next((stored[pid] for pid in item.ids if pid in stored), None)
            said = dict.fromkeys(labels[pid] for pid in item.ids if pid in labels)
            spans = search_mod.highlights([text], search_mod.highlight_terms(item.query))[0]
            stamp, when = _when(item.saved_at)
            day = date.fromisoformat(item.day)
            entries.append({
                "item": item, "text": text, "spans": spans, "passage": passage, "source": info.label,
                "kind": chamber_label(item.chamber, info.chamber_labels), "day": long_date(day),
                "congress": congress_label(item.congress, item.session), "stamp": stamp, "when": when,
                "corrected": ". ".join(said) if item.id in same else None,
                "whole": "Whole debate" if info.group == RECORD_GROUP else "Whole statute",
                "state": None if not there or item.id in same else DIFFERS if all(pid in stored for pid in item.ids)
                else GONE})
        return entries


def add_routes(app, *, site, render, require_csrf, search: RecordSearch) -> Projects:
    mine = Projects(site, search)
    search.projects = mine
    store = mine.store

    def found(call, *args):
        """`call(*args)`, with a project or passage that isn't this person's as Not found."""
        try:
            return call(*args)
        except KeyError:
            raise HTTPException(404) from None

    def to_project(number: int, order: str = "", *, item: int | None = None, removed: int | None = None) -> RedirectResponse:
        """To the project's page, in the order it was in, at an item or saying one was removed."""
        asked = {"order": order if order in ORDERS and order != "saved" else None, "removed": removed}
        query = urlencode({name: value for name, value in asked.items() if value is not None})
        return RedirectResponse(f"/record/projects/{number}" + (f"?{query}" if query else "")
                                + (f"#item-{item}" if item is not None else ""), status_code=303)

    # ---- saving a passage --------------------------------------------------------------------
    def save_page(request: Request, passage: Passage, members: tuple[Passage, ...], q: str, part: str, *, message: str | None = None,
                  problem: str | None = None, name: str = "", status: int = 200):
        user = request.state.user
        held = {i.project for i in mine.same(store.holding(user, [passage.passage_id]), [members])}
        ids = tuple(p.passage_id for p in members)
        return render(request, "_record_save.html" if part == "1" else "record_save.html", {
            "passage": passage, "to": ids[-1] if len(ids) > 1 else "", "q": q, "message": message, "problem": problem, "name": name, "max_name": MAX_NAME,
            "rows": [{"project": p, "held": p.id in held, "count": count_text(p.count)} for p in store.projects(user)],
            "label": mine.saved(user, [members]).get(ids, SAVE_LABEL)}, status)

    @app.get("/record/save")
    def save_form(request: Request, p: str = "", to: str = "", q: str = "", part: str = ""):
        """The box to save a passage from, or with `to` all of them from `p` to that one as one text."""
        passage, members, _copy = mine.copy(p, to)
        return save_page(request, passage, members, q[:MAX_QUERY], part)

    @app.post("/record/save")
    def save(request: Request, csrf: str = Form(""), p: str = Form(""), q: str = Form(""), project: str = Form(""),
             name: str = Form(""), to: str = Form(""), part: str = Form("")):
        """Save the passage to `project`, or to the one called `name`, made when there is none."""
        require_csrf(request, csrf)
        user, q = request.state.user, q[:MAX_QUERY]
        passage, members, copy = mine.copy(p, to)
        if project:
            number = _number(project)
        else:
            try:
                number = store.create(user, name, mine.now(), existing=True)
            except Refused as exc:
                return save_page(request, passage, members, q, part, problem=str(exc), name=name, status=400)
        known = [i for gone in (False, True) for i in store.holding(user, [p], removed=gone)]
        found(store.add, user, number, copy, q, mine.now(), [i.id for i in mine.same(known, [members])])
        return save_page(request, passage, members, q, part, message=f"Saved to {store.project(user, number).name}.")

    @app.post("/record/unsave")
    def unsave(request: Request, csrf: str = Form(""), p: str = Form(""), q: str = Form(""), project: str = Form(""),
               to: str = Form(""), part: str = Form("")):
        require_csrf(request, csrf)
        user, number = request.state.user, _number(project)
        passage, members, _copy = mine.copy(p, to)
        name = found(store.project, user, number).name
        for each in mine.same(store.holding(user, [passage.passage_id]), [members]):
            if each.project == number:
                found(store.remove, user, number, each.id, mine.now())
        return save_page(request, passage, members, q[:MAX_QUERY], part, message=f"Removed from {name}.")

    # ---- the list of projects ----------------------------------------------------------------
    def list_page(request: Request, *, problem: str | None = None, name: str = "", status: int = 200):
        rows = []
        for p in store.projects(request.state.user):
            stamp, when = _when(p.last) if p.last is not None else (None, None)
            rows.append({"project": p, "count": count_text(p.count), "stamp": stamp, "when": when})
        return render(request, "record_projects.html", {"rows": rows, "problem": problem, "name": name,
                                                        "max_name": MAX_NAME}, status)

    @app.get("/record/projects")
    def projects_page(request: Request):
        return list_page(request)

    @app.post("/record/projects")
    def project_new(request: Request, csrf: str = Form(""), name: str = Form("")):
        require_csrf(request, csrf)
        try:
            return to_project(store.create(request.state.user, name, mine.now()))
        except Refused as exc:
            return list_page(request, problem=str(exc), name=name, status=400)

    # ---- one project -------------------------------------------------------------------------
    def opened(request: Request, number: int) -> tuple[Project, str, list[dict]]:
        project = found(store.project, request.state.user, number)
        order = request.query_params.get("order", "")
        order = order if order in ORDERS else "saved"
        items = found(store.items, request.state.user, number)
        if order == "date":
            items = sorted(items, key=lambda i: (i.day, i.debate_id, i.ordinal))
        return project, order, mine.view(items)

    def project_page(request: Request, number: int, *, problem: str | None = None, name: str | None = None,
                     draft: tuple[int, str] | None = None, status: int = 200):
        project, order, entries = opened(request, number)
        gone = request.query_params.get("removed", "")
        gone = gone if gone.isascii() and gone.isdigit() and all(str(e["item"].id) != gone for e in entries) else None
        return render(request, "record_project.html", {
            "project": project, "entries": entries, "count": count_text(len(entries)), "problem": problem, "fingerprint": fingerprint,
            "name": project.name if name is None else name, "draft": draft, "max_name": MAX_NAME, "max_note": MAX_NOTE,
            "orders": ORDERS, "order": order, "removed": gone, "helpers": _Helpers}, status)

    @app.get("/record/projects/{number}")
    def project_open(request: Request, number: str):
        return project_page(request, _number(number))

    @app.get("/record/projects/{number}/export.xlsx")
    def project_export(request: Request, number: str):
        project, _order, entries = opened(request, _number(number))
        rows = [(e["item"].citation, e["item"].heading, e["item"].day, e["kind"], e["source"], e["text"],
                 e["item"].note, e["item"].query, e["when"], e["item"].pdf_url, e["item"].details_url) for e in entries]
        name = re.sub(r"[^A-Za-z0-9]+", "-", project.name).strip("-").lower() or "project"
        return spreadsheet("Saved passages", EXPORT_COLUMNS, rows, f"{name}-{site.now().date().isoformat()}.xlsx")

    @app.post("/record/projects/{number}/rename")
    def project_rename(request: Request, number: str, csrf: str = Form(""), name: str = Form(""), order: str = Form("")):
        require_csrf(request, csrf)
        try:
            found(store.rename, request.state.user, _number(number), name)
        except Refused as exc:
            return project_page(request, _number(number), problem=str(exc), name=name, status=400)
        return to_project(_number(number), order)

    @app.post("/record/projects/{number}/delete")
    def project_delete(request: Request, number: str, csrf: str = Form("")):
        require_csrf(request, csrf)
        found(store.delete, request.state.user, _number(number))
        return RedirectResponse("/record/projects", status_code=303)

    @app.post("/record/projects/{number}/note")
    def item_note(request: Request, number: str, csrf: str = Form(""), item: str = Form(""), note: str = Form(""),
                  base: str = Form(""), order: str = Form(""), part: str = Form("")):
        """Keep a note on a passage. `part`: asked by the page's script, which wants only the outcome."""
        require_csrf(request, csrf)
        try:
            now = found(store.note, request.state.user, _number(number), _number(item), note, base)
        except Refused as exc:
            if part == "1":
                return JSONResponse({"message": str(exc)}, 409 if isinstance(exc, Changed) else 400)
            return project_page(request, _number(number), problem=str(exc), draft=(_number(item), note),
                                status=409 if isinstance(exc, Changed) else 400)
        if part == "1":
            return JSONResponse({"message": "Note saved.", "base": now})
        return to_project(_number(number), order, item=_number(item))

    @app.post("/record/projects/{number}/remove")
    def item_remove(request: Request, number: str, csrf: str = Form(""), item: str = Form(""), order: str = Form("")):
        require_csrf(request, csrf)
        found(store.remove, request.state.user, _number(number), _number(item), mine.now())
        return to_project(_number(number), order, removed=_number(item))

    @app.post("/record/projects/{number}/put-back")
    def item_put_back(request: Request, number: str, csrf: str = Form(""), item: str = Form(""), order: str = Form("")):
        require_csrf(request, csrf)
        found(store.put_back, request.state.user, _number(number), _number(item))
        return to_project(_number(number), order, item=_number(item))

    return mine
