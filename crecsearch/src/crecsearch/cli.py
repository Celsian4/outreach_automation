"""`crecsearch` command line: index, search, inspect, pause, status, sources, config, sync, update.

Exit codes: 0 ok, 1 error (a message, no traceback), 2 usage, 3 `index` finished incomplete.
Everything that touches the world (environment, registry, govinfo client, embedder, rsync/ssh,
re-exec, prompts, today's date) is in `Deps`, so tests run with fakes. The embedding model is
only built by `index` and `update`, so the other commands work without sentence_transformers.
"""
from __future__ import annotations

import argparse
import logging
import os
import re
import shlex
import shutil
import signal
import sqlite3
import subprocess
import sys
import threading
import time
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path
from typing import Callable, Mapping, Sequence

from crecsearch import govinfo, indexer
from crecsearch.config import DEFAULTS, REBUILD_SETTINGS, Config
from crecsearch.embed import ModelNotInstalled
from crecsearch.groups import RECORD_CHAMBERS, RECORD_GROUP, search_groups  # noqa: F401 (RECORD_GROUP: kept importable from here)
from crecsearch.index import DB_NAME, Index, IndexBusy, IndexMissing, remove_old, swap_in
from crecsearch.progress import Progress, Status
from crecsearch.sources import DEFAULT_REGISTRY, Registry
from crecsearch.sources.statutes import KINDS as _statute_kinds

__all__ = ["main", "Deps"]

RUNNING_NAME = "RUNNING"
# Written by crecsearch/scripts/pack_for_colab.sh when the index is packed to be embedded elsewhere (Colab):
# while it exists no run may change this copy (only one copy may be worked on at a time).
MOVED_NAME = "MOVED"
CAFFEINATED = "CRECSEARCH_CAFFEINATED"
DEFAULT_HOME = "~/CRECSearch"
RELIST_BACK_DAYS = 7
FIRST_DAY = date(1800, 1, 1)
SYNC_MARKER = ".sync-incoming"
# What ssh runs on the server: a root-owned wrapper (deploy/setup.sh installs it) that starts
# `crecsearch swap-in` inside the indexer container; see docs/web-setup.md.
DEFAULT_REMOTE_COMMAND = "sudo /usr/local/bin/crecsearch-swap-in"


class CliError(Exception):
    """A problem to report as one line; `code` is the exit code (1 error, 2 usage)."""

    def __init__(self, message: str, code: int = 1):
        super().__init__(message)
        self.code = code


def _run(argv: Sequence[str]) -> int:
    return subprocess.run(list(argv)).returncode


def _capture(argv: Sequence[str]) -> tuple[int, str]:
    """Run a command, returning its exit code and standard output."""
    r = subprocess.run(list(argv), capture_output=True, text=True)
    return r.returncode, r.stdout


def _make_client(key: str, rate_share: float):
    return govinfo.GovInfo(key, rate_share=rate_share)


def _make_embedder(cfg: Config):
    """The real model (imported only now, so other commands don't need torch)."""
    from crecsearch.embed import Embedder

    cores = cfg.int("cpu_cores")
    try:
        import torch
        torch.set_num_threads(cores if cores > 0 else max(1, (os.cpu_count() or 2) - 1))
    except Exception:
        pass
    return Embedder(cfg.get("model"), cfg.int("dims"), revision=cfg.get("model_revision") or None,
                    dtype=cfg.get("embed_dtype"), batch=cfg.int("embed_batch"),
                    clear_every=cfg.int("embed_clear_every"), tokens=cfg.int("embed_tokens"))


_line_editing = False


def _read_line(prompt: str) -> str:
    """One line typed at a search session's prompt. In a terminal, readline gives the arrow keys
    (edit the line, step back through earlier searches). Read from a file or a pipe, there is no
    prompt, so the output holds only the results."""
    global _line_editing
    if not sys.stdin.isatty():
        return input()
    if not _line_editing:
        try:
            import readline  # noqa: F401  (input() uses it once imported)
        except ImportError:
            pass
        _line_editing = True
    return input(prompt)


def _execv(argv: list[str], env: dict) -> None:
    os.execvpe(argv[0], argv, env)


@dataclass
class Deps:
    env: Mapping[str, str] = field(default_factory=lambda: os.environ)
    registry: Registry = DEFAULT_REGISTRY
    platform: str = sys.platform
    today: Callable[[], date] = date.today
    run: Callable[[Sequence[str]], int] = _run
    make_client: Callable = _make_client
    make_embedder: Callable = _make_embedder
    execv: Callable = _execv
    ask: Callable[[str], str] = input
    capture: Callable[[Sequence[str]], tuple[int, str]] = _capture
    read_line: Callable[[str], str] = _read_line
    open_url: Callable[[str], object] = lambda url: __import__("webbrowser").open(url)
    # runs the viewer's server until Ctrl+C (tests replace it to return at once)
    serve: Callable[[object], None] = lambda server: server.serve_forever()


def _err(message: str) -> None:
    print(message, file=sys.stderr)


# ---- helpers -------------------------------------------------------------------------------
def _home(args, deps: Deps) -> Path:
    return Path(args.home or deps.env.get("CRECSEARCH_HOME") or DEFAULT_HOME).expanduser()


def _config(home: Path) -> Config:
    """The index settings, read without opening the Index writable."""
    return indexer._read_config(home)


def _has_index(home: Path) -> bool:
    return (home / DB_NAME).is_file()


def _alive(pid: int) -> bool:
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    return True


def _running_pid(home: Path) -> int | None:
    try:
        pid = int((home / RUNNING_NAME).read_text().strip())
    except (OSError, ValueError):
        return None
    return pid if _alive(pid) else None


def _moved_note(home: Path) -> str | None:
    """The text of home/MOVED (why and when the index was packed to go elsewhere), if any."""
    try:
        return (home / MOVED_NAME).read_text().strip() or "(no details)"
    except OSError:
        return None


def _refuse_moved(home: Path) -> None:
    note = _moved_note(home)
    if note is not None:
        raise CliError(
            f"This index was packed to be worked on elsewhere: {note}\n"
            f"Only one copy may be worked on at a time. Bring the copy back with "
            f"crecsearch/scripts/unpack_from_colab.sh; if that copy is abandoned, delete {home / MOVED_NAME} "
            f"to work on this one again.")


class _Running:
    """`home/RUNNING` holds the pid of the index run in progress (sync refuses while it lives)."""

    def __init__(self, home: Path):
        self.home = home
        self.path = home / RUNNING_NAME

    def __enter__(self):
        _refuse_moved(self.home)
        self.home.mkdir(parents=True, exist_ok=True)
        pid = _running_pid(self.home)
        if pid is not None and pid != os.getpid():
            raise CliError(f"An index run is already running here (pid {pid}).")
        self.path.write_text(str(os.getpid()))
        return self

    def __exit__(self, *exc):
        self.path.unlink(missing_ok=True)


def _available_message(deps: Deps) -> str:
    return "Available sources: " + ", ".join(deps.registry.available())


def _check_sources(names: Sequence[str], deps: Deps) -> None:
    for name in names:
        if name not in deps.registry.available():
            raise CliError(f"Unknown source {name!r}. {_available_message(deps)}", 2)


def _key(deps: Deps, names: Sequence[str] | None = None) -> str:
    """The govinfo key; "" when every source in `names` needs none (Internet Archive sources,
    `needs_key = False`), so those can run without one."""
    key = govinfo.load_key(deps.env, govinfo.KEY_FILE)
    if key:
        return key
    if names and all(getattr(deps.registry.get(n), "needs_key", True) is False for n in names):
        return ""
    raise CliError(govinfo.NO_KEY)


def _duration(seconds: float | None) -> str:
    if seconds is None:
        return "unknown"
    seconds = int(seconds)
    h, rest = divmod(seconds, 3600)
    return f"{h}h {rest // 60}m" if h else f"{rest // 60}m {rest % 60}s"


LOG_NAME = "index-warnings.log"  # in the index folder, unless index --log names another file
LOG_ENV = "CRECSEARCH_LOG"       # (read by worker processes: crecsearch.prepare)
_log_handler: logging.Handler | None = None


def _log_to(path: Path) -> None:
    """Everything crecsearch logs (page-number notes, refusals, download changes) goes to
    `path` (appended), not the console."""
    global _log_handler
    _close_log()
    path.parent.mkdir(parents=True, exist_ok=True)
    handler = logging.FileHandler(path, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(name)s: %(message)s",
                                           "%Y-%m-%d %H:%M:%S"))
    handler._crecsearch = True
    root = logging.getLogger("crecsearch")
    for h in [h for h in root.handlers if getattr(h, "_crecsearch", False)]:
        root.removeHandler(h)
    root.addHandler(handler)
    root.setLevel(logging.INFO)
    root.propagate = False
    os.environ[LOG_ENV] = str(path)
    _log_handler = handler


def _close_log() -> None:
    global _log_handler
    if _log_handler is not None:
        logging.getLogger("crecsearch").removeHandler(_log_handler)
        _log_handler.close()
        _log_handler = None
        logging.getLogger("crecsearch").propagate = True


class _Bar:
    """A progress bar (tqdm, on stderr) in place of the status lines."""

    def __init__(self):
        self.bar = None

    def __call__(self, status: Status) -> None:
        from tqdm import tqdm

        done = sum(c["indexed"] for c in status.counts.values())
        if self.bar is None:
            self.bar = tqdm(total=done + status.remaining, initial=done, unit="units",
                            dynamic_ncols=True, file=sys.stderr)
        self.bar.total = done + status.remaining
        self.bar.n = done
        self.bar.set_postfix_str(f"{status.passages_per_sec:.0f} passages/s, "
                                 f"{status.passages_done:,} passages", refresh=False)
        self.bar.refresh()

    def close(self) -> None:
        if self.bar is not None:
            self.bar.close()
            self.bar = None


def _status_printer(progress: str):
    """`progress` bar, lines, or auto (a bar when stderr is a terminal and tqdm is installed)."""
    try:
        import tqdm  # noqa: F401  (installed with the embed extra, by sentence-transformers)
    except ImportError:
        return _print_status_line
    if progress == "auto":
        progress = "bar" if sys.stderr.isatty() else "lines"
    return _Bar() if progress == "bar" else _print_status_line


def _print_status_line(status: Status) -> None:
    done = sum(c["indexed"] for c in status.counts.values())
    print(f"[{status.state}] {done} units indexed, {status.remaining} to go, "
          f"{status.passages_done} passages, {status.passages_per_sec:.1f} passages/s, "
          f"finish in {_duration(status.eta_seconds)}", flush=True)


def _finish_run(status: Status) -> int:
    if status.state == "paused":
        for reason in status.reasons:
            print(f"  {reason}")
        print("Paused. Run the same command to resume.")
        return 0
    if status.state == "incomplete":
        print("Finished, but not everything was indexed:")
        for reason in status.reasons:
            print(f"  {reason}")
        print("Run the same command again to retry.")
        return 3
    print("Done.")
    return 0


def _enabled_names(cfg: Config, deps: Deps) -> list[str]:
    return [n for n in sorted(cfg.sources_enabled) if n in deps.registry.available()]


def _end_for(to_year: int | None, today: date) -> date:
    return today if to_year is None else min(date(to_year, 12, 31), today)


# ---- index / update --------------------------------------------------------------------------
def _go(home: Path, deps: Deps, *, sources: list[str], start: date, end: date, only=None,
        relist_years=(), retry_failed=False, on_status=None) -> Status:
    """Run the indexer with the real client and embedder for the settings stored at `home`."""
    cfg = _config(home)
    client = None  # embedding alone never asks govinfo, so it needs no key (e.g. on Colab)
    if only != "embed":
        client = deps.make_client(_key(deps, sources), cfg.int("rate_share_pct") / 100)
    _show_download_changes()
    embedder = deps.make_embedder(cfg) if only != "download" else None
    return indexer.run(home, client, embedder, sources=sources, start=start, end=end,
                       stop=threading.Event(), on_status=on_status or _print_status_line, only=only,
                       registry=deps.registry, relist_years=relist_years,
                       retry_failed=retry_failed, on_retry=_print_retry)


def _show_download_changes() -> None:
    """Print the indexer's changes of downloads at once (INFO, logger crecsearch.downloads)
    on stderr, without turning on INFO for anything else."""
    logger = logging.getLogger("crecsearch.downloads")
    logger.setLevel(logging.INFO)
    if _log_handler is not None:
        return  # (to the log file, with everything else)
    if not any(getattr(h, "_crecsearch", False) for h in logger.handlers):
        handler = logging.StreamHandler(sys.stderr)
        handler.setFormatter(logging.Formatter("%(asctime)s %(message)s", "%H:%M:%S"))
        handler._crecsearch = True
        logger.addHandler(handler)


def _downloads_text(d: dict) -> str:
    text = f"Downloads: {d.get('workers')} at once ({'adaptive' if d.get('adaptive') else 'fixed'})"
    if d.get("ceiling") is not None:
        text += f", ceiling {d['ceiling']:g} (govinfo asked to slow down)"
    if d.get("mbps") is not None:
        text += f"; {d['mbps']:.2f} MB/s over the last check"
    return text


def _print_retry(from_raw: int, again: int) -> None:
    print(f"{from_raw} failed unit(s) to parse again from their raw files, {again} to download again.")


def _under_caffeinate(argv: Sequence[str], deps: Deps) -> None:
    """On a Mac, restart this command under `caffeinate -i` so sleep doesn't stop the run."""
    if deps.platform != "darwin" or deps.env.get(CAFFEINATED):
        return
    env = dict(deps.env)
    env[CAFFEINATED] = "1"
    deps.execv(["caffeinate", "-i", sys.executable, "-m", "crecsearch", *argv], env)


def cmd_index(args, deps: Deps, argv: Sequence[str]) -> int:
    home = _home(args, deps)
    if args.rebuild:
        if (args.source or args.from_year is not None or args.to_year is not None or args.only
                or args.retry_failed):
            raise CliError("--rebuild takes no --source, --from, --to, --only or --retry-failed.", 2)
    _check_sources(args.source or [], deps)
    if args.only != "embed" or args.rebuild:
        _key(deps, args.source)  # fail before restarting under caffeinate or loading a model
    _refuse_moved(home)
    _under_caffeinate(argv, deps)
    if args.rebuild:
        return _rebuild(home, deps)
    cfg = _config(home)
    names = args.source or _enabled_names(cfg, deps)
    if not names:
        raise CliError(f"No enabled sources are available. {_available_message(deps)}\n"
                       "Add one with: crecsearch sources add NAME")
    start = date(args.from_year, 1, 1) if args.from_year is not None else FIRST_DAY
    end = _end_for(args.to_year, deps.today())
    if start > end:
        raise CliError("--from is after --to.", 2)
    _log_to(Path(args.log).expanduser() if args.log else home / LOG_NAME)
    printer = _status_printer(args.progress)
    with _Running(home):
        try:
            status = _go(home, deps, sources=names, start=start, end=end, only=args.only,
                         retry_failed=args.retry_failed, on_status=printer)
        finally:
            if isinstance(printer, _Bar):
                printer.close()
        print(f"Warnings and page-number notes: {Path(args.log).expanduser() if args.log else home / LOG_NAME}")
        return _finish_run(status)


def _last_indexed(home: Path) -> date | None:
    conn = sqlite3.connect((home / DB_NAME).absolute().as_uri() + "?mode=ro", uri=True, timeout=30)
    try:
        row = conn.execute("SELECT max(date) FROM units").fetchone()
    except sqlite3.OperationalError:
        return None
    finally:
        conn.close()
    return date.fromisoformat(row[0]) if row and row[0] else None


def _first_daily_year(home: Path) -> int | None:
    conn = sqlite3.connect((home / DB_NAME).absolute().as_uri() + "?mode=ro", uri=True, timeout=30)
    try:
        row = conn.execute("SELECT min(year) FROM units WHERE edition='daily'").fetchone()
    except sqlite3.OperationalError:
        return None
    finally:
        conn.close()
    return row[0] if row else None


def cmd_update(args, deps: Deps, argv: Sequence[str]) -> int:
    """The server's nightly run: new issues since a week before the last indexed day, and a
    fresh listing of this and last year, without keeping raw files. With an enabled bound-edition
    source it also runs over every year whose daily edition is still indexed, so bound parts GPO
    publishes years later are found and the year swapped over (the indexer lists only the bound
    years not yet covered; the rest is skipped as already listed)."""
    home = _home(args, deps)
    if not _has_index(home):
        raise CliError(f"No Record index at {home}; run crecsearch sync from the Mac first.")
    _refuse_moved(home)
    today = deps.today()
    last = _last_indexed(home)
    start = date(today.year - 1, 1, 1)
    if last is not None:
        start = min(start, last - timedelta(days=RELIST_BACK_DAYS))
    names = _enabled_names(_config(home), deps)
    if not names:
        raise CliError(f"No enabled sources are available. {_available_message(deps)}")
    bound_from = [deps.registry.get(n).years[0] for n in names
                  if indexer.edition_of(deps.registry.get(n)) == "bound"]
    first_daily = _first_daily_year(home)
    if bound_from and first_daily is not None:
        start = min(start, date(max(first_daily, min(bound_from)), 1, 1))
    with _Running(home):
        with Index(home) as ix:
            if ix.config.get("keep_raw") != "0":
                ix.config.set("keep_raw", 0)
        status = _go(home, deps, sources=names, start=start, end=today,
                     relist_years={today.year, today.year - 1})
        remove_old(home)
        return _finish_run(status)


# ---- rebuild -----------------------------------------------------------------------------------
def _rebuild_dirs(home: Path) -> list[Path]:
    return sorted(home.parent.glob(f"{home.name}.rebuild-*"))


def _prepare_rebuild(home: Path, new: Path) -> None:
    """Make `new` a fresh index with home's settings and progress, every unit with raw files
    ready to embed (the rest to download); it shares home's raw files through a symlink."""
    raw = home / indexer.RAW_DIR
    new.mkdir(parents=True)
    rows = []
    if _has_index(home):
        src = sqlite3.connect((home / DB_NAME).absolute().as_uri() + "?mode=ro", uri=True, timeout=30)
        try:
            rows = src.execute("SELECT name, value FROM meta").fetchall()
        finally:
            src.close()
    with Index(new) as ix:
        ix.conn.executemany("INSERT OR REPLACE INTO meta(name, value) VALUES (?, ?)", rows)
        ix.config.set("keep_raw", 1)  # the rebuilt index must keep the raw files it takes over
    old_progress = home / indexer.PROGRESS_NAME
    if old_progress.is_file():
        src = sqlite3.connect(old_progress, timeout=30)
        dst = sqlite3.connect(new / indexer.PROGRESS_NAME)
        try:
            src.backup(dst)
        finally:
            src.close()
    else:
        dst = sqlite3.connect(new / indexer.PROGRESS_NAME)
        dst.close()
        Progress(new / indexer.PROGRESS_NAME).close()
        dst = sqlite3.connect(new / indexer.PROGRESS_NAME)
    try:
        units = dst.execute("SELECT source, unit_id, package_id FROM units").fetchall()
        reset = []
        for source, unit_id, package_id in units:
            try:
                js, htm = indexer.raw_paths(home, indexer.UnitRef(source, package_id, unit_id))
                stage = "downloaded" if js.is_file() and htm.is_file() else "listed"
            except ValueError:
                stage = "listed"
            reset.append((stage, time.time(), source, unit_id))
        dst.executemany("UPDATE units SET stage=?, attempts=0, last_error=NULL, updated=? "
                        "WHERE source=? AND unit_id=?", reset)
        dst.execute("DELETE FROM batches")
        dst.execute("DELETE FROM errors")
        dst.execute("DELETE FROM meta WHERE name='run_started'")
        dst.commit()
    finally:
        dst.close()
    os.symlink(raw.absolute(), new / indexer.RAW_DIR)


def _rebuild(home: Path, deps: Deps) -> int:
    raw = home / indexer.RAW_DIR
    with _Running(home):  # first, so a refused run leaves no half-made rebuild folder
        existing = _rebuild_dirs(home)
        if not existing and not (raw.is_dir() and any(raw.iterdir())):
            raise CliError(f"A rebuild needs the raw files kept in {raw}, and there are none "
                           "(keep_raw was 0). Run crecsearch index from the start instead.")
        if existing:
            new = existing[-1]
            print(f"Resuming the rebuild in {new}")
        else:
            new = home.parent / f"{home.name}.rebuild-{int(time.time())}"
            try:
                _prepare_rebuild(home, new)
            except BaseException:
                import shutil
                shutil.rmtree(new, ignore_errors=True)
                raise
            print(f"Rebuilding into {new}")
        names = _enabled_names(_config(new), deps)
        if not names:
            raise CliError(f"No enabled sources are available. {_available_message(deps)}")
        status = _go(new, deps, sources=names, start=FIRST_DAY, end=deps.today())
        if status.state != "done":
            return _finish_run(status)
        _swap_rebuilt(home, new)
    print(f"The rebuilt index is now in {home}; the old one is kept as {home.name}.old-<time> "
          "beside it. Delete it when you're satisfied.")
    return 0


def _swap_rebuilt(home: Path, new: Path) -> None:
    """Give `new` the raw files (a move on the same disk), then swap it in for `home`."""
    link = new / indexer.RAW_DIR
    raw = home / indexer.RAW_DIR
    moved = raw.is_dir()
    if link.is_symlink():
        link.unlink()
    if moved:
        os.rename(raw, link)
    try:
        old = swap_in(new, home)
    except BaseException:
        if moved:
            os.rename(link, raw)
            os.symlink(raw.absolute(), link)
        raise
    if old is not None:
        (old / RUNNING_NAME).unlink(missing_ok=True)


# ---- pause / status ------------------------------------------------------------------------------
def cmd_pause(args, deps: Deps, argv) -> int:
    home = _home(args, deps)
    for d in [home, *_rebuild_dirs(home)]:
        if d.is_dir() or d == home:
            d.mkdir(parents=True, exist_ok=True)
            (d / indexer.PAUSE_NAME).write_text("")
    print("Pausing: a running index stops after its current batch and saves.")
    return 0


CHAMBERS = RECORD_CHAMBERS
STATUTE_KINDS = _statute_kinds


def _links() -> bool:
    """Terminal hyperlinks (OSC 8) only when printing to a terminal that isn't `dumb`."""
    return sys.stdout.isatty() and os.environ.get("TERM") != "dumb"


def _link(text: str, url: str, on: bool) -> str:
    return f"\x1b]8;;{url}\x1b\\{text}\x1b]8;;\x1b\\" if on and url else text


def _excerpt(text: str, width: int) -> str:
    text = " ".join(text.split())
    return text if len(text) <= width else text[:width].rsplit(" ", 1)[0] + " ..."


def _search_groups(args, registry: Registry, indexed) -> list[tuple[str, frozenset, frozenset | None]]:
    """(title, sources, chambers) per list of results (see crecsearch.groups.search_groups): a
    source's hidden chambers (private laws) stay out unless --private; --chamber applies to the
    groups that have that chamber."""
    groups = search_groups(registry, indexed, sources=args.source, private=args.private,
                           no_index_pages=args.no_index_pages)
    if args.chamber:
        groups = [g for g in (g.narrowed(args.chamber) for g in groups) if g is not None]
    return [(g.title, g.sources, g.chambers) for g in groups]


SESSION_PROMPT = "search> "
SESSION_QUIT = ("quit", "exit", "q")
SESSION_HELP = ("help", "?", "-h", "--help")


def cmd_search(args, deps: Deps, argv) -> int:
    """Search the index from Terminal, read-only (a run may be going): ranked debates, each with
    its date, chamber, heading, citation and best passages; the Record and the Statutes in
    separate lists. With no query, a session: the model is loaded once and each line typed is
    a search (with its own options, on top of the ones the session started with)."""
    home = _home(args, deps)
    if not _has_index(home):
        raise CliError(f"No index in {home}.", 1)
    if not args.query:
        return _search_session(args, deps, home)
    embedder = deps.make_embedder(_config(home))
    _print_search(args, deps, home, embedder)
    return 0


def _print_search(args, deps: Deps, home: Path, embedder) -> None:
    from crecsearch.search import Filters, SearchSettings, search

    query = " ".join(args.query)
    settings = SearchSettings(results=args.results, meaning_pct=args.meaning, run_length=args.neighbors,
                              run_weight_pct=args.neighbors_weight)
    links = _links()
    with Index(home, readonly=True) as ix:
        groups = _search_groups(args, deps.registry, ix.coverage())
        found = [(title, search(ix, embedder, query, settings=settings,
                                filters=Filters(args.from_year, args.to_year, chambers, sources)))
                 for title, sources, chambers in groups]
    shown = [(t, f) for t, f in found if f.debates]
    if not shown:
        ms = sum(f.elapsed_ms for _, f in found)
        print(f"No debates found for {query!r} ({ms} ms).")
        return
    for title, f in shown:
        if len(found) > 1:
            print(f"{title}:")
        print(f"{len(f.debates)} debates for {query!r} ({f.elapsed_ms} ms):\n")
        for k, hit in enumerate(f.debates, 1):
            d = hit.debate
            print(f"{k}. {d.date}  {d.chamber.replace('-', ' ').title()}  {d.heading[:100]}")
            for ph in hit.passages[:args.passages]:
                print(f"     {_link(ph.passage.citation, ph.passage.pdf_url, links)}")
                print(f"     {_excerpt(ph.passage.text, args.width)}")
            if hit.passages and hit.passages[0].passage.pdf_url:
                print(f"     PDF: {hit.passages[0].passage.pdf_url}")
            print()


def _session_parser() -> argparse.ArgumentParser:
    """What one line of a search session may hold: the query and any `search` options. Options
    left out are not set here (SUPPRESS), so the session's own values stand for them."""
    p = _Parser(prog="search>", usage="WHAT TO SEARCH FOR [options]", add_help=False,
                description="Each line is one search. Options on a line apply to that search only; "
                            "the rest come from how the session was started. "
                            "quit (or Ctrl-D) ends the session; Ctrl-C stops a search that is running.")
    p.add_argument("query", nargs="*", help="what you are looking for, in plain English")
    _add_search_options(p)
    for action in p._actions:
        action.default = argparse.SUPPRESS
    return p


def _session_words(line: str, parser: argparse.ArgumentParser) -> list[str]:
    """A line split like a shell would, but "a phrase" keeps its double quotes: they make it
    required (`crecsearch.search.query_phrases`). An option's value loses them. A lone apostrophe,
    as in Lincoln's, just splits on spaces."""
    try:
        words = shlex.split(line, posix=False)
    except ValueError:
        words = line.split()
    takes_value = {name for action in parser._actions if action.nargs != 0 for name in action.option_strings}
    out: list[str] = []
    for word in words:
        if word.startswith("-") or (out and out[-1] in takes_value):
            word = word.replace('"', "").replace("'", "")
        elif len(word) > 1 and word[0] == word[-1] == "'":
            word = word[1:-1]
        out.append(word)
    return out


def _search_session(args, deps: Deps, home: Path) -> int:
    parser = _session_parser()
    print("Loading the search model ...", flush=True)
    embedder = deps.make_embedder(_config(home))
    print("Model loaded. Type what to search for, with any search options, for example:\n"
          "  tariff on wheat --from 1890 --to 1910 -n 5\n"
          "help lists the options; quit or Ctrl-D ends the session.\n", flush=True)
    while True:
        try:
            line = deps.read_line(SESSION_PROMPT)
        except (EOFError, KeyboardInterrupt):
            print()
            return 0
        line = line.strip()
        if not line:
            continue
        if line.lower() in SESSION_QUIT:
            return 0
        if line.lower() in SESSION_HELP:
            print(parser.format_help())
            continue
        try:
            given = parser.parse_args(_session_words(line, parser))
        except CliError as exc:
            _err(str(exc))
            continue
        one = argparse.Namespace(**{**vars(args), **vars(given)})
        if not one.query:
            _err("Type what to search for, then any options (help lists them).")
            continue
        try:
            _print_search(one, deps, home, embedder)
        except KeyboardInterrupt:
            _err("Stopped that search.")
        except (IndexMissing, OSError, ValueError, KeyError, RuntimeError, sqlite3.Error) as exc:
            _err(f"Error: {exc}")
        sys.stdout.flush()


def cmd_status(args, deps: Deps, argv) -> int:
    home = _home(args, deps)
    target = (_rebuild_dirs(home) or [home])[-1]
    if not (target / indexer.PROGRESS_NAME).is_file():
        print(f"Nothing indexed yet (no progress in {home}).")
        return 0
    progress = Progress(target / indexer.PROGRESS_NAME)
    try:
        status = progress.status()
    finally:
        progress.close()
    pid = _running_pid(home)
    print(f"Index: {target}")
    print(f"Run: {'running (pid %d)' % pid if pid else 'not running'}")
    moved = _moved_note(home)
    if moved is not None:
        print(f"Moved: {moved}")
    for key, c in status.counts.items():
        print(f"{key}: listed {c['listed']}, downloaded {c['downloaded']}, "
              f"indexed {c['indexed']}, failed {c['failed']}")
    print(f"Passages saved: {status.passages_done}; {status.passages_per_sec:.1f} passages/s "
          f"over the last 10 minutes")
    print(f"Units to go: {status.remaining}; estimated finish in {_duration(status.eta_seconds)}")
    if status.downloads:
        print(_downloads_text(status.downloads))
    if status.errors:
        print("Most recent failures:")
        for source, unit_id, message in status.errors[:10]:
            print(f"  {source} {unit_id}: {message}")
    return 0


# ---- sources -----------------------------------------------------------------------------------
def _range_text(rng) -> str:
    return f"{rng[0]}-{rng[1] if rng[1] is not None else 'present'}"


def _enabled_text(rng, years) -> str:
    """An enabled range as the years actually indexed: narrowed to the source's own years."""
    lo = max(rng[0], years[0])
    ends = [y for y in (rng[1], years[1]) if y is not None]
    hi = min(ends) if ends else None
    if hi is not None and hi < lo:
        return f"no years (it covers {_range_text(years)})"
    return _range_text([lo, hi])


def cmd_sources(args, deps: Deps, argv) -> int:
    home = _home(args, deps)
    action = args.action
    if action is None:
        enabled = _config(home).sources_enabled
        for name in deps.registry.available():
            if name in enabled:
                print(f"{name}: enabled {_enabled_text(enabled[name], deps.registry.get(name).years)}")
            else:
                print(f"{name}: not enabled")
        for name in sorted(set(enabled) - set(deps.registry.available())):
            print(f"{name}: enabled {_range_text(enabled[name])} (not available in this version)")
        return 0
    _check_sources([args.name], deps)
    if args.from_year is not None and args.to_year is not None and args.to_year < args.from_year:
        raise CliError("--to is before --from.", 2)
    if action == "add":
        src = deps.registry.get(args.name)
        lo = args.from_year if args.from_year is not None else src.years[0]
        with Index(home) as ix:
            enabled = ix.config.sources_enabled
            enabled[args.name] = [lo, args.to_year]
            ix.config.set_sources_enabled(enabled)
        print(f"{args.name} enabled for {_enabled_text([lo, args.to_year], src.years)}. "
              "Run crecsearch index to fetch it.")
        return 0
    return _sources_remove(home, args, deps)


def _forget_progress(home: Path, name: str, years: tuple[int, int] | None) -> None:
    """Drop the progress units and listings for what was removed, so adding it back re-fetches."""
    path = home / indexer.PROGRESS_NAME
    if not path.is_file():
        return
    lo, hi = years if years is not None else (0, 9999)
    with Progress(path) as progress:
        progress.forget(name, lo, hi)


def _sources_remove(home: Path, args, deps: Deps) -> int:
    with _Running(home):  # no index run may keep listing or fetching what is being removed
        return _sources_remove_locked(home, args, deps)


def _sources_remove_locked(home: Path, args, deps: Deps) -> int:
    name = args.name
    with Index(home) as ix:
        enabled = ix.config.sources_enabled
        by_year = ix.coverage().get(name, {})
        lo_req = args.from_year
        hi_req = args.to_year
        whole = lo_req is None and hi_req is None
        new_range = None  # the enabled range left after removal (None: no longer enabled)
        if name in enabled and not whole:
            lo, hi = enabled[name]
            a = lo_req if lo_req is not None else lo
            if a <= lo:
                new_range = [hi_req + 1, hi] if hi_req is not None else None
                if new_range and hi is not None and new_range[0] > hi:
                    new_range = None
            elif hi_req is None or (hi is not None and hi_req >= hi):
                new_range = [lo, a - 1]
            else:
                raise CliError("Can't remove years from the middle of a source's range; "
                               "remove from one end (or all of it).")
        years = None if whole else (lo_req if lo_req is not None else 0,
                                    hi_req if hi_req is not None else 9999)
        n = sum(v for y, v in by_year.items() if years is None or years[0] <= y <= years[1])
        if n:
            answer = "y" if args.yes else deps.ask(f"Remove {n} passages from {name}? [y/N] ")
            if answer.strip().lower() not in ("y", "yes"):
                print("Nothing removed.")
                return 0
            ix.remove_source(name, years)
        _forget_progress(home, name, years)
        if name in enabled:
            if new_range is None:
                del enabled[name]
            else:
                enabled[name] = new_range
            ix.config.set_sources_enabled(enabled)
    print(f"Removed {n} passages from {name}.")
    return 0


# ---- config --------------------------------------------------------------------------------------
def cmd_config(args, deps: Deps, argv) -> int:
    home = _home(args, deps)
    if args.action is None:
        cfg = _config(home)
        for name in DEFAULTS:
            value = cfg.get(name)
            note = "" if value == DEFAULTS[name] else f" (default {DEFAULTS[name]})"
            print(f"{name} = {value}{note}")
        return 0
    if args.name not in DEFAULTS:
        raise CliError(f"Unknown setting {args.name!r}. Settings: {', '.join(DEFAULTS)}")
    with Index(home) as ix:
        try:
            ix.config.set(args.name, args.value)
        except ValueError as exc:
            raise CliError(str(exc)) from None
    print(f"{args.name} = {args.value}")
    if args.name == "download_max" and (home / indexer.PROGRESS_NAME).is_file():
        progress = Progress(home / indexer.PROGRESS_NAME)
        try:
            if progress.download_ceiling() is not None:
                progress.clear_download_ceiling()
                print("Cleared the ceiling set when govinfo asked to slow down.")
        finally:
            progress.close()
    if args.name in REBUILD_SETTINGS:
        print('This changes how the index is built; run "crecsearch index --rebuild" to apply it.')
    return 0


# ---- sync / swap-in ------------------------------------------------------------------------------
SYNC_EXCLUDES = ("raw/", ".writer.lock", "PAUSE", "RUNNING", SYNC_MARKER)
SYNC_DATABASES = ("/*.db", "/*.db-*")  # SQLite files: changed in place, so never hard-linked
SYNC_MARGIN = 1024 ** 3                 # bytes the server keeps free beyond the copy (or 10%)
_STATS = re.compile(r"Total transferred file size:\s*([\d,.]+)")


def _rsync(src: str, dest: str, *extra: str) -> list[str]:
    """rsync of the index without the raw files and the run's own files; files arrive group
    writable and in the record folder's group, so the next sync may hard-link them."""
    return (["rsync", "-a", "--no-owner", "--no-group", "--chmod=D2775,F664", "--partial"]
            + [f"--exclude={ex}" for ex in SYNC_EXCLUDES] + list(extra) + [src, dest])


def _local_bytes(home: Path) -> tuple[int, int]:
    """(bytes of the SQLite files, bytes of everything else) that sync copies."""
    dbs = other = 0
    skip = {ex.rstrip("/") for ex in SYNC_EXCLUDES}
    for root, dirs, files in os.walk(home):
        rel = Path(root).relative_to(home)
        if rel == Path("."):
            dirs[:] = [d for d in dirs if d not in skip]
        for name in files:
            path = Path(root) / name
            if path.is_symlink() or (rel == Path(".") and name in skip):
                continue
            size = path.stat().st_size
            if rel == Path(".") and (name.endswith(".db") or ".db-" in name):
                dbs += size
            else:
                other += size
    return dbs, other


def _sync_bytes(home: Path, deps: Deps, dry_run: list[str]) -> tuple[int, bool]:
    """Bytes this sync will write on the server: the SQLite files whole, and what rsync's dry
    run says it must copy of the rest (the unchanged rest is hard-linked); every file when
    the dry run gives no figure. Returns (bytes, whether the dry run's figure was used)."""
    dbs, other = _local_bytes(home)
    code, out = deps.capture(dry_run)
    m = _STATS.search(out or "") if code == 0 else None
    if m:
        digits = re.sub(r"[^\d]", "", m.group(1))
        if digits:
            return dbs + int(digits), True
    return dbs + other, False


def _server_free(host: str, base: str, deps: Deps) -> int:
    """Bytes free on the server's file system holding `base` (df -Pk)."""
    code, out = deps.capture(["ssh", "--", host, f"df -Pk {shlex.quote(base)}"])
    lines = (out or "").strip().splitlines()
    try:
        if code != 0:
            raise ValueError
        return int(lines[-1].split()[3]) * 1024
    except (IndexError, ValueError):
        raise CliError(f"Couldn't check the free space on the server (ssh {host} df -Pk {base} "
                       f"failed); nothing was copied. Check you can connect, then run the same "
                       f"command again.") from None


def _gb(n: int) -> str:
    return f"{n / 1024 ** 3:.1f} GB"


def cmd_sync(args, deps: Deps, argv) -> int:
    home = _home(args, deps)
    host, sep, path = args.dest.partition(":")
    if not sep or not host or not path or "/" in host:
        raise CliError("DEST must look like user@host:/path/to/record", 2)
    if not _has_index(home):
        raise CliError(f"No Record index at {home}; nothing to sync.")
    pid = _running_pid(home)
    if pid is not None:
        raise CliError(f"An index run is in progress (pid {pid}); pause it (crecsearch pause) "
                       "and wait for it to stop before syncing.")
    base = path.rstrip("/")
    with _Running(home):  # held for the whole copy so no index run changes files under rsync
        marker = home / SYNC_MARKER
        try:  # "host:path" of a copy not yet swapped in, resumed only on the same server
            saved_host, _, incoming = marker.read_text().strip().partition(":")
        except OSError:
            saved_host, incoming = "", ""
        if saved_host != host or not incoming.startswith(f"{base}/incoming-"):
            incoming = f"{base}/incoming-{int(time.time())}"
        src, dest = f"{home}/", f"{host}:{incoming}/"
        link = f"--link-dest={base}/current"
        files = _rsync(src, dest, link, *(f"--exclude={p}" for p in SYNC_DATABASES))
        dbs = _rsync(src, dest, *(f"--include={p}" for p in SYNC_DATABASES), "--exclude=*")
        free = _server_free(host, base, deps)
        need, exact = _sync_bytes(home, deps, files[:1] + ["--dry-run", "--stats"] + files[1:])
        want = need + max(SYNC_MARGIN, need // 10)
        if free < want:
            how = "changed files" if exact else "the index"
            raise CliError(
                f"The server has {_gb(free)} free in {base}, but this sync needs about "
                f"{_gb(want)} ({_gb(need)} of {how} plus room to spare); nothing was copied. "
                f"Free some space on the server (docs/web-setup.md, \"Disk\"), then run the "
                f"same command again.")
        marker.write_text(f"{host}:{incoming}")
        for rsync in (files, dbs):
            if deps.run(rsync) != 0:
                raise CliError("rsync failed; nothing was swapped in. "
                               "Run the same command to resume it.")
        remote = (f"{args.remote_command} --incoming {shlex.quote(incoming)} "
                  f"--current {shlex.quote(base + '/current')}")
        if deps.run(["ssh", "--", host, remote]) != 0:
            raise CliError(f"The copy is on the server in {incoming}, but swapping it in failed.")
        marker.unlink(missing_ok=True)
    print("Synced; the server is using the new index.")
    return 0


def cmd_swap_in(args, deps: Deps, argv) -> int:
    try:
        old = swap_in(Path(args.incoming), Path(args.current))
    except (FileNotFoundError, OSError) as exc:
        raise CliError(str(exc)) from None
    if old is not None and args.drop_old:
        shutil.rmtree(old)  # no rollback copy: the Mac holds the index; a sync restores it
        remove_old(Path(args.current), min_age=0)  # and any older leftovers
        print(f"Swapped in {args.incoming}; the old index was removed")
        return 0
    print(f"Swapped in {args.incoming}" + (f"; the old index is {old}" if old else ""))
    return 0


# ---- inspect -----------------------------------------------------------------------------------
INSPECT_PORT = 8765
INSPECT_CACHE = "viewer-cache"


def cmd_inspect(args, deps: Deps, argv) -> int:
    """A local page showing how units go from PDF to OCR text to paragraphs and passages."""
    from crecsearch.viewer.catalog import Catalog
    from crecsearch.pagecache import PdfCache, can_render
    from crecsearch.viewer.server import Viewer, load_words, make_server

    home = _home(args, deps)
    try:
        catalog = Catalog(home)
    except FileNotFoundError as exc:
        raise CliError(str(exc)) from None
    try:
        words = load_words(args.words)
    except OSError as exc:
        raise CliError(f"Can't read the word list {args.words}: {exc}") from None
    cache = Path(args.cache).expanduser() if args.cache else home / INSPECT_CACHE
    local = Path(args.pdfs).expanduser() if args.pdfs else None
    if local is not None and not local.is_dir():
        catalog.close()
        raise CliError(f"No folder of PDFs at {local}.")
    viewer = Viewer(catalog, deps.registry, _config(home),
                    PdfCache(cache, limit_mb=args.cache_mb, local=local), words)
    from crecsearch.viewer.compare import Comparer
    ia = None
    if args.compare:
        ia_home = Path(args.compare).expanduser()
        try:
            ia = Viewer(Catalog(ia_home), deps.registry, _config(ia_home),
                        PdfCache(ia_home / INSPECT_CACHE, limit_mb=args.cache_mb), words)
        except FileNotFoundError as exc:
            catalog.close()
            raise CliError(str(exc)) from None
    imported = any(getattr(deps.registry.sources.get(s["source"]), "imported", False)
                   for s in catalog.sources())
    comparer = Comparer(viewer, ia) if imported else None
    try:
        server = make_server(viewer, args.port, compare=comparer)
    except OSError:
        if args.port == 0:
            raise
        server = make_server(viewer, 0, compare=comparer)  # the usual port is taken: any free one
    url = f"http://127.0.0.1:{server.server_address[1]}/"
    if args.unit:
        hits = catalog.find(args.unit)
        if not hits:
            catalog.close()
            server.server_close()
            raise CliError(f"Nothing found for {args.unit!r} (a passage id, unit id, citation or date).")
        url += f"#{hits[0]['source']}/{hits[0]['unit_id']}/1"
    print(f"Viewer at {url}")
    print(f"Index: {home} (read-only). PDFs cached in {cache} (up to {args.cache_mb} MB).")
    if local is not None:
        print(f"Imported units' pages from {local}.")
    if comparer is not None:
        print("Compare view: open an imported Globe unit and press Compare"
              + (f" (Internet Archive text from {args.compare})." if ia else
                 " (add --compare ~/CRECSearch for the Internet Archive text)."))
    if not can_render():
        print('Page images need pypdfium2: pip install -e "./crecsearch[viewer]". '
              "Until then the browser's own PDF viewer shows the page.")
    if not words:
        print("No word list found: garbled words are judged by their shape only (--words FILE).")
    print("Ctrl+C to stop.")
    if not args.no_browser:
        deps.open_url(url)
    try:
        deps.serve(server)
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
        catalog.close()
    return 0

# ---- parser ------------------------------------------------------------------------------------
class _Parser(argparse.ArgumentParser):
    def error(self, message):
        raise CliError(message, 2)


def _add_search_options(sp: argparse.ArgumentParser) -> None:
    """The options of `search`, shared with each line of a search session."""
    sp.add_argument("-n", "--results", type=int, default=10, metavar="N", help="debates to show (default 10)")
    sp.add_argument("--from", dest="from_year", type=int, metavar="YEAR")
    sp.add_argument("--to", dest="to_year", type=int, metavar="YEAR")
    sp.add_argument("--chamber", action="append", choices=CHAMBERS + STATUTE_KINDS,
                    help="a Record chamber or a kind of statute (repeatable)")
    sp.add_argument("--source", action="append", metavar="NAME")
    sp.add_argument("--private", action="store_true", help="include private laws (hidden by default)")
    sp.add_argument("--no-index-pages", action="store_true",
                    help="leave out the Globe PDFs' indexes, front matter and unnumbered pages")
    sp.add_argument("--passages", type=int, default=1, metavar="N",
                    help="best passages to show per debate (default 1, at most 3)")
    sp.add_argument("--width", type=int, default=300, metavar="CHARS", help="excerpt length (default 300)")
    sp.add_argument("--meaning", type=int, default=70, metavar="PCT",
                    help="weight of meaning against keywords, 0-100 (default 70)")
    sp.add_argument("--neighbors", type=int, default=1, metavar="N",
                    help="also score this many neighboring passages together, up to 10 (default 1: each on its own)")
    sp.add_argument("--neighbors-weight", type=int, default=50, metavar="PCT",
                    help="how much of the meaning weight goes to neighbors together, 0-100 (default 50)")


def build_parser() -> argparse.ArgumentParser:
    p = _Parser(prog="crecsearch", description="Build and maintain the Congressional Record index.")
    sub = p.add_subparsers(dest="command", parser_class=_Parser)

    def command(name, func, help=None, home=True):
        sp = sub.add_parser(name, help=help)
        if home:
            sp.add_argument("--home", metavar="DIR", help="index folder (default $CRECSEARCH_HOME or ~/CRECSearch)")
        sp.set_defaults(func=func)
        return sp

    sp = command("index", cmd_index, "build or resume the index")
    sp.add_argument("--source", action="append", metavar="NAME")
    sp.add_argument("--from", dest="from_year", type=int, metavar="YEAR")
    sp.add_argument("--to", dest="to_year", type=int, metavar="YEAR")
    sp.add_argument("--only", choices=["download", "embed"])
    sp.add_argument("--rebuild", action="store_true", help="re-split and re-embed the kept raw files")
    sp.add_argument("--log", metavar="FILE",
                    help=f"append warnings and page-number notes here (default: {LOG_NAME} in the index folder)")
    sp.add_argument("--progress", choices=["auto", "bar", "lines"], default="auto",
                    help="a progress bar, or a status line now and then (auto: a bar in a terminal)")
    sp.add_argument("--retry-failed", action="store_true",
                    help="first give failed units fresh attempts: parsed again from their kept raw "
                         "files, downloaded again only when those are gone")
    sp = command("search", cmd_search, "search the index from Terminal (no query: keep the model "
                                       "loaded and search line after line)")
    sp.add_argument("query", nargs="*",
                    help="what you are looking for, in plain English; leave it out to start a "
                         "session that keeps the model loaded for many searches")
    _add_search_options(sp)
    command("pause", cmd_pause, "stop a running index after its current batch")
    command("status", cmd_status, "show progress")
    sp = command("sources", cmd_sources, "list, add or remove record sources")
    ssub = sp.add_subparsers(dest="action", parser_class=_Parser)
    for action in ("add", "remove"):
        s = ssub.add_parser(action)
        s.add_argument("name")
        s.add_argument("--home", metavar="DIR", default=argparse.SUPPRESS)
        s.add_argument("--from", dest="from_year", type=int, metavar="YEAR")
        s.add_argument("--to", dest="to_year", type=int, metavar="YEAR")
        if action == "remove":
            s.add_argument("--yes", action="store_true")
    sp = command("config", cmd_config, "show or change index settings")
    csub = sp.add_subparsers(dest="action", parser_class=_Parser)
    s = csub.add_parser("set")
    s.add_argument("name")
    s.add_argument("value")
    s.add_argument("--home", metavar="DIR", default=argparse.SUPPRESS)
    sp = command("sync", cmd_sync, "copy the index to the server and swap it in")
    sp.add_argument("dest", metavar="DEST")
    sp.add_argument("--remote-command", metavar="COMMAND", default=DEFAULT_REMOTE_COMMAND,
                    help="command ssh runs on the server to swap the copy in "
                         f"(default: {DEFAULT_REMOTE_COMMAND})")
    sp = command("inspect", cmd_inspect, "look at how units go from PDF to OCR text to passages "
                                         "(a page in your browser)")
    sp.add_argument("unit", nargs="?", help="open this unit at once: a passage id, unit id, "
                                            "citation (79 Cong. Rec. 3980) or date (1935-03-19)")
    sp.add_argument("--port", type=int, default=INSPECT_PORT, help=f"port (default {INSPECT_PORT}; 0: any free)")
    sp.add_argument("--no-browser", action="store_true", help="don't open the browser")
    sp.add_argument("--cache", metavar="DIR", help=f"where PDFs are kept (default: {INSPECT_CACHE} in the index folder)")
    sp.add_argument("--cache-mb", type=int, default=2000, metavar="MB", help="PDF cache size (default 2000)")
    sp.add_argument("--compare", metavar="HOME", help="an index home whose Internet Archive "
                    "Globe goes beside the imported units in the Compare view (e.g. ~/CRECSearch)")
    sp.add_argument("--pdfs", metavar="DIR", help="folder of the PDFs imported units came from "
                    "(<unit>.pdf; the AI OCR trial's Congress.gov session PDFs)")
    sp.add_argument("--words", metavar="FILE", help="word list for spotting garbled words "
                                                     "(default /usr/share/dict/words)")
    command("update", cmd_update, "nightly update (server)")
    sp = command("swap-in", cmd_swap_in, argparse.SUPPRESS, home=False)
    sp.add_argument("--incoming", required=True)
    sp.add_argument("--current", required=True)
    sp.add_argument("--drop-old", action="store_true",
                    help="delete the previous index right after a successful swap")
    return p


def main(argv: Sequence[str] | None = None, deps: Deps | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    deps = deps or Deps()
    try:
        args = build_parser().parse_args(argv)
        if not getattr(args, "func", None):
            raise CliError("Give a command: index, search, inspect, pause, status, sources, config, sync, update.", 2)
        if not hasattr(args, "home"):
            args.home = None
        return args.func(args, deps, argv)
    except CliError as exc:
        _err(str(exc))
        return exc.code
    except govinfo.GovInfoError as exc:
        _err(str(exc))
        return 1
    except IndexBusy as exc:
        _err(str(exc))
        return 1
    except IndexMissing as exc:
        _err(str(exc))
        return 1
    except ModelNotInstalled as exc:
        _err(str(exc))
        return 1
    except KeyboardInterrupt:
        _err("Stopped.")
        return 1
    except (OSError, ValueError, KeyError, RuntimeError, sqlite3.Error) as exc:
        _err(f"Error: {exc}")
        return 1
