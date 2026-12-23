"""Background check/build runs for a batch, and the zips they produce."""

from __future__ import annotations

import json
import os
import shutil
import threading
import zipfile
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Literal

from templatemerge.build import Report, run_build, run_check
from templatemerge.model import Problem
from templatemerge.msgfile import FileAdapter

from .batches import _AMBIGUOUS, _NO_NAME, FILES, UploadResolver

OUTPUT_FOLDER_NOTE = "Output folder is ignored on the website; download the zip instead."
OFT_WARNING = (".oft files made on the website haven't been checked in Outlook yet; "
               "open one in classic Outlook before sending the batch.")
UPLOAD_HINT = " (upload it on the batch page)"
_MISSING_PREFIXES = ("Template not found: ", "Attachment on the Attachments tab not found: ",
                     "Attachment not found: ")

State = Literal["idle", "running", "done", "failed"]


class AlreadyRunning(Exception):
    pass


@dataclass(frozen=True)
class RunStatus:
    state: State
    done: int = 0
    total: int = 0
    report_text: str | None = None
    zip_name: str | None = None


def _write_status(batch_dir: Path, status: RunStatus) -> None:
    path = batch_dir / "status.json"
    tmp = path.with_name("status.json.tmp")
    tmp.write_text(json.dumps({"state": status.state, "done": status.done, "total": status.total,
                               "report_text": status.report_text, "zip_name": status.zip_name}),
                   encoding="utf-8")
    os.replace(tmp, path)


def _read_status(batch_dir: Path) -> RunStatus:
    try:
        data = json.loads((batch_dir / "status.json").read_text(encoding="utf-8"))
        state = data.get("state")
        if state == "running":  # nothing in this process is running it: the site restarted
            state = "failed"
        if state not in ("done", "failed"):
            return RunStatus("idle")
        return RunStatus(state, int(data.get("done", 0)), int(data.get("total", 0)),
                         data.get("report_text"), data.get("zip_name"))
    except (OSError, ValueError, TypeError, AttributeError):
        return RunStatus("idle")


def _not_outlook(message: str) -> str:
    """The engine says "Couldn't open X in Outlook: ..."; the website reads files without Outlook."""
    if message.startswith("Couldn't open ") and " in Outlook: " in message:
        return message.replace(" in Outlook: ", ": ", 1)
    return message


def _upload_time(text: str) -> str:
    """The workbook's file time on the site is when it was uploaded, not when it was saved."""
    first, sep, rest = text.partition("\n")
    if first.startswith("Workbook: "):
        first = first.replace(" (saved ", " (uploaded ", 1)
    return first + sep + rest


def _adjust(report: Report, resolve: UploadResolver, mode: str) -> None:
    """Website-only changes to the engine's report: upload hints, ambiguity, notes."""
    hidden = [str(resolve(Path("."), text)) for text in resolve.ambiguous]
    kept = []
    for p in report.problems:
        if any(h in p.message for h in hidden):
            continue  # the engine saw a fake "not found" path; the ambiguity error replaces it
        if p.message.startswith(_MISSING_PREFIXES) and not p.message.endswith(UPLOAD_HINT):
            p = Problem(p.level, p.message + UPLOAD_HINT, p.row)
        elif _not_outlook(p.message) != p.message:
            p = Problem(p.level, _not_outlook(p.message), p.row)
        kept.append(p)
    report.problems = kept
    for text, paths in resolve.ambiguous.items():
        report.problems.append(Problem(
            "error", f"More than one upload matches {text}: {' and '.join(paths)}. "
                     "Remove one of them on the batch page."))
        report.stopped = True
    if mode == "build" and not report.stopped and report.folder is not None:
        report.problems.append(Problem("warning", OUTPUT_FOLDER_NOTE))
        if any(p.suffix.lower() == ".oft" for p in report.built):
            report.problems.append(Problem("warning", OFT_WARNING))


def _scrub(text: str, key: Path, folder: Path | None, zip_name: str | None) -> str:
    """Take the server's folders out of a report: uploads by their own names, the build
    folder by the zip's name."""
    files = key / FILES
    pairs = []
    if folder is not None:
        pairs.append((str(folder), zip_name or "the zip"))
    pairs += [(str(files / _AMBIGUOUS) + os.sep, ""), (str(files / _NO_NAME), "(no file name)"),
              (str(files) + os.sep, ""), (str(files), "the uploads"),
              (str(key / "builds"), "the zip"), (str(key) + os.sep, ""), (str(key), "the batch")]
    for old, new in pairs:
        text = text.replace(old, new)
    return text


def _unique(folder: Path, stem: str) -> Path:
    path, n = folder / f"{stem}.zip", 2
    while path.exists():
        path = folder / f"{stem} ({n}).zip"
        n += 1
    return path


class RunManager:
    def __init__(self, adapter_factory=FileAdapter, max_workers: int = 2):
        self._factory = adapter_factory
        self._pool = ThreadPoolExecutor(max_workers=max_workers, thread_name_prefix="run")
        self._lock = threading.Lock()
        self._status: dict[Path, RunStatus] = {}

    def _key(self, batch_dir: Path) -> Path:
        return Path(os.path.abspath(batch_dir))

    def _set(self, key: Path, status: RunStatus) -> None:
        with self._lock:
            self._status[key] = status
        try:
            _write_status(key, status)
        except OSError:
            pass

    def start(self, batch_dir: Path, workbook: Path, mode: Literal["check", "build"], *,
              font: str | None = None) -> str:
        """Start a run; ``font`` (None: the workbook's Font setting) is passed to the engine."""
        key = self._key(batch_dir)
        with self._lock:
            current = self._status.get(key)
            if current is not None and current.state == "running":
                raise AlreadyRunning("A run is already in progress for this batch.")
            self._status[key] = RunStatus("running")
        try:
            _write_status(key, RunStatus("running"))
        except OSError:
            pass
        try:
            self._pool.submit(self._run, key, Path(workbook), mode, font)
        except Exception as exc:
            self._set(key, RunStatus("failed", report_text=f"The run couldn't start: {exc}\n"))
            raise
        return f"{key.name}-{datetime.now():%H%M%S%f}"

    def status(self, batch_dir: Path) -> RunStatus:
        key = self._key(batch_dir)
        with self._lock:
            current = self._status.get(key)
        return current if current is not None else _read_status(key)

    def _run(self, key: Path, workbook: Path, mode: str, font: str | None = None) -> None:
        try:
            self._set(key, self._work(key, workbook, mode, font))
        except Exception as exc:  # noqa: BLE001 - show any crash on the batch page
            text = _scrub(f"The run failed: {exc}\n", key, None, None)
            self._set(key, RunStatus("failed", report_text=text))

    def _work(self, key: Path, workbook: Path, mode: str, font: str | None = None) -> RunStatus:
        try:
            return self._build_and_zip(key, workbook, mode, font)
        finally:
            # The emails are kept once, in the zip: the folder they were built in would double
            # every build on disk, outside the batch limit, until the batch expires. One run per
            # batch at a time, so nothing else is using it.
            shutil.rmtree(key / "builds", ignore_errors=True)

    def _build_and_zip(self, key: Path, workbook: Path, mode: str, font: str | None) -> RunStatus:
        adapter = self._factory()
        files = key / FILES

        def progress(done: int, total: int) -> None:
            self._set(key, RunStatus("running", done, total))

        resolve = UploadResolver(files)
        report = run_check(workbook, adapter, resolve=resolve, font=font)  # also finds ambiguous uploads
        if mode == "build" and not resolve.ambiguous and not report.stopped:
            resolve = UploadResolver(files)
            report = run_build(workbook, adapter, resolve=resolve, out_root=key / "builds",
                               progress=progress, font=font)
        _adjust(report, resolve, mode)
        target = None
        if mode == "build" and report.folder is not None:
            zips = key / "zips"
            zips.mkdir(exist_ok=True)
            target = _unique(zips, f"{workbook.stem} {datetime.now():%Y-%m-%d %H%M}")
        text = _scrub(_upload_time(report.to_text()), key, report.folder, target.name if target else None)
        zip_name = None
        if target is not None:
            (report.folder / "report.txt").write_text(text, encoding="utf-8")
            try:
                with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zf:
                    for path in [*report.built, report.folder / "report.txt"]:
                        zf.write(path, path.name)
            except BaseException:
                target.unlink(missing_ok=True)  # no half-written zip on the batch page
                raise
            zip_name = target.name
        return RunStatus("done", report.rows_total, report.rows_total, text, zip_name)
