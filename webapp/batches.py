"""Per-user batch folders, safe uploads, and matching workbook paths to uploaded files.

Layout: ``root/<id>/batch.json`` (owner, created, last used) and ``root/<id>/files/`` (the
uploads). Uploads are only ever written inside ``files/``; a ``.zip`` is extracted there,
keeping its folders, after every entry has been checked.
"""
from __future__ import annotations

import contextlib
import json
import os
import re
import secrets
import shutil
import stat
import tempfile
import time
import unicodedata
import zipfile
import zlib
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path, PureWindowsPath
from typing import BinaryIO, Literal

from templatemerge.references import FileRef, file_references

META = "batch.json"
FILES = "files"
BATCHES = "batches"  # the batch root inside the site data directory
_ID = re.compile(r"[A-Za-z0-9_-]{22}")  # secrets.token_urlsafe(16)
_STAGING = ".incoming-"  # temporary folders inside files/ while an upload is checked
_CHUNK = 1 << 20
_MB = 1 << 20
# Resolver fallbacks: under the reserved prefix, so no upload can create them (and mkdtemp's
# 8-character [a-z0-9_] suffixes can't match them either).
_AMBIGUOUS = _STAGING + "ambiguous"
_NO_NAME = _STAGING + "no-name"
_MAX_PATH_BYTES = 1024  # a zip entry's whole relative path, UTF-8
_MAX_DEPTH = 32  # folders + file name
MAX_ENTRIES = 2000

Status = Literal["found", "missing", "ambiguous"]


class NotFound(Exception):
    """No such batch for this owner (a missing id and another owner's batch look the same)."""


class UploadRejected(Exception):
    """An upload was refused; ``message`` is shown to the user. Nothing from it was kept."""

    def __init__(self, message: str):
        super().__init__(message)
        self.message = message


@dataclass(frozen=True)
class BatchInfo:
    id: str
    owner: str
    created: float  # POSIX timestamps
    last_used: float
    path: Path


def _ts(now) -> float:
    if now is None:
        return time.time()
    if isinstance(now, datetime):
        return now.timestamp()
    return float(now)


def _key(name: str) -> str:
    """Comparison key for a file or folder name: Unicode-normalised, case-folded."""
    return unicodedata.normalize("NFC", name).casefold()


# --- batch folders ------------------------------------------------------------------

def _read_meta(path: Path) -> dict | None:
    try:
        meta = json.loads((path / META).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if not isinstance(meta, dict) or not isinstance(meta.get("owner"), str):
        return None
    return meta


def _write_meta(path: Path, meta: dict) -> None:
    tmp = path / f".{META}.{secrets.token_hex(8)}"
    tmp.write_text(json.dumps(meta), encoding="utf-8")
    os.replace(tmp, path / META)


class BatchStore:
    """Batch folders under ``root``; every call names the owner and sees only their batches."""

    def __init__(self, root: Path):
        self.root = Path(root)

    def create(self, owner: str, *, now=None) -> str:
        ts = _ts(now)
        self.root.mkdir(parents=True, exist_ok=True, mode=0o700)
        while True:
            batch_id = secrets.token_urlsafe(16)
            path = self.root / batch_id
            try:
                path.mkdir(mode=0o700)
            except FileExistsError:  # pragma: no cover - 128 random bits
                continue
            break
        (path / FILES).mkdir(mode=0o700)
        _write_meta(path, {"owner": owner, "created": ts, "last_used": ts})
        return batch_id

    def _owned(self, owner: str, batch_id: str) -> tuple[Path, dict]:
        if not isinstance(batch_id, str) or not _ID.fullmatch(batch_id):
            raise NotFound(batch_id)
        path = self.root / batch_id
        meta = _read_meta(path)
        if meta is None or meta["owner"] != owner:
            raise NotFound(batch_id)
        return path, meta

    def get(self, owner: str, batch_id: str) -> Path:
        """The batch folder; raises ``NotFound`` for a missing id or another owner's batch."""
        return self._owned(owner, batch_id)[0]

    def list(self, owner: str) -> list[BatchInfo]:
        """The owner's batches, newest first."""
        found = []
        if not self.root.is_dir():
            return found
        for path in self.root.iterdir():
            if not _ID.fullmatch(path.name) or path.is_symlink() or not path.is_dir():
                continue
            meta = _read_meta(path)
            if meta is None or meta["owner"] != owner:
                continue
            found.append(BatchInfo(path.name, owner, float(meta["created"]),
                                   float(meta["last_used"]), path))
        found.sort(key=lambda b: (b.created, b.last_used, b.id), reverse=True)
        return found

    def delete(self, owner: str, batch_id: str) -> None:
        shutil.rmtree(self.get(owner, batch_id))

    def delete_owner(self, owner: str) -> int:
        """Delete every batch of ``owner`` (an account being removed); returns how many."""
        found = self.list(owner)
        for info in found:
            shutil.rmtree(info.path, ignore_errors=True)
        return len(found)

    def touch(self, owner: str, batch_id: str, *, now=None) -> None:
        """Record that the batch was used now (keeps it from being cleaned up)."""
        path, meta = self._owned(owner, batch_id)
        meta["last_used"] = _ts(now)
        _write_meta(path, meta)

    def font(self, owner: str, batch_id: str) -> str:
        """The font typed on the batch page ("" = use the workbook's Font setting)."""
        value = self._owned(owner, batch_id)[1].get("font", "")
        return value if isinstance(value, str) else ""

    def set_font(self, owner: str, batch_id: str, font: str) -> None:
        path, meta = self._owned(owner, batch_id)
        meta["font"] = font
        _write_meta(path, meta)

    def cleanup(self, now, hours: float) -> int:
        """Delete batches not used for more than ``hours``; returns how many were deleted.

        A folder without readable metadata (e.g. a half-made batch) goes by its folder's
        modification time.
        """
        cutoff = _ts(now) - float(hours) * 3600
        deleted = 0
        if not self.root.is_dir():
            return 0
        for path in list(self.root.iterdir()):
            if not _ID.fullmatch(path.name) or path.is_symlink() or not path.is_dir():
                continue
            meta = _read_meta(path)
            try:
                last = float(meta["last_used"])  # type: ignore[index]
            except (KeyError, TypeError, ValueError):
                try:
                    last = path.stat().st_mtime
                except OSError:  # removed meanwhile
                    continue
            if last < cutoff:
                shutil.rmtree(path, ignore_errors=True)
                deleted += 1
        return deleted


# --- uploads ----------------------------------------------------------------------------

def _size_text(n: int) -> str:
    return f"{n / _MB:g} MB" if n >= _MB else f"{n} bytes"


def _check_part(part: str, shown: str) -> None:
    if part in ("", ".", "..") or "\0" in part or any(ord(c) < 32 for c in part):
        raise UploadRejected(f'"{shown}" isn\'t a usable file name.')
    if ":" in part or part.startswith(_STAGING) or len(part.encode("utf-8")) > 255:
        raise UploadRejected(f'"{shown}" isn\'t a usable file name.')


def _plain_name(filename: str) -> str:
    """The uploaded file's own name, without any folder parts the browser sent."""
    if "\0" in filename:
        raise UploadRejected("That file name isn't usable.")
    name = re.split(r"[\\/]", filename)[-1]
    if not name.strip():
        raise UploadRejected(f'"{filename}" isn\'t a usable file name.')
    _check_part(name, filename)
    return name


def _entry_parts(name: str) -> tuple[str, ...] | None:
    """Checked folder parts of a zip entry; None for entries to skip (macOS metadata)."""
    norm = name.replace("\\", "/")
    if "\0" in name:
        raise UploadRejected("The zip has an entry with an unusable name.")
    if norm.startswith("/") or re.match(r"[A-Za-z]:", norm):
        raise UploadRejected(f'The zip entry "{name}" has an absolute path; zip the files without it.')
    parts = tuple(p for p in norm.split("/") if p not in ("", "."))
    if ".." in parts:
        raise UploadRejected(f'The zip entry "{name}" points outside the zip; it was not accepted.')
    if not parts or parts[0] == "__MACOSX":
        return None
    if len(parts) > _MAX_DEPTH or len("/".join(parts).encode("utf-8")) > _MAX_PATH_BYTES:
        raise UploadRejected(f'The zip entry "{name[:200]}" has too long a path '
                             f"(at most {_MAX_DEPTH} folders deep and {_MAX_PATH_BYTES} bytes).")
    for part in parts:
        _check_part(part, name)
    return parts


def _child(folder: Path, name: str) -> Path | None:
    """An existing entry of ``folder`` whose name matches ``name`` ignoring case."""
    if not folder.is_dir():
        return None
    want = _key(name)
    for child in folder.iterdir():
        if _key(child.name) == want and not child.name.startswith(_STAGING):
            return child
    return None


def _plan_target(files_dir: Path, parts: tuple[str, ...], dirs: dict) -> tuple[Path, Path | None]:
    """Where ``parts`` goes, reusing existing folders whose names differ only by case.

    Returns (target, existing file it replaces or None). ``dirs`` remembers folders already
    planned for this upload, so one zip's "A/x" and "a/y" share a folder.
    """
    cur = files_dir
    prefix: tuple[str, ...] = ()
    for part in parts[:-1]:
        prefix += (_key(part),)
        if prefix not in dirs:
            found = _child(cur, part)
            if found is None:
                dirs[prefix] = cur / part
            elif found.is_dir() and not found.is_symlink():
                dirs[prefix] = found
            else:
                raise UploadRejected(f'"{"/".join(parts)}" needs a folder where the file '
                                     f'"{found.relative_to(files_dir).as_posix()}" already is.')
        cur = dirs[prefix]
    existing = _child(cur, parts[-1])
    if existing is not None and (existing.is_symlink() or not existing.is_file()):
        raise UploadRejected(f'"{"/".join(parts)}" would replace the folder '
                             f'"{existing.relative_to(files_dir).as_posix()}".')
    return cur / parts[-1], existing


def _used_bytes(files_dir: Path) -> int:
    total = 0
    for dirpath, dirnames, filenames in os.walk(files_dir):
        dirnames[:] = [d for d in dirnames if not d.startswith(_STAGING)]
        for name in filenames:
            st = os.lstat(os.path.join(dirpath, name))
            if stat.S_ISREG(st.st_mode):
                total += st.st_size
    return total


def _copy_capped(src: BinaryIO, dest: Path, limit: int, too_big) -> int:
    """Copy ``src`` to ``dest`` in chunks; calls ``too_big(count)`` (which raises) past ``limit``."""
    count = 0
    with open(dest, "xb") as out:
        while True:
            chunk = src.read(_CHUNK)
            if not chunk:
                return count
            count += len(chunk)
            if count > limit:
                too_big(count)
            out.write(chunk)


def _inside(base: Path, path: Path) -> bool:
    real_base = os.path.realpath(base)
    real = os.path.realpath(path)
    return real == real_base or real.startswith(real_base + os.sep)


def _install(files_dir: Path, staging: Path,
             staged: list[tuple[Path, Path, Path | None]]) -> list[str]:
    """Move checked files into place; on any failure undo everything this call did.

    Replaced files are first moved aside into ``staging`` so they can be put back.
    """
    created: list[Path] = []  # folders this call made, outermost first
    backups: list[tuple[Path, Path]] = []  # (aside, original place)
    installed: list[Path] = []
    try:
        for i, (tmp, target, existing) in enumerate(staged):
            missing = []
            folder = target.parent
            while not folder.exists():
                missing.append(folder)
                folder = folder.parent
            for folder in reversed(missing):
                folder.mkdir()
                created.append(folder)
            if not _inside(files_dir, target.parent):  # defence in depth; parts are already checked
                raise UploadRejected("That upload would be saved outside the batch.")
            if existing is not None:
                aside = staging / f"replaced-{i}"
                os.replace(existing, aside)
                backups.append((aside, existing))
            os.replace(tmp, target)
            installed.append(target)
    except BaseException:
        for target in installed:
            with contextlib.suppress(OSError):
                target.unlink()
        for aside, original in backups:
            with contextlib.suppress(OSError):
                os.replace(aside, original)
        for folder in reversed(created):
            with contextlib.suppress(OSError):
                folder.rmdir()
        raise
    return [target.relative_to(files_dir).as_posix() for target in installed]


def save_upload(batch_dir: Path, filename: str, stream: BinaryIO, *, max_file: int,
                max_batch: int, max_entries: int = MAX_ENTRIES) -> list[str]:
    """Save an uploaded file (or a .zip's contents) under ``batch_dir/files``.

    A file with the same name (ignoring case) is replaced. Returns the saved paths relative
    to ``files/``. Raises ``UploadRejected`` (and keeps nothing) for an unusable name, an
    unsafe zip entry, a zip with more than ``max_entries`` entries, a file/batch over the size
    limits, or a file system error while saving.
    """
    files_dir = Path(batch_dir) / FILES
    files_dir.mkdir(parents=True, exist_ok=True)
    name = _plain_name(filename)
    staging = Path(tempfile.mkdtemp(prefix=_STAGING, dir=files_dir))
    try:
        if name.casefold().endswith(".zip"):
            return _save_zip(files_dir, staging, name, stream, max_file, max_batch, max_entries)
        target, existing = _plan_target(files_dir, (name,), {})
        budget = max_batch - (_used_bytes(files_dir) - (existing.stat().st_size if existing else 0))

        def too_big(count):
            if count > max_file:
                raise UploadRejected(f"{name} is bigger than the {_size_text(max_file)} limit per file.")
            raise UploadRejected(f"{name} doesn't fit: a batch can hold {_size_text(max_batch)} of files.")

        tmp = staging / "upload"
        _copy_capped(stream, tmp, min(max_file, max(budget, 0)), too_big)
        return _install(files_dir, staging, [(tmp, target, existing)])
    except OSError as exc:
        raise UploadRejected(f"{name} couldn't be saved ({exc.strerror or exc}).") from None
    finally:
        shutil.rmtree(staging, ignore_errors=True)


def _save_zip(files_dir: Path, staging: Path, name: str, stream: BinaryIO, max_file: int,
              max_batch: int, max_entries: int) -> list[str]:
    def zip_too_big(_count):
        raise UploadRejected(f"{name} is bigger than the {_size_text(max_batch)} batch limit.")

    archive = staging / "upload.zip"
    _copy_capped(stream, archive, max_batch, zip_too_big)
    try:
        zf = zipfile.ZipFile(archive)
    except (zipfile.BadZipFile, OSError):
        raise UploadRejected(f"{name} isn't a zip file that can be opened.") from None
    with zf:
        # 1. Check every entry before writing anything.
        plan: list[tuple[zipfile.ZipInfo, Path, Path | None]] = []
        dirs: dict = {}
        seen: set[tuple[str, ...]] = set()
        new_bytes = replaced = 0
        if len(zf.infolist()) > max_entries:
            raise UploadRejected(f"{name} has more than {max_entries} entries; split it into "
                                 "smaller zips.")
        for info in zf.infolist():
            kind = stat.S_IFMT(info.external_attr >> 16)
            if kind and kind not in (stat.S_IFREG, stat.S_IFDIR):
                raise UploadRejected(f'The zip entry "{info.filename}" is a link or special file; '
                                     "it was not accepted.")
            parts = _entry_parts(info.filename)
            if parts is None or info.is_dir():
                continue
            if info.flag_bits & 0x1:
                raise UploadRejected(f"{name} is password-protected; upload it without a password.")
            key = tuple(_key(p) for p in parts)
            if key in seen:
                raise UploadRejected(f'{name} has "{info.filename}" twice (names are compared '
                                     "ignoring case).")
            seen.add(key)
            if info.file_size > max_file:
                raise UploadRejected(f'"{info.filename}" in {name} is bigger than the '
                                     f"{_size_text(max_file)} limit per file.")
            target, existing = _plan_target(files_dir, parts, dirs)
            new_bytes += info.file_size
            if existing is not None:
                replaced += existing.stat().st_size
            plan.append((info, target, existing))
        for key in seen:
            if key in dirs:
                raise UploadRejected(f"{name} has a file and a folder with the same name.")
        if _used_bytes(files_dir) - replaced + new_bytes > max_batch:
            raise UploadRejected(f"{name} doesn't fit: a batch can hold {_size_text(max_batch)} "
                                 "of files.")

        # 2. Extract to flat temporary names, never trusting the declared sizes.
        staged = []
        for i, (info, target, existing) in enumerate(plan):
            def lied(_count, entry=info.filename):
                raise UploadRejected(f'"{entry}" in {name} is bigger than the zip says; '
                                     "it was not accepted.")
            tmp = staging / f"entry-{i}"
            try:
                with zf.open(info) as src:
                    _copy_capped(src, tmp, min(info.file_size, max_file), lied)
            except (zipfile.BadZipFile, zlib.error, EOFError, NotImplementedError, RuntimeError):
                raise UploadRejected(f'"{info.filename}" in {name} couldn\'t be unpacked.') from None
            staged.append((tmp, target, existing))
    return _install(files_dir, staging, staged)


# --- matching workbook paths to uploads ---------------------------------------------

class UploadResolver:
    """A ``Resolver`` that finds the files a workbook names among a batch's uploads.

    The workbook's paths were written on someone's PC, so only their tail counts: the
    uploaded file whose path shares the longest tail with the text (folder and file names,
    ignoring case) is used; ties go to a file whose whole path matched. A miss returns
    ``files_dir / name`` (which doesn't exist); a tie is recorded in ``ambiguous`` (text ->
    candidate paths relative to files_dir) and also returns a path that doesn't exist.
    A path already inside ``files_dir`` is returned unchanged.
    """

    def __init__(self, files_dir: Path):
        self.files_dir = Path(os.path.abspath(files_dir))
        self.ambiguous: dict[str, list[str]] = {}
        self._files: list[tuple[tuple[str, ...], Path]] = []
        for dirpath, dirnames, filenames in os.walk(self.files_dir):
            dirnames[:] = sorted(d for d in dirnames if not d.startswith(_STAGING))
            for name in sorted(filenames):
                path = Path(dirpath) / name
                if path.is_symlink() or not path.is_file():
                    continue
                rel = path.relative_to(self.files_dir)
                self._files.append((tuple(_key(p) for p in rel.parts), path))

    def _own(self, text: str) -> Path | None:
        if not os.path.isabs(text):
            return None
        norm = Path(os.path.normpath(text))
        if norm == self.files_dir or self.files_dir in norm.parents:
            return norm
        return None

    def __call__(self, folder: Path, text: str) -> Path:
        written = text.strip()
        own = self._own(written)
        if own is not None:
            return own
        win = PureWindowsPath(written)
        parts = win.parts[1:] if win.anchor else win.parts
        want = tuple(_key(p) for p in parts)
        best, candidates = 0, []
        for have, path in self._files:
            n = 0
            while n < len(have) and n < len(want) and have[-1 - n] == want[-1 - n]:
                n += 1
            if n and n > best:
                best, candidates = n, [(have, path)]
            elif n and n == best:
                candidates.append((have, path))
        if len(candidates) == 1:
            return candidates[0][1]
        whole = [path for have, path in candidates if len(have) == best]
        if len(whole) == 1:
            return whole[0]
        name = win.name if win.name not in ("", ".", "..") else _NO_NAME
        fallback = self.files_dir / name
        if candidates:
            self.ambiguous[text] = [p.relative_to(self.files_dir).as_posix() for _h, p in candidates]
            if fallback.exists():
                fallback = self.files_dir / _AMBIGUOUS / name
        return fallback


def file_status(batch_dir: Path, workbook: Path) -> list[tuple[FileRef, Status]]:
    """Each file the workbook names, and whether the batch's uploads have it.

    Raises ``WorkbookError`` if the workbook can't be read.
    """
    workbook = Path(workbook)
    resolve = UploadResolver(Path(batch_dir) / FILES)
    result: list[tuple[FileRef, Status]] = []
    for ref in file_references(workbook):
        path = resolve(workbook.parent, ref.text)
        if ref.text in resolve.ambiguous:
            result.append((ref, "ambiguous"))
        elif path.is_file():
            result.append((ref, "found"))
        else:
            result.append((ref, "missing"))
    return result
