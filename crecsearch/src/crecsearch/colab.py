"""Helpers for embedding the index on Google Colab (crecsearch/notebooks/crecsearch_colab_embed.ipynb).

Nothing here imports torch or sentence_transformers: the parity check takes any embedder with
`documents(texts)` (the real `embed.Embedder` on Colab, `FakeEmbedder` in tests).

The Mac packs two files with crecsearch/scripts/pack_for_colab.sh: the code (`CODE_TAR`) and the whole
index home (`HOME_TAR`, raw files included), with their SHA-256s in `MANIFEST`. On Colab the
index is unpacked to local disk and embedded in chunks; after each chunk the index home
*without* raw/ (raw files never change while embedding) is saved to Drive as a numbered
checkpoint (`STATE_PREFIX`NNNN.tar plus a .sha256 beside it; the last KEEP_CHECKPOINTS kept).
A fresh machine restores the original tar's raw/ and then the newest checkpoint that verifies.
The finished index goes back whole (`FINAL_TAR`), so the Mac needs only that one file.
"""
from __future__ import annotations

import hashlib
import os
import re
import shutil
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Sequence

import numpy as np

from crecsearch.embed import quantize

CODE_TAR = "crecsearch-code.tar.gz"
HOME_TAR = "CRECSearch.tar"
MANIFEST = "SHA256SUMS"
MAC_SETTINGS = "mac-settings.txt"
STATE_PREFIX = "CRECSearch-state-"
FINAL_TAR = "CRECSearch-final.tar"
KEEP_CHECKPOINTS = 2
CHUNK = 8 * 1024 * 1024
# Files of a run (never carried from one machine to another) and the raw files' folder.
RUN_FILES = ("RUNNING", "PAUSE", ".writer.lock", "MOVED")
RAW_DIR = "raw"
PARITY_MIN = 0.99    # lowest cosine any re-embedded passage may have to its stored vector
PARITY_MEAN = 0.995  # and the mean
# Settings the notebook changes for the GPU; the Mac's values go back with the index.
GPU_SETTINGS = ("embed_batch", "embed_clear_every", "embed_dtype", "prepare_processes", "embed_tokens")
MAX_PREPARE = 8  # processes preparing units ahead of the GPU (cores less two, at most this)
# embed_batch by GPU (passages per model call; config allows 1-256). embed_clear_every 256:
# one model call per indexer group (EMBED_GROUP), since CUDA doesn't keep memory as MPS does.
GPU_BATCH = {"A100": 128, "H100": 128, "L4": 64, "T4": 32}
# tokens per model call: batches made by length (embed_tokens), at most GPU_BATCH passages; an
# L4 ran fastest at about 32 passages of ~500 tokens (2026-12-17)
GPU_TOKENS = {"A100": 49152, "H100": 49152, "L4": 16384, "T4": 8192}
DEFAULT_TOKENS = 8192
DEFAULT_BATCH = 32
CLEAR_EVERY = 256
# Pins the notebook would install from crecsearch's pyproject.toml; these come from Colab instead.
COLAB_PROVIDES = ("torch", "torchvision", "pillow", "numpy")


# ---- files -------------------------------------------------------------------------------------
def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        while chunk := fh.read(CHUNK):
            h.update(chunk)
    return h.hexdigest()


def read_sums(path: Path) -> dict[str, str]:
    """{file name: sha256} from a `shasum -a 256` / `sha256sum` style file."""
    out = {}
    for line in Path(path).read_text().splitlines():
        m = re.fullmatch(r"([0-9a-fA-F]{64}) [ *](.+)", line.strip())
        if m:
            out[Path(m.group(2)).name] = m.group(1).lower()
    return out


def write_sums(path: Path, sums: dict[str, str]) -> None:
    tmp = Path(str(path) + ".tmp")
    tmp.write_text("".join(f"{h}  {name}\n" for name, h in sums.items()))
    os.replace(tmp, path)


def _excludes(raw: bool) -> list[str]:
    names = list(RUN_FILES) + ([] if raw else [RAW_DIR])
    return [f"--exclude=./{n}" for n in names]


def write_tar(home: Path, dest: Path, *, raw: bool) -> str:
    """Tar the index home (with or without raw/; never the run files) to `dest` atomically:
    written to dest.tmp, flushed to disk, then renamed; the .sha256 beside it is written last.
    Returns the SHA-256, computed as the bytes are written (one pass)."""
    dest = Path(dest)
    tmp = dest.with_name(dest.name + ".tmp")
    h = hashlib.sha256()
    proc = subprocess.Popen(["tar", "-cf", "-", *_excludes(raw), "-C", str(home), "."],
                            stdout=subprocess.PIPE)
    try:
        with open(tmp, "wb") as out:
            while chunk := proc.stdout.read(CHUNK):
                h.update(chunk)
                out.write(chunk)
            out.flush()
            os.fsync(out.fileno())
    finally:
        proc.stdout.close()
        code = proc.wait()
    if code != 0:
        tmp.unlink(missing_ok=True)
        raise RuntimeError(f"tar of {home} failed (exit {code}); {dest} was not changed")
    digest = h.hexdigest()
    os.replace(tmp, dest)
    write_sums(dest.with_name(dest.name + ".sha256"), {dest.name: digest})
    return digest


def _gnu_tar() -> bool:
    try:
        return "GNU tar" in subprocess.run(["tar", "--version"], capture_output=True,
                                           text=True).stdout
    except OSError:
        return False


def extract_verified(tar: Path, sha: str, dest: Path) -> None:
    """Extract `tar` into `dest` (made), checking its SHA-256 in the same read. On a mismatch
    `dest` is removed and ValueError raised."""
    dest = Path(dest)
    dest.mkdir(parents=True, exist_ok=True)
    h = hashlib.sha256()
    quiet = ["--warning=no-unknown-keyword"] if _gnu_tar() else []  # (macOS tar's own headers)
    proc = subprocess.Popen(["tar", "-xf", "-", *quiet, "-C", str(dest)], stdin=subprocess.PIPE)
    try:
        with open(tar, "rb") as fh:
            while chunk := fh.read(CHUNK):
                h.update(chunk)
                proc.stdin.write(chunk)
    finally:
        proc.stdin.close()
        code = proc.wait()
    if code != 0:
        raise RuntimeError(f"extracting {tar} failed (tar exit {code})")
    if h.hexdigest() != sha.lower():
        shutil.rmtree(dest, ignore_errors=True)
        raise ValueError(f"{tar} does not match its SHA-256 (damaged or incomplete copy)")


def checkpoints(folder: Path) -> list[Path]:
    """Checkpoint tars in `folder` that have a .sha256 beside them, newest (highest number) first."""
    found = []
    for p in Path(folder).glob(f"{STATE_PREFIX}*.tar"):
        m = re.fullmatch(re.escape(STATE_PREFIX) + r"(\d+)\.tar", p.name)
        if m and p.with_name(p.name + ".sha256").is_file():
            found.append((int(m.group(1)), p))
    return [p for _, p in sorted(found, reverse=True)]


def save_checkpoint(home: Path, folder: Path) -> Path:
    """Save the index home without raw/ as the next checkpoint; drop all but the newest
    KEEP_CHECKPOINTS (older ones only after the new one is complete)."""
    have = checkpoints(folder)
    n = 1 + (int(have[0].name[len(STATE_PREFIX):-4]) if have else 0)
    dest = Path(folder) / f"{STATE_PREFIX}{n:04d}.tar"
    write_tar(home, dest, raw=False)
    for old in checkpoints(folder)[KEEP_CHECKPOINTS:]:
        old.with_name(old.name + ".sha256").unlink(missing_ok=True)
        old.unlink(missing_ok=True)
    return dest


def restore(folder: Path, home: Path, log=print) -> str:
    """Make `home` (absent) from the Drive `folder`: the original HOME_TAR (checked against
    MANIFEST), then, if any, the newest checkpoint that verifies in place of everything but raw/
    (one that doesn't is renamed NAME.damaged, so it is never counted again).
    Built in home.partial and renamed, so an interrupted restore leaves no half index at
    `home`. Returns a description of what was restored."""
    folder, home = Path(folder), Path(home)
    if home.exists():
        raise FileExistsError(f"{home} already exists")
    part = home.with_name(home.name + ".partial")
    shutil.rmtree(part, ignore_errors=True)
    sums = read_sums(folder / MANIFEST)
    if HOME_TAR not in sums:
        raise ValueError(f"{folder / MANIFEST} has no SHA-256 for {HOME_TAR}")
    log(f"Unpacking {HOME_TAR} (checking its SHA-256 as it is read)...")
    extract_verified(folder / HOME_TAR, sums[HOME_TAR], part)
    what = f"the Mac's copy ({HOME_TAR})"
    for cp in checkpoints(folder):
        want = read_sums(cp.with_name(cp.name + ".sha256")).get(cp.name)
        if want is None:
            continue
        stage = home.with_name(home.name + ".checkpoint")
        shutil.rmtree(stage, ignore_errors=True)
        log(f"Unpacking checkpoint {cp.name}...")
        try:
            extract_verified(cp, want, stage)
        except ValueError as exc:
            log(f"  skipped (renamed to .damaged): {exc}")
            os.replace(cp, cp.with_name(cp.name + ".damaged"))
            continue
        for entry in part.iterdir():
            if entry.name != RAW_DIR:
                shutil.rmtree(entry) if entry.is_dir() and not entry.is_symlink() else entry.unlink()
        for entry in stage.iterdir():
            os.replace(entry, part / entry.name)
        shutil.rmtree(stage)
        what = f"checkpoint {cp.name} (raw files from {HOME_TAR})"
        break
    os.replace(part, home)
    return what


# ---- settings ----------------------------------------------------------------------------------
def gpu_settings(gpu_name: str, cpus: int | None = None) -> dict[str, str]:
    """`crecsearch config set` values for a GPU (named as torch.cuda.get_device_name gives it)
    on a machine with `cpus` cores (default: this one's): the units are read and split in
    cores-less-two processes (at most MAX_PREPARE) while the GPU embeds."""
    batch = next((b for key, b in GPU_BATCH.items() if key in gpu_name.upper()), DEFAULT_BATCH)
    tokens = next((t for key, t in GPU_TOKENS.items() if key in gpu_name.upper()), DEFAULT_TOKENS)
    cpus = cpus if cpus is not None else (os.cpu_count() or 2)
    return {"embed_batch": str(batch), "embed_clear_every": str(CLEAR_EVERY), "embed_dtype": "auto",
            "prepare_processes": str(max(1, min(MAX_PREPARE, cpus - 2))), "embed_tokens": str(tokens)}


def read_settings(path: Path) -> dict[str, str]:
    """NAME=VALUE lines (only GPU_SETTINGS names; values letters, digits, . _ -)."""
    out = {}
    for line in Path(path).read_text().splitlines():
        name, sep, value = line.strip().partition("=")
        if sep and name in GPU_SETTINGS and re.fullmatch(r"[A-Za-z0-9._-]+", value):
            out[name] = value
    return out


def cli_args(command: str, home: Path, *extra: str) -> list[str]:
    """Arguments for `python -m crecsearch` (the notebook builds every command here, so the
    tests can parse them all): index | status | config | config-set NAME VALUE | pause."""
    home = str(home)
    if command == "index":
        return ["index", "--only", "embed", "--home", home]
    if command == "config-set":
        name, value = extra
        return ["config", "set", name, value, "--home", home]
    if command in ("status", "config", "pause"):
        return [command, "--home", home]
    raise ValueError(f"unknown command {command!r}")


def chunk_command(python: str, home: Path, seconds: int, grace: int = 900,
                  progress: str = "lines") -> list[str]:
    """One embedding chunk: `timeout` sends SIGINT after `seconds` (the indexer then finishes
    its group, saves and exits 0 "Paused"); KILL `grace` seconds later only if it hangs.
    `progress` bar (a terminal: warnings go to the index's log file) or lines (a notebook)."""
    return ["timeout", "-s", "INT", "-k", str(grace), "--preserve-status", str(int(seconds)),
            python, "-m", "crecsearch", *cli_args("index", home), "--progress", progress]


def search_requirements(pyproject: Path) -> tuple[list[str], list[str]]:
    """(requirements to pip install, pins left to Colab's own packages) from crecsearch's
    pyproject.toml: its dependencies and its `embed` extra."""
    import tomllib

    project = tomllib.loads(Path(pyproject).read_text())["project"]
    install, held = [], []
    for req in [*project["dependencies"], *project["optional-dependencies"]["embed"]]:
        name = re.split(r"[\[<>=!~; ]", req, maxsplit=1)[0].lower()
        (held if name in COLAB_PROVIDES else install).append(req)
    return install, held


def pinned(reqs: Iterable[str]) -> dict[str, str]:
    """{name: version} for the `name==version` requirements."""
    out = {}
    for req in reqs:
        m = re.fullmatch(r"([A-Za-z0-9._-]+)==([A-Za-z0-9.+_-]+)", req.strip())
        if m:
            out[m.group(1).lower()] = m.group(2)
    return out


# ---- status ------------------------------------------------------------------------------------
_COUNTS = re.compile(r"^.+: listed (\d+), downloaded (\d+), indexed (\d+), failed (\d+)$")


@dataclass
class StatusSummary:
    index: str | None = None
    running: bool = False
    moved: bool = False
    listed: int = 0
    downloaded: int = 0      # downloaded, waiting to be embedded: the work left on Colab
    indexed: int = 0
    failed: int = 0
    passages: int = 0
    rate: float = 0.0
    nothing: bool = False    # "Nothing indexed yet"


def parse_status(text: str) -> StatusSummary:
    """Read `crecsearch status` output (cli.cmd_status) into numbers."""
    s = StatusSummary()
    for line in text.splitlines():
        line = line.strip()
        if line.startswith("Nothing indexed yet"):
            s.nothing = True
        elif line.startswith("Index: "):
            s.index = line[len("Index: "):]
        elif line.startswith("Run: "):
            s.running = line.startswith("Run: running")
        elif line.startswith("Moved: "):
            s.moved = True
        elif m := _COUNTS.match(line):
            s.listed += int(m.group(1))
            s.downloaded += int(m.group(2))
            s.indexed += int(m.group(3))
            s.failed += int(m.group(4))
        elif m := re.match(r"Passages saved: (\d+); ([\d.]+) passages/s", line):
            s.passages, s.rate = int(m.group(1)), float(m.group(2))
    return s


# ---- parity ------------------------------------------------------------------------------------
@dataclass
class Sample:
    rowid: int
    text: str
    stored: np.ndarray  # int8, as saved by the Mac


@dataclass
class ParityResult:
    n: int
    min: float
    mean: float
    worst: list[tuple[int, float]]  # (passage rowid, cosine), lowest first

    @property
    def ok(self) -> bool:
        return self.n > 0 and self.min >= PARITY_MIN and self.mean >= PARITY_MEAN


def sample_stored(index, n: int = 200, *, sources: Sequence[str] | None = None,
                  seed: int = 0) -> list[Sample]:
    """Up to `n` passages already embedded (committed shards), picked at random over all of
    them, with their stored int8 vectors. `index` may be read-only."""
    shards = [(mat, ids) for mat, ids in index.vectors(sources) if len(ids)]
    total = sum(len(ids) for _, ids in shards)
    if not total:
        return []
    rng = np.random.default_rng(seed)
    picks = np.sort(rng.choice(total, size=min(n * 2, total), replace=False))
    chosen: list[tuple[int, np.ndarray]] = []
    start = 0
    for mat, ids in shards:
        here = picks[(picks >= start) & (picks < start + len(ids))] - start
        chosen += [(int(ids[i]), np.array(mat[i], dtype=np.int8)) for i in here]
        start += len(ids)
    texts = dict(_texts(index, [r for r, _ in chosen]))
    out = [Sample(r, texts[r], v) for r, v in chosen if r in texts]  # (deleted rows: skipped)
    order = rng.permutation(len(out))[:n]
    return [out[i] for i in sorted(order)]


def _texts(index, rowids: list[int]) -> Iterable[tuple[int, str]]:
    for i in range(0, len(rowids), 500):
        chunk = rowids[i:i + 500]
        yield from index.conn.execute(
            f"SELECT id, text FROM passages WHERE id IN ({','.join('?' * len(chunk))})", chunk)


def cosines(a: np.ndarray, b: np.ndarray) -> np.ndarray:
    a, b = np.asarray(a, dtype=np.float32), np.asarray(b, dtype=np.float32)
    na, nb = np.linalg.norm(a, axis=1), np.linalg.norm(b, axis=1)
    return (a * b).sum(axis=1) / np.maximum(na * nb, 1e-12)


def parity(embedder, samples: Sequence[Sample]) -> ParityResult:
    """Embed the samples' texts as the indexer does (`documents`, then `quantize`) and compare
    with the stored int8 vectors."""
    if not samples:
        return ParityResult(0, 0.0, 0.0, [])
    q = quantize(np.asarray(embedder.documents([s.text for s in samples])))
    stored = np.stack([s.stored for s in samples])
    if q.shape != stored.shape:
        raise ValueError(f"re-embedded vectors have shape {q.shape}; stored ones {stored.shape} "
                         "(a different dims setting?)")
    cos = cosines(q, stored)
    order = np.argsort(cos)
    return ParityResult(len(samples), float(cos.min()), float(cos.mean()),
                        [(samples[i].rowid, float(cos[i])) for i in order[:5]])
