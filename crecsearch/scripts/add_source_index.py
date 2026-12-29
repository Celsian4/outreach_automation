"""Add one source's finished index (built in its own index folder, e.g. on Colab) to the main one.

    python crecsearch/scripts/add_source_index.py SIDE_HOME MAIN_HOME SOURCE [--skip-check]

Copies SOURCE's units, debates, passages and vectors from SIDE into MAIN, with their raw files
and progress, and enables SOURCE there; nothing is embedded again. Nothing in SIDE is changed, and
the other sources in MAIN are left as they are (`crecsearch sources remove SOURCE` takes it out
again). Refuses if either index is running or away, or if their settings (model, version,
passage sizes) differ. First embeds CHECK passages of SIDE again on this computer and compares,
so vectors made elsewhere are known to fit this computer's searches. Stopped half-way, run it
again: units already in MAIN are skipped.
"""
from __future__ import annotations

import argparse
import shutil
import sys
from datetime import date
from pathlib import Path

import numpy as np

from crecsearch import cli, colab, indexer
from crecsearch.config import REBUILD_SETTINGS
from crecsearch.index import (_DEBATE_COLS, _PASSAGE_COLS, _UNIT_COLS, DB_NAME, Index, _debate, _passage,
                              _unit)
from crecsearch.progress import Progress

CHECK = 100
FLUSH_EVERY = 10  # units between writes of the vector files


class _Bar:
    def __init__(self, total: int):
        self.bar = None
        if sys.stderr.isatty():
            try:
                from tqdm import tqdm
                self.bar = tqdm(total=total, unit="passage", desc="Adding", unit_scale=True)
            except ImportError:
                pass
        self.done, self.total = 0, total

    def update(self, n: int, what: str) -> None:
        self.done += n
        if self.bar:
            self.bar.update(n)
        else:
            print(f"{self.done:,} of {self.total:,} passages ({what})", flush=True)

    def close(self) -> None:
        if self.bar:
            self.bar.close()


def _refuse(msg: str) -> None:
    raise SystemExit(f"add_source_index: {msg}")


def _check_homes(side: Path, main: Path) -> None:
    for home in (side, main):
        if not (home / DB_NAME).is_file():
            _refuse(f"no index in {home}")
        if cli._moved_note(home) is not None:
            _refuse(f"{home} is marked as being away on another machine ({home / 'MOVED'})")
        if cli._running_pid(home) is not None:
            _refuse(f"an index run is going on {home}; pause it first")
    if side.resolve() == main.resolve():
        _refuse("the two folders are the same")
    a, b = indexer._read_config(side), indexer._read_config(main)
    differ = [f"{n} ({a.get(n) or 'empty'} there, {b.get(n) or 'empty'} here)"
              for n in sorted(REBUILD_SETTINGS) if a.get(n) != b.get(n)]
    if differ:
        _refuse("the two indexes were built with different settings: " + "; ".join(differ))


def _vectors(src: Index, source: str) -> tuple[np.ndarray, list[np.ndarray], np.ndarray, np.ndarray]:
    """(passage rowids sorted, the shards, and for each rowid its shard and row there)."""
    shards = list(src.vectors([source]))
    if not shards:
        _refuse(f"{src.home} has no embedded passages of {source}")
    ids = np.concatenate([i for _, i in shards])
    which = np.concatenate([np.full(len(i), k) for k, (_, i) in enumerate(shards)])
    row = np.concatenate([np.arange(len(i)) for _, i in shards])
    order = np.argsort(ids)
    return ids[order], [m for m, _ in shards], which[order], row[order]


def add(side: Path, main: Path, source: str, *, embedder=None) -> dict[str, int]:
    """`embedder` (None: no check) embeds CHECK of SIDE's passages again, to compare."""
    side, main = Path(side).expanduser(), Path(main).expanduser()
    _check_homes(side, main)
    counts = {"units": 0, "passages": 0, "skipped": 0}
    count = "SELECT count(*) FROM passages WHERE source=?"
    with Index(side, readonly=True) as src:
        ids, mats, which, row = _vectors(src, source)
        units = src.conn.execute(f"SELECT id, {_UNIT_COLS}, year FROM units WHERE source=? "
                                 "ORDER BY year, unit_id", (source,)).fetchall()
        n = src.conn.execute("SELECT count(*) FROM passages WHERE source=?", (source,)).fetchone()[0]
        if n != len(ids):
            _refuse(f"{side} holds {n:,} passages of {source} but {len(ids):,} vectors: it isn't finished")
        for r in units:
            for path in indexer.raw_paths(side, indexer.UnitRef(source, r[2], r[3])):
                if not path.is_file():
                    _refuse(f"missing raw file {path}")
        if embedder is not None:
            result = colab.parity(embedder, colab.sample_stored(src, CHECK, sources=[source]))
            print(f"Checked {result.n} passages: closest match to this computer's own numbers, lowest "
                  f"{result.min:.4f}, average {result.mean:.4f} (1 = identical)")
            if not result.ok:
                _refuse("the vectors don't match what this computer computes; nothing was changed")
        with cli._Running(main), Index(main) as dst, \
                Progress(main / indexer.PROGRESS_NAME) as progress:
            had = dst.conn.execute(count, (source,)).fetchone()[0]  # (an earlier batch of this source)
            bar = _Bar(n)
            waiting: list[tuple[str, str, int]] = []

            def flush():
                if waiting:
                    dst.flush_shards()
                    progress.mark_indexed([(source, u) for u, _, _ in waiting],
                                          passages=sum(k for _, _, k in waiting))
                    waiting.clear()

            for unit_row, *cols in units:
                unit = _unit(cols)
                rows = src.conn.execute(
                    f"SELECT id, debate, {_PASSAGE_COLS} FROM passages WHERE unit=? ORDER BY id",
                    (unit_row,)).fetchall()
                ref = indexer.UnitRef(source, unit.unit_id, unit.package_id)
                for a, b in zip(indexer.raw_paths(side, ref), indexer.raw_paths(main, ref)):
                    b.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(a, b)
                progress.add_listed(source, date(unit.year, 1, 1), date(unit.year, 12, 31),
                                    [(unit.unit_id, unit.package_id, unit.year)])
                if dst.has_unit(source, unit.unit_id):
                    counts["skipped"] += 1
                    waiting.append((unit.unit_id, unit.package_id, 0))
                else:
                    debates = src.conn.execute(f"SELECT id, {_DEBATE_COLS} FROM debates WHERE unit=? "
                                               "ORDER BY ordinal", (unit_row,)).fetchall()
                    by_debate: dict[int, list] = {}
                    for r in rows:
                        by_debate.setdefault(r[1], []).append(r)
                    ordered = [r for d in debates for r in by_debate.get(d[0], [])]
                    at = np.searchsorted(ids, [r[0] for r in ordered])
                    vectors = np.stack([mats[which[i]][row[i]] for i in at]).astype(np.int8)
                    dst.add(unit, [(_debate(d[1:]), [_passage(r[2:]) for r in by_debate.get(d[0], [])])
                                   for d in debates], vectors)
                    counts["units"] += 1
                    counts["passages"] += len(rows)
                    waiting.append((unit.unit_id, unit.package_id, len(rows)))
                if len(waiting) >= FLUSH_EVERY:
                    flush()
                bar.update(len(rows), unit.unit_id)
            flush()
            enabled = dst.config.sources_enabled
            enabled.setdefault(source, list(indexer._read_config(side).sources_enabled.get(source, [1789, None])))
            dst.config.set_sources_enabled(enabled)
            bar.close()
            have = dst.conn.execute(count, (source,)).fetchone()[0]
            stored = sum(len(i) for _, i in dst.vectors([source]))
    want = had + counts["passages"]
    if not have == stored == want:
        _refuse(f"{main} now holds {have:,} passages and {stored:,} vectors of {source}; expected {want:,}")
    return counts


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("side", type=Path)
    p.add_argument("main", type=Path)
    p.add_argument("source")
    p.add_argument("--skip-check", action="store_true", help="don't compare vectors with this computer's")
    args = p.parse_args(argv)
    embedder = None
    if not args.skip_check:
        _check_homes(args.side.expanduser(), args.main.expanduser())  # before loading the model
        embedder = cli.Deps().make_embedder(indexer._read_config(args.main.expanduser()))
    out = add(args.side, args.main, args.source, embedder=embedder)
    print(f"Added {out['units']} units, {out['passages']:,} passages"
          + (f" ({out['skipped']} units were already there)" if out["skipped"] else "") + ".")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
