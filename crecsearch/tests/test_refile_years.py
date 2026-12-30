"""A Globe passage is filed under the year of its debate, not under the year its volume or session
began; `Index.refile_years` and scripts/refile_years.py put right what was stored before."""
from __future__ import annotations

import importlib.util
import sys
from dataclasses import replace
from datetime import date
from pathlib import Path

import numpy as np
import pytest

from crecsearch import index as index_mod
from crecsearch import table as table_mod
from crecsearch.index import Index, IndexFilters
from crecsearch.model import filed_year
from crecsearch.testing import factories as f

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "refile_years.py"

DAYS = [date(1861, 12, 3), date(1862, 2, 26), date(1862, 7, 1), date(1863, 1, 5)]


def add_unit(ix: Index, source: str, unit_id: str, days, seed: int = 0, each: int = 2, **unit) -> dict[str, np.ndarray]:
    """A unit with one debate on each of `days`; {passage_id: its vector}."""
    u, dps = f.unit_with(f.unit(unit_id, source=source, day=days[0], edition="bound", **unit),
                         *[[f"tariff on wool {unit_id} {i} {k}" for k in range(each)] for i in range(len(days))])
    dps = [(replace(d, date=day), ps) for (d, ps), day in zip(dps, days)]
    vecs = f.vectors_for(dps, seed=seed)
    ix.add(u, dps, vecs)
    return dict(zip([p.passage_id for _, ps in dps for p in ps], vecs))


def stored(ix: Index, **years) -> dict[str, np.ndarray]:
    """{passage_id: vector} in the vector files of these years."""
    out = {}
    for mat, ids in ix.vectors(["globe-paddle"], **years):
        for rowid, vec in zip(ids.tolist(), mat):
            [p] = ix.passages([rowid])
            assert p.passage_id not in out
            out[p.passage_id] = np.array(vec)
    return out


def same(a: dict, b: dict) -> bool:
    return a.keys() == b.keys() and all(np.array_equal(a[k], b[k]) for k in a)


def misfile(ix: Index, vectors: dict[str, np.ndarray]) -> None:
    """Put the index in the state an earlier version left: every passage under its unit's year."""
    c = ix.conn
    c.execute("UPDATE passages SET year=(SELECT year FROM units WHERE id=passages.unit)")
    c.execute("DELETE FROM shards")
    for path in (ix.home / "vectors").rglob("*.npy"):
        path.unlink()
    for pid, source, year, passage_id in c.execute("SELECT id, source, year, passage_id FROM passages").fetchall():
        c.execute("INSERT OR REPLACE INTO pending_vectors VALUES (?,?,?,?)", (pid, source, year, vectors[passage_id].tobytes()))
    ix.flush_shards()


@pytest.mark.parametrize("source, year", [("globe", 1862), ("globe-paddle", 1862), ("globe-dots", 1862),
                                          ("CRECB-scanned", 1861), ("statutes", 1861), ("globetrotter", 1861)])
def test_only_the_globe_is_filed_by_the_debates_date(source, year):
    assert filed_year(source, 1861, date(1862, 7, 1)) == year


def test_a_globe_unit_s_debates_are_filed_and_found_under_their_own_years(tmp_path):
    with Index(tmp_path / "home") as ix:
        vecs = add_unit(ix, "globe-paddle", "congress-37-session-2", DAYS)
        ix.flush_shards()
        assert ix.coverage() == {"globe-paddle": {1861: 2, 1862: 4, 1863: 2}}
        in_1862 = stored(ix, year_from=1862, year_to=1862)
        assert same(in_1862, {k: v for k, v in vecs.items() if "-d1-" in k or "-d2-" in k})
        hits = ix.fts(["tariff"], IndexFilters(year_from=1862, year_to=1862), 10)
        assert {p.passage_id for p in ix.passages([r for r, _ in hits])} == set(in_1862)


def test_a_volume_year_does_not_move_a_globe_debate(tmp_path):
    with Index(tmp_path / "home") as ix:
        add_unit(ix, "globe", "reel", DAYS[1:3], volume_year=1865)
        assert ix.coverage() == {"globe": {1862: 4}}


def test_the_passage_table_has_the_passages_own_years(tmp_path):
    with Index(tmp_path / "home") as ix:
        add_unit(ix, "globe-paddle", "g", DAYS)
        add_unit(ix, "CRECB-scanned", "r", [date(1913, 1, 2), date(1913, 1, 3)], volume_year=1912)
        rowids = [r[0] for r in ix.conn.execute("SELECT id FROM passages")]
        assert ix.table().meta(rowids) == ix.passage_meta(rowids)
        assert ix.coverage()["CRECB-scanned"] == {1912: 4}


def test_reading_the_years_never_reads_a_passage_s_text(tmp_path):
    with Index(tmp_path / "home") as ix:
        plan = " ".join(str(r) for r in ix.conn.execute("EXPLAIN QUERY PLAN " + table_mod.YEARS, ("globe",)))
        assert "COVERING INDEX" in plan


@pytest.fixture
def old(tmp_path):
    """(index, vectors) as built before: two Globe volumes and a Record one, all under their unit's year."""
    with Index(tmp_path / "home") as ix:
        vecs = add_unit(ix, "globe-paddle", "s1", DAYS, seed=1)
        vecs |= add_unit(ix, "globe-paddle", "s2", [date(1862, 12, 1), date(1863, 2, 2)], seed=2)
        vecs |= add_unit(ix, "CRECB-scanned", "r", [date(1874, 1, 2), date(1874, 1, 3)], seed=3, volume_year=1873)
        misfile(ix, vecs)
        assert ix.coverage() == {"CRECB-scanned": {1873: 4}, "globe-paddle": {1861: 8, 1862: 4}}
        yield ix, vecs


def test_refile_moves_passages_and_vectors_to_their_years(old):
    ix, vecs = old
    record = {k: v for k, v in vecs.items() if k.startswith("r-")}
    assert ix.misfiled("globe-paddle") == 8
    assert ix.refile_years("globe-paddle") == 8
    assert ix.misfiled("globe-paddle") == 0
    assert ix.coverage() == {"CRECB-scanned": {1873: 4}, "globe-paddle": {1861: 2, 1862: 6, 1863: 4}}
    assert same(stored(ix), {k: v for k, v in vecs.items() if k not in record})
    for year in (1861, 1862, 1863):
        assert len(stored(ix, year_from=year, year_to=year)) == ix.coverage()["globe-paddle"][year]
    assert ix.conn.execute("SELECT count(*) FROM pending_vectors").fetchone() == (0,)
    hits = ix.fts(["tariff"], IndexFilters(year_from=1863, year_to=1863), 20)
    assert len(hits) == 4
    ix.conn.execute("INSERT INTO passages_fts(passages_fts) VALUES ('integrity-check')")
    assert ix.refile_years("globe-paddle") == 0                 # again: nothing to do


def test_refile_moves_a_whole_year_and_leaves_no_empty_file(tmp_path):
    with Index(tmp_path / "home") as ix:
        vecs = add_unit(ix, "globe-paddle", "s1", [date(1861, 12, 3), date(1862, 2, 1)])
        misfile(ix, vecs)
        ix.conn.execute("UPDATE debates SET date='1862-01-09'")
        assert ix.refile_years("globe-paddle") == 4
        assert [p.name for p in sorted((ix.home / "vectors" / "globe-paddle").iterdir())] == ["1862.ids.npy", "1862.npy"]
        assert same(stored(ix), vecs)


def test_vectors_not_yet_in_a_file_are_refiled_too(tmp_path):
    with Index(tmp_path / "home") as ix:
        vecs = add_unit(ix, "globe-paddle", "s1", DAYS)
        ix.conn.execute("UPDATE passages SET year=1861")
        ix.conn.execute("UPDATE pending_vectors SET year=1861")
        assert ix.refile_years("globe-paddle") == 6
        assert same(stored(ix), vecs) and ix.coverage() == {"globe-paddle": {1861: 2, 1862: 4, 1863: 2}}


@pytest.mark.parametrize("step", ["_rewrite", "flush_shards", "_commit_shard"])
def test_refile_stopped_half_way_loses_nothing(old, monkeypatch, step):
    ix, vecs = old
    home = ix.home

    def stop(*_a, **_k):
        raise KeyboardInterrupt
    monkeypatch.setattr(Index, step, stop)
    with pytest.raises(KeyboardInterrupt):
        ix.refile_years("globe-paddle")
    monkeypatch.undo()
    ix.close()
    with Index(home) as again:
        again.refile_years("globe-paddle")
        assert again.coverage()["globe-paddle"] == {1861: 2, 1862: 6, 1863: 4}
        assert same(stored(again), {k: v for k, v in vecs.items() if not k.startswith("r-")})


def test_refile_refuses_when_a_vector_is_missing(old):
    ix, _ = old
    rowid = ix.conn.execute("SELECT p.id FROM passages p JOIN debates d ON d.id=p.debate "
                            "WHERE p.source='globe-paddle' AND d.date LIKE '1863%'").fetchone()[0]
    path = ix._paths("globe-paddle", 1861)[1]
    ids = np.load(path)
    ids[ids == rowid] = 10 ** 6
    np.save(path, ids)
    before = ix.coverage()
    with pytest.raises(RuntimeError, match="damaged"):
        ix.refile_years("globe-paddle")
    assert ix.coverage() == before


def test_refile_is_for_the_globe_alone(old):
    ix, _ = old
    with pytest.raises(ValueError, match="CRECB-scanned"):
        ix.refile_years("CRECB-scanned")


# ---- the script ---------------------------------------------------------------------------
def script():
    spec = importlib.util.spec_from_file_location("refile_years", SCRIPT)
    mod = importlib.util.module_from_spec(spec)
    sys.modules["refile_years"] = mod
    spec.loader.exec_module(mod)
    return mod


def test_script_dry_run_then_real(old, capsys):
    ix, _ = old
    home = ix.home
    ix.close()
    assert script().main([str(home), "--dry-run"]) == 0
    assert "globe-paddle: 8 of 12 passages are filed under another year than their debate's" in capsys.readouterr().out
    with Index(home, readonly=True) as r:
        assert r.coverage()["globe-paddle"] == {1861: 8, 1862: 4}
    assert script().main([str(home)]) == 0
    assert "globe-paddle: 8 of 12 passages moved" in capsys.readouterr().out
    with Index(home, readonly=True) as r:
        assert r.coverage() == {"CRECB-scanned": {1873: 4}, "globe-paddle": {1861: 2, 1862: 6, 1863: 4}}
    assert script().main([str(home), "globe-paddle"]) == 0
    assert "0 of 12 passages" in capsys.readouterr().out


def test_script_refuses(old, tmp_path):
    ix, _ = old
    home = ix.home
    ix.close()
    for args in ([str(tmp_path / "none")], [str(home), "statutes"], [str(home), "globe"]):
        with pytest.raises(SystemExit, match="refile_years: "):
            script().main(args)
    (home / index_mod.DB_NAME).with_name("MOVED").write_text("away")
    with pytest.raises(SystemExit, match="refile_years: "):
        script().main([str(home)])
