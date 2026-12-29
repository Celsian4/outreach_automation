"""Index.set_texts: the one place where a stored passage's text and vector change."""
import numpy as np
import pytest

from crecsearch import index as index_mod
from crecsearch import table as table_mod
from crecsearch.index import Index, ReadOnlyIndex
from crecsearch.testing import factories as f


def vec(value: int, dims: int = 8) -> np.ndarray:
    return np.full((1, dims), value, dtype=np.int8)


@pytest.fixture
def home(tmp_path):
    with Index(tmp_path / "ix") as ix:
        u, debates = f.unit_with(f.unit("U1"), ["the tarjff on wool", "second passage"], ["third passage"])
        ix.add(u, debates, f.vectors_for(debates))
        ix.flush_shards()
    return tmp_path / "ix"


def words(ix, *terms):
    return [ix.passages([i])[0].passage_id for i, _ in ix.fts(list(terms), None, 10)]


def rows(ix):
    return {int(i): m.copy() for mat, ids in ix.vectors() for m, i in zip(mat, ids)}


def test_the_new_words_are_found_and_the_old_ones_are_not(home):
    with Index(home) as ix:
        ix.set_texts([("U1-d0-p0", "the tariff on wool")], vec(7))
    with Index(home, readonly=True) as ix:
        assert ix.passage("U1-d0-p0").text == "the tariff on wool"
        assert words(ix, "tariff") == ["U1-d0-p0"] and words(ix, "tarjff") == []
        assert words(ix, "wool") == ["U1-d0-p0"] and words(ix, "second") == ["U1-d0-p1"]


def test_only_that_passage_s_vector_changes(home):
    with Index(home) as ix:
        before = rows(ix)
        ix.set_texts([("U1-d0-p1", "2nd passage")], vec(7))
        after = rows(ix)
    assert before.keys() == after.keys()
    changed = [i for i in before if not np.array_equal(before[i], after[i])]
    assert len(changed) == 1 and (after[changed[0]] == 7).all()


def test_a_vector_still_waiting_for_its_shard_is_replaced_there(tmp_path):
    with Index(tmp_path / "ix") as ix:
        u, debates = f.unit_with(f.unit("U1"), ["one", "two"])
        ix.add(u, debates, f.vectors_for(debates))
        ix.set_texts([("U1-d0-p1", "2")], vec(7))
        ix.flush_shards()
        assert (rows(ix)[2] == 7).all() and not (rows(ix)[1] == 7).all()


def test_a_refused_change_leaves_everything_as_it_was(home):
    with Index(home) as ix:
        before = rows(ix)
        with pytest.raises(KeyError):
            ix.set_texts([("U1-d0-p0", "x"), ("nope", "y")], np.vstack([vec(7), vec(7)]))
        with pytest.raises(ValueError):
            ix.set_texts([("U1-d0-p0", "x")], vec(7, dims=4))
        with pytest.raises(ValueError):
            ix.set_texts([("U1-d0-p0", "x")], np.vstack([vec(7), vec(7)]))
        assert ix.passage("U1-d0-p0").text == "the tarjff on wool"
        assert all(np.array_equal(before[i], row) for i, row in rows(ix).items())
    with Index(home, readonly=True) as ix, pytest.raises(ReadOnlyIndex):
        ix.set_texts([("U1-d0-p0", "x")], vec(7))


def test_a_stop_between_vector_and_text_leaves_the_old_text_to_be_done_again(home, monkeypatch):
    with Index(home) as ix:
        real = index_mod._atomic_save

        def save_then_stop(path, arr):
            real(path, arr)
            raise KeyboardInterrupt

        monkeypatch.setattr(index_mod, "_atomic_save", save_then_stop)
        with pytest.raises(KeyboardInterrupt):
            ix.set_texts([("U1-d0-p0", "the tariff on wool")], vec(7))
    monkeypatch.undo()
    with Index(home) as ix:
        assert ix.passage("U1-d0-p0").text == "the tarjff on wool"
        ix.set_texts([("U1-d0-p0", "the tariff on wool")], vec(7))
        assert words(ix, "tariff") == ["U1-d0-p0"] and len(rows(ix)) == 3


def test_the_passage_table_is_kept_not_read_again(home, monkeypatch):
    with Index(home, readonly=True) as reader:
        table = reader.table()
        with Index(home) as ix:
            ix.set_texts([("U1-d0-p0", "a much longer text " * 500)], vec(7))
        monkeypatch.setattr(table_mod.PassageTable, "read", classmethod(lambda *a: pytest.fail("read again")))
        assert reader.table() is table
