"""Corrections of misread text: the record of them, and an index brought in line with it."""
import os

import numpy as np
import pytest

from crecsearch import corrections as c
from crecsearch.embed import quantize
from crecsearch.index import Index
from crecsearch.testing import factories as f
from crecsearch.testing.fakes import FakeEmbedder

SHARED = "Mr. SMITH. The duty on wo0l is too high."
A = f"Opening words of the debate.\n\n{SHARED}"
B = f"{SHARED}\n\nMr. JONES. I do not agree with the Senator."


def build(home, *texts):
    u, debates = f.unit_with(f.unit("U1", scanned=True), list(texts))
    vecs = quantize(FakeEmbedder(8).documents(list(texts)))
    with Index(home) as ix:
        ix.add(u, debates, vecs)
        ix.flush_shards()


@pytest.fixture
def home(tmp_path):
    build(tmp_path / "ix", A, B, "Far away in the debate.")
    return tmp_path / "ix"


@pytest.fixture
def store(tmp_path):
    return c.Store(tmp_path / "site" / "corrections.db")


def fix(store, home, pid, new, who="ann", base=None, at=1000.0):
    with Index(home, readonly=True) as ix:
        shown = store.effective([ix.passage(pid)])[pid].text
        return c.correct(store, ix, pid, c.fingerprint(shown) if base is None else base, new, who=who, at=at)


def line_up(store, home):
    return c.bring_in_line(store, home, lambda ix: FakeEmbedder(8))


def texts(home):
    with Index(home, readonly=True) as ix:
        return [ix.passage(f"U1-d0-p{i}").text for i in range(3)]


def found(home, word):
    with Index(home, readonly=True) as ix:
        return sorted(ix.passages([i])[0].passage_id for i, _ in ix.fts([word], None, 10))


# ---- the same fix in the neighbour -------------------------------------------------------

def test_a_fix_in_the_shared_paragraph_is_made_in_the_neighbour():
    assert c.carry_edit(A, A.replace("wo0l", "wool"), B, "next") == B.replace("wo0l", "wool")
    assert c.carry_edit(B, B.replace("wo0l", "wool"), A, "previous") == A.replace("wo0l", "wool")


def test_a_fix_outside_the_shared_paragraph_is_not():
    assert c.carry_edit(A, A.replace("Opening", "First"), B, "next") is None
    assert c.carry_edit(B, B.replace("agree", "concur"), A, "previous") is None


def test_words_added_at_the_edges_of_the_shared_paragraph_go_along():
    assert c.carry_edit(A, A.replace("Mr. SMITH", "The Hon. Mr. SMITH"), B, "next").startswith("The Hon. Mr. SMITH")
    assert c.carry_edit(B, B.replace("too high.", "too high. Yes."), A, "previous").endswith("too high. Yes.")


def test_a_new_paragraph_beside_the_shared_one_stays_out_of_the_neighbour():
    assert c.carry_edit(B, B.replace("\n\nMr. JONES", "\n\nThe CHAIR. Order.\n\nMr. JONES"), A, "previous") is None
    assert c.carry_edit(A, A.replace("\n\nMr. SMITH", "\n\nThe CHAIR. Order.\n\nMr. SMITH"), B, "next") is None


def test_fixes_on_both_sides_of_the_edge_take_only_the_shared_one_along():
    new = A.replace("Opening", "First").replace("wo0l", "wool")
    assert c.carry_edit(A, new, B, "next") == B.replace("wo0l", "wool")
    new = B.replace("wo0l", "wool").replace("agree", "concur")
    assert c.carry_edit(B, new, A, "previous") == A.replace("wo0l", "wool")


def test_an_edit_across_the_edge_leaves_the_neighbour_alone():
    assert c.carry_edit(A, "Entirely different.", B, "next") is None
    joined = "Opening words of the debate entirely rewritten here: the duty on wool is too high."
    out = c.carry_edit(A, joined, B, "next")
    assert out is None or out.endswith("I do not agree with the Senator.")


def test_passages_that_share_nothing_are_not_touched():
    assert c.carry_edit("one two three four", "one 2 three four", "four five six", "next") is None


# ---- saving, applying, undoing -----------------------------------------------------------

def test_a_correction_reaches_both_passages_and_both_kinds_of_search(store, home):
    done = fix(store, home, "U1-d0-p0", A.replace("wo0l", "wool"))
    assert done.passages == ("U1-d0-p0", "U1-d0-p1")
    assert texts(home)[0] == A                                     # saved; the index not yet changed
    out = line_up(store, home)
    assert (out.done, out.changed, out.reason) == (True, 2, None)
    assert texts(home) == [A.replace("wo0l", "wool"), B.replace("wo0l", "wool"), "Far away in the debate."]
    assert found(home, "wool") == ["U1-d0-p0", "U1-d0-p1"] and found(home, "wo0l") == []
    with Index(home, readonly=True) as ix:
        mat, ids = next(ix.vectors())
        want = quantize(FakeEmbedder(8).documents(texts(home)))
        assert np.array_equal(np.asarray(mat)[np.argsort(ids)], want)
    assert line_up(store, home).changed == 0


def test_undo_puts_the_original_back_in_both(store, home):
    done = fix(store, home, "U1-d0-p0", A.replace("wo0l", "wool"))
    line_up(store, home)
    store.undo(done.id, "bob", at=2000.0)
    line_up(store, home)
    assert texts(home)[:2] == [A, B] and found(home, "wool") == []
    row = store.listing()[0]
    assert (row.who, row.undone_by, row.undone_at) == ("ann", "bob", 2000.0)
    with pytest.raises(c.CannotUndo):
        store.undo(done.id, "bob", at=2001.0)


def test_the_later_correction_is_undone_first(store, home):
    first = fix(store, home, "U1-d0-p0", A.replace("wo0l", "wool"))
    second = fix(store, home, "U1-d0-p1", B.replace("wo0l", "wool").replace("too", "much too"))
    with pytest.raises(c.CannotUndo, match="later"):
        store.undo(first.id, "ann", at=3.0)
    store.undo(second.id, "ann", at=3.0)
    line_up(store, home)
    assert texts(home)[1] == B.replace("wo0l", "wool")
    store.undo(first.id, "ann", at=4.0)
    line_up(store, home)
    assert texts(home)[:2] == [A, B]


def test_the_second_of_two_people_is_told(store, home):
    base = c.fingerprint(A)
    fix(store, home, "U1-d0-p0", A.replace("wo0l", "wool"), base=base)
    with pytest.raises(c.Stale):
        fix(store, home, "U1-d0-p0", A.replace("Opening", "First"), who="bob", base=base)
    assert len(store.listing()) == 1


@pytest.mark.parametrize("text", ["", " \n ", A, A.replace("\n", "\r\n") + "  "])
def test_nothing_to_save_is_refused(store, home, text):
    with pytest.raises(c.NothingToSave):
        fix(store, home, "U1-d0-p0", text)


def test_text_is_tidied(store, home):
    fix(store, home, "U1-d0-p2", "  Far\x00 away,\r\n\r\n\r\n\r\nin the debate. \r\n")
    line_up(store, home)
    assert texts(home)[2] == "Far away,\n\nin the debate."


def test_too_long_is_refused(store, home):
    with pytest.raises(c.TooLong):
        fix(store, home, "U1-d0-p0", "x" * (c.MAX_TEXT + 1))


def test_a_passage_not_read_from_a_scan_is_refused(store, tmp_path):
    u, debates = f.unit_with(f.unit("U1"), ["typed text"])
    with Index(tmp_path / "t") as ix:
        ix.add(u, debates, f.vectors_for(debates))
        ix.flush_shards()
    with Index(tmp_path / "t", readonly=True) as ix, pytest.raises(c.NotScanned):
        c.correct(store, ix, "U1-d0-p0", c.fingerprint("typed text"), "Typed", who="ann", at=1.0)


# ---- rebuilds, busy indexes ---------------------------------------------------------------

def test_a_rebuilt_index_gets_its_corrections_back(store, home, tmp_path):
    fix(store, home, "U1-d0-p0", A.replace("wo0l", "wool"))
    line_up(store, home)
    build(tmp_path / "new", A, B, "Far away in the debate.")
    assert line_up(store, tmp_path / "new").changed == 2
    assert texts(tmp_path / "new")[0] == A.replace("wo0l", "wool")


def test_a_passage_read_differently_now_is_never_written_over(store, home, tmp_path):
    done = fix(store, home, "U1-d0-p0", A.replace("wo0l", "wool"))
    build(tmp_path / "new", "Another text now.", B, "Far away in the debate.")
    out = line_up(store, tmp_path / "new")
    assert out.done and out.changed == 1 and out.left == ("U1-d0-p0",)
    assert texts(tmp_path / "new")[0] == "Another text now."
    with Index(tmp_path / "new", readonly=True) as ix:
        now = store.effective([ix.passage("U1-d0-p0")])["U1-d0-p0"]
    assert (now.text, now.who) == ("Another text now.", None)
    # corrected afresh, then undone: back to what the new index said, not to the old correction
    again = fix(store, tmp_path / "new", "U1-d0-p0", "Another text, now.")
    line_up(store, tmp_path / "new")
    store.undo(again.id, "ann", at=5.0)
    line_up(store, tmp_path / "new")
    assert texts(tmp_path / "new")[0] == "Another text now."
    assert done.id != again.id


def test_a_passage_gone_from_the_index_is_listed_not_an_error(store, home, tmp_path):
    fix(store, home, "U1-d0-p2", "Far away.")
    build(tmp_path / "new", A)
    assert line_up(store, tmp_path / "new").left == ("U1-d0-p2",)


def test_a_busy_index_makes_the_correction_wait(store, home):
    fix(store, home, "U1-d0-p0", A.replace("wo0l", "wool"))
    with Index(home):
        out = line_up(store, home)
        assert not out.done and "index run" in out.reason and texts(home)[0] == A
        with Index(home, readonly=True) as ix:
            now = store.effective([ix.passage("U1-d0-p0")])["U1-d0-p0"]
        assert now.text == A.replace("wo0l", "wool") and now.waiting and now.who == "ann"
    assert line_up(store, home).changed == 2


def test_a_sync_or_an_index_packed_away_makes_it_wait(store, home):
    fix(store, home, "U1-d0-p2", "Far away.")
    (home / "RUNNING").write_text(str(os.getppid()))
    assert not line_up(store, home).done
    (home / "RUNNING").unlink()
    (home / "MOVED").write_text("to Colab")
    assert not line_up(store, home).done
    (home / "MOVED").unlink()
    assert line_up(store, home).done and not (home / "RUNNING").exists()


def test_no_index_or_no_model_makes_it_wait(store, home, tmp_path):
    fix(store, home, "U1-d0-p2", "Far away.")
    assert not line_up(store, tmp_path / "none").done and not (tmp_path / "none").exists()

    def broken(ix):
        raise RuntimeError("no model")

    out = c.bring_in_line(store, home, broken)
    assert not out.done and texts(home)[2] == "Far away in the debate."


def test_with_nothing_corrected_nothing_is_opened_or_written(store, tmp_path):
    assert c.bring_in_line(store, tmp_path / "none", None).done
    assert not (tmp_path / "site").exists()


# ---- found in review ------------------------------------------------------------------------

def test_undoing_an_old_correction_never_touches_a_new_reading(store, home, tmp_path):
    first = fix(store, home, "U1-d0-p2", "B text")
    build(tmp_path / "new", A, B, "X text")
    second = fix(store, tmp_path / "new", "U1-d0-p2", "Y text", who="bob")
    line_up(store, tmp_path / "new")
    store.undo(second.id, "bob", at=5.0)
    line_up(store, tmp_path / "new")
    with Index(tmp_path / "new", readonly=True) as ix:
        now = store.effective([ix.passage("U1-d0-p2")])["U1-d0-p2"]
    assert (now.text, now.who, now.original) == ("X text", None, "X text")
    store.undo(first.id, "ann", at=6.0)
    assert line_up(store, tmp_path / "new").changed == 0 and texts(tmp_path / "new")[2] == "X text"


def test_an_older_index_that_comes_back_keeps_its_own_corrections(store, home, tmp_path):
    first = fix(store, home, "U1-d0-p2", "B text")
    line_up(store, home)
    build(tmp_path / "new", A, B, "X text")
    fix(store, tmp_path / "new", "U1-d0-p2", "Y text")
    assert line_up(store, home).changed == 0 and texts(home)[2] == "B text"
    store.undo(first.id, "ann", at=6.0)                     # the later one is of another reading: not in the way
    line_up(store, home)
    line_up(store, tmp_path / "new")
    assert texts(home)[2] == "Far away in the debate." and texts(tmp_path / "new")[2] == "Y text"


def in_step(home):
    """Every stored vector is the one its text gives, and the keyword index agrees with the texts."""
    with Index(home) as ix:
        ix.conn.execute("INSERT INTO passages_fts(passages_fts, rank) VALUES ('integrity-check', 1)")
        mat, ids = next(ix.vectors())
        said = [p.text for p in ix.passages(ids)]
        return np.array_equal(np.asarray(mat), quantize(FakeEmbedder(8).documents(said)))


def test_a_stop_between_vector_and_text_then_undo_leaves_them_in_step(store, home, monkeypatch):
    from crecsearch import index as index_mod
    real = index_mod._atomic_save

    def save_then_stop(path, arr):
        real(path, arr)
        raise OSError("stopped")

    done = fix(store, home, "U1-d0-p2", "Entirely new words")
    with monkeypatch.context() as m:
        m.setattr(index_mod, "_atomic_save", save_then_stop)
        assert not line_up(store, home).done
    assert not in_step(home)
    store.undo(done.id, "ann", at=5.0)
    assert line_up(store, home).done and in_step(home)
    assert line_up(store, home).changed == 0


def test_random_histories_end_in_step(tmp_path, monkeypatch):
    import random
    from crecsearch import index as index_mod
    real = index_mod._atomic_save
    rng = random.Random(7)
    for run in range(25):
        homes = [tmp_path / f"{run}-a", tmp_path / f"{run}-b"]
        build(homes[0], A, B, "Far away in the debate.")
        build(homes[1], "Another reading of the page.", B, "Far away, in this debate.")
        store, saved = c.Store(tmp_path / f"{run}.db"), []
        first = [texts(h) for h in homes]
        for step in range(12):
            home = rng.choice(homes)
            if rng.random() < 0.6:
                pid = f"U1-d0-p{rng.randrange(3)}"
                with Index(home, readonly=True) as ix:
                    shown = store.effective([ix.passage(pid)])[pid].text.split(" ")
                shown[rng.randrange(len(shown))] = f"new{step}"
                saved.append(fix(store, home, pid, " ".join(shown)).id)
            elif saved:
                try:
                    store.undo(rng.choice(saved), "bob", at=1.0)
                except c.CannotUndo:
                    pass
            with monkeypatch.context() as m:
                if rng.random() < 0.3:
                    m.setattr(index_mod, "_atomic_save", lambda p, a: _stop(real, p, a))
                line_up(store, home)
        for home in homes:
            assert line_up(store, home).done and in_step(home)
        for number in reversed(saved):
            try:
                store.undo(number, "bob", at=2.0)
            except c.CannotUndo as exc:
                assert "already" in str(exc)
        for home, was in zip(homes, first):
            assert line_up(store, home).done and in_step(home) and texts(home) == was


def _stop(real, path, arr):
    real(path, arr)
    raise OSError("stopped")


def test_a_busy_index_is_noticed_before_the_model_is_asked(store, home):
    fix(store, home, "U1-d0-p2", "Far away.")
    with Index(home):
        assert not c.bring_in_line(store, home, lambda ix: pytest.fail("embedded for nothing")).done


def test_an_index_folder_that_goes_away_meanwhile_is_not_made_anew(store, home, tmp_path):
    fix(store, home, "U1-d0-p2", "Far away.")

    def gone(ix):
        home.rename(tmp_path / "elsewhere")
        return FakeEmbedder(8)

    out = c.bring_in_line(store, home, gone)
    assert (out.done, out.reason) == (False, c.NO_INDEX) and not home.exists()


def test_an_undo_while_another_pass_waits_is_not_written_over(store, home):
    done = fix(store, home, "U1-d0-p2", "Far away.")
    import threading
    with c._applying:
        waiting = threading.Thread(target=line_up, args=(store, home))
        waiting.start()
        waiting.join(0.2)
        store.undo(done.id, "bob", at=5.0)
    waiting.join()
    assert texts(home)[2] == "Far away in the debate."


def test_long_texts_are_compared_quickly():
    import time
    old = " ".join(f"w{i % 700}" for i in range(4000))
    start = time.monotonic()
    c.carry_edit(old + "\n\n" + SHARED, old.replace("w5 ", "z ") + "\n\n" + SHARED.replace("wo0l", "wool"), B, "next")
    assert time.monotonic() - start < 3
