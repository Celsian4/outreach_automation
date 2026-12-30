"""scripts/globe_index_colab.py and add_source_index.py: from OCR'd pages on "Drive" to a finished
index, and that index joined to a main one."""
from __future__ import annotations

import importlib.util
import json
import os
import subprocess
import sys
from pathlib import Path

import numpy as np
import pytest

from crecsearch import cli, colab
from crecsearch.index import Index
from crecsearch.progress import Progress
from crecsearch.testing.cli_env import Env
from crecsearch.testing.fakes import FakeEmbedder

pytest.importorskip("pypdfium2")
SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"


def _load(name):
    spec = importlib.util.spec_from_file_location(name, SCRIPTS / f"{name}.py")
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


gi = _load("globe_index_colab")
join = _load("add_source_index")

STEMS = ("congress-33-session-1-part-1", "congress-35-SenateSpecialSession2")
DEPS = cli.Deps(make_embedder=lambda cfg: FakeEmbedder(8))


@pytest.fixture(autouse=True)
def _no_log_file_after():
    yield
    cli._close_log()
    os.environ.pop(cli.LOG_ENV, None)


def _blank_pdf(path: Path, pages: int) -> None:
    import pypdfium2
    pdf = pypdfium2.PdfDocument.new()
    for _ in range(pages):
        pdf.new_page(100, 100)
    pdf.save(str(path))
    pdf.close()


@pytest.fixture
def drive(tmp_path):
    trial = tmp_path / "drive" / "globe-ocr-trial"
    (trial / "pdfs").mkdir(parents=True)
    for stem, day in zip(STEMS, ("May 21, 1854.", "June 15, 1858.")):
        d = trial / "out" / stem / "paddle"
        d.mkdir(parents=True)
        for n in range(1, 7):
            heads = (["LXXIX", "THE CONGRESSIONAL GLOBE."] if n < 1 else
                     [str(1300 + n), "THE CONGRESSIONAL GLOBE.", day] if n > 1 else [])
            text = f"Mr. SMITH. The tariff on wool item {stem[9:11]}{n} must be considered by the Senate. " * 30
            (d / f"p{n:04d}.json").write_text(json.dumps({"blocks": [
                *({"label": "header", "bbox": [0, 0, 1, 1], "text": h} for h in heads),
                {"label": "text", "bbox": [0, 0, 1, 1], "text": text}]}))
        _blank_pdf(trial / "pdfs" / f"{stem}.pdf", 6)
    return gi.Settings(trial=trial, save=tmp_path / "drive" / "globe-index", home=tmp_path / "local" / "idx")


def _chunk(s):
    return cli.main(["index", "--only", "embed", "--home", str(s.home)], DEPS)


def _go(s, gpu="L4", chunk=_chunk):
    return gi.main([], settings=s, gpu=lambda: gpu, install=lambda: None, chunk=chunk)


def _count(home, source="globe-paddle"):
    with Index(home, readonly=True) as ix:
        return (sum(ix.coverage().get(source, {}).values()),
                sum(len(i) for _, i in ix.vectors([source])))


def test_import_on_a_cpu_then_embed_on_another_machine(drive, tmp_path, capsys):
    assert _go(drive, gpu=None) == 0
    assert "no GPU" in capsys.readouterr().out
    assert sorted(p.name for p in drive.save.iterdir()) == [
        "CRECSearch.tar", "CRECSearch.tar.sha256", "SHA256SUMS", "mac-settings.txt", "pdfs.txt"]
    drive.home = tmp_path / "other" / "idx"  # a new runtime: nothing on its disk
    drive.home.parent.mkdir()
    (drive.trial / "out").rename(drive.trial / "gone")  # the import isn't done again
    assert _go(drive) == 0
    out = capsys.readouterr().out
    assert "Done:" in out and "from unnumbered ones" in out
    n, v = _count(drive.home)
    assert n == v > 0
    back = tmp_path / "mac"
    sums = colab.read_sums(drive.save / "CRECSearch-final.tar.sha256")
    colab.extract_verified(drive.save / "CRECSearch-final.tar", sums["CRECSearch-final.tar"], back)
    assert _count(back) == (n, v)
    with Index(back, readonly=True) as ix:
        assert ix.setting("model_revision") == gi.MODEL_REVISION and ix.setting("embed_batch") == "8"
        assert {r[0] for r in ix.conn.execute("SELECT DISTINCT chamber FROM passages")} >= {"unnumbered"}
    assert _go(drive) == 0
    assert "is finished" in capsys.readouterr().out


def test_a_missing_page_stops_before_anything_is_saved(drive, capsys):
    page = drive.trial / "out" / STEMS[0] / "paddle" / "p0003.json"
    text = page.read_text()
    page.unlink()
    with pytest.raises(SystemExit, match="Not everything could be imported"):
        _go(drive)
    assert "1 of 6 pages (3)" in capsys.readouterr().out
    assert not list(drive.save.iterdir())
    page.write_text(text)
    assert _go(drive) == 0 and _count(drive.home)[0] > 0


def test_stops_when_a_round_embeds_nothing(drive):
    with pytest.raises(SystemExit, match="Nothing was embedded"):
        _go(drive, chunk=lambda s: 0)


def test_join_adds_the_source_and_leaves_the_rest(drive, tmp_path, capsys):
    assert _go(drive) == 0
    env = Env(tmp_path)
    assert env("index", "--source", "FAKEA") == 0
    with pytest.raises(SystemExit, match="different settings: model_revision"):
        join.add(drive.home, env.home, "globe-paddle")
    with Index(env.home) as ix:
        ix.config.set("model_revision", gi.MODEL_REVISION)
        before, enabled = ix.coverage(), ix.config.sources_enabled
    out = join.add(drive.home, env.home, "globe-paddle", embedder=FakeEmbedder(8))
    n, v = _count(drive.home)
    assert out == {"units": 2, "passages": n, "skipped": 0} and _count(env.home) == (n, v)
    with Index(env.home, readonly=True) as main, Index(drive.home, readonly=True) as side:
        after = main.coverage()
        assert {k: after[k] for k in before} == before

        def by_id(ix):
            text = dict(ix.conn.execute("SELECT id, passage_id || text || citation FROM passages"))
            return {text[int(r)]: m[i].tobytes() for m, ids in ix.vectors(["globe-paddle"])
                    for i, r in enumerate(ids)}
        assert by_id(main) == by_id(side)
    assert indexed(env.home) == 2
    with Index(env.home) as ix:
        assert ix.config.sources_enabled == {**enabled, "globe-paddle": [1833, 1873]}
    again = join.add(drive.home, env.home, "globe-paddle")
    assert again == {"units": 0, "passages": 0, "skipped": 2} and _count(env.home) == (n, v)


def test_join_adds_a_second_batch_of_the_same_source(drive, tmp_path):
    """The PDFs found later are OCR'd and indexed by themselves, then join the ones already there."""
    assert _go(drive) == 0
    later = gi.Settings(trial=tmp_path / "drive" / "added", save=tmp_path / "drive" / "added" / "index",
                        home=tmp_path / "local" / "added")
    stem = "congress-33-session-1-part-2"
    (later.trial / "pdfs").mkdir(parents=True)
    (drive.trial / "pdfs" / f"{STEMS[0]}.pdf").rename(later.trial / "pdfs" / f"{stem}.pdf")
    (later.trial / "out").mkdir()
    (drive.trial / "out" / STEMS[0]).rename(later.trial / "out" / stem)
    assert _go(later) == 0
    main = tmp_path / "main"
    with Index(main) as ix:
        ix.config.set("model_revision", gi.MODEL_REVISION)
    first, second = _count(drive.home)[0], _count(later.home)[0]
    join.add(drive.home, main, "globe-paddle")
    assert join.add(later.home, main, "globe-paddle") == {"units": 1, "passages": second, "skipped": 0}
    assert _count(main) == (first + second, first + second)
    assert join.add(later.home, main, "globe-paddle") == {"units": 0, "passages": 0, "skipped": 1}


def test_pdfs_added_after_the_import_are_not_left_out_in_silence(drive):
    assert _go(drive) == 0
    _blank_pdf(drive.trial / "pdfs" / "congress-37-session-2-part-2.pdf", 2)
    with pytest.raises(SystemExit, match="congress-37-session-2-part-2"):
        _go(drive)


def test_the_check_names_unreadable_pdfs_before_any_ocr(drive, capsys):
    assert gi.main(["--check"], settings=drive) == 0
    assert "2 PDFs, 12 pages" in capsys.readouterr().out and not drive.save.exists()
    (drive.trial / "pdfs" / "globe part two.pdf").write_bytes((drive.trial / "pdfs" / f"{STEMS[0]}.pdf").read_bytes())
    (drive.trial / "pdfs" / "congress-37-session-3-part-2.pdf").write_text("<html>Just a moment...</html>")
    with pytest.raises(SystemExit) as e:
        gi.main(["--check"], settings=drive)
    assert "globe part two.pdf" in str(e.value) and "congress-37-session-3-part-2.pdf" in str(e.value)
    assert STEMS[0] not in str(e.value)


def test_the_check_covers_the_list_of_scans_beside_a_pdf(drive, capsys):
    beside = drive.trial / "pdfs" / f"{STEMS[0]}.sources.json"
    beside.write_text(json.dumps({"pages": ["https://archive.org/details/x/page/n1"] * 5}))
    with pytest.raises(SystemExit, match="names 5 pages; the PDF has 6"):
        gi.main(["--check"], settings=drive)
    beside.write_text(json.dumps({"pages": [f"https://archive.org/details/x/page/n{i}" for i in range(6)]}))
    assert gi.main(["--check"], settings=drive) == 0
    assert _go(drive) == 0
    with Index(drive.home, readonly=True) as ix:
        links = {r[0] for r in ix.conn.execute("SELECT pdf_url FROM passages WHERE citation LIKE '%33d Cong.%'")}
    assert links and all(x.startswith("https://archive.org/details/x/page/n") for x in links)


LAUNCH = """#!/bin/sh
echo "$(basename "$1") $*" | sed "s#{code}/##g" >> {log}
case "$*" in
  *--left*) cat {left};;
  *globe_index_colab.py*) [ ! -e {fail} ];;
esac
"""


@pytest.mark.skipif(sys.platform == "win32", reason="needs bash")
@pytest.mark.parametrize("left, ocr_ok, allow, steps", [
    ("5", True, "", ["--check", "--left", "run 2", "stop-server", "index"]),
    ("0", True, "", ["--check", "--left", "index"]),
    ("5", False, "", ["--check", "--left", "run 2", "stop-server"]),
    ("5", False, "1", ["--check", "--left", "run 2", "stop-server", "index"]),
])
def test_one_command_reads_the_pages_then_indexes_them(tmp_path, left, ocr_ok, allow, steps):
    code, log = tmp_path / "code", tmp_path / "log"
    scripts = code / "crecsearch" / "scripts"
    scripts.mkdir(parents=True)
    (tmp_path / "left").write_text(left)
    (scripts / "colab_globe_ocr.sh").write_text(
        f'echo "ocr $* $PDFS $OUT $ENVS" >> {log}\n[ "$1" != run ] || exit {0 if ocr_ok else 1}\n')
    fake = tmp_path / "bin"
    fake.mkdir()
    text = (LAUNCH.replace("{code}", str(scripts)).replace("{log}", str(log)).replace("{left}", str(tmp_path / "left"))
            .replace("{fail}", str(tmp_path / "fail")))
    for name, body in (("python", text), ("curl", "#!/bin/sh\n"), ("nvidia-smi", "#!/bin/sh\necho L4\n"),
                       ("tar", "#!/bin/sh\ncat > /dev/null\n"), ("rm", "#!/bin/sh\n"), ("mv", "#!/bin/sh\n")):
        (fake / name).write_text(body)
        (fake / name).chmod(0o755)
    r = subprocess.run(["bash", str(SCRIPTS / "colab_globe_index.sh"), "foreground"], stdin=subprocess.DEVNULL,
                       capture_output=True, text=True, timeout=60,
                       env={**os.environ, "PATH": f"{fake}{os.pathsep}{os.environ['PATH']}", "OCR": "1",
                            "CODE": str(code), "TRIAL": str(tmp_path / "added"), "ALLOW_MISSING": allow})
    seen = []
    for line in log.read_text().splitlines():
        if "pip install" in line:
            continue
        seen.append("--check" if "--check" in line else "--left" if "--left" in line else
                    "run 2" if line.startswith("ocr run 2") else "stop-server" if "ocr stop-server" in line else
                    "index" if "globe_index_colab.py" in line else line)
    assert seen == steps, r.stdout + r.stderr
    assert r.returncode == (0 if steps[-1] == "index" else 1)
    if "run 2" in steps:
        assert f"ocr run 2 {tmp_path}/added/pdfs {tmp_path}/added/out " in log.read_text()


def test_the_notebook_runs_the_script_with_its_settings(tmp_path, monkeypatch):
    """Its cells, with a stand-in for Colab: what is run, and with which settings."""
    nb = json.loads((SCRIPTS.parent / "notebooks" / "globe_ocr_index_colab.ipynb").read_text())
    cells = ["".join(c["source"]) for c in nb["cells"] if c["cell_type"] == "code"]
    ran = []

    class Shell:
        def system(self, line):
            ran.append((line, dict(os.environ)))
    drive_mod = type(sys)("google.colab.drive")
    drive_mod.mount = lambda path: None
    drive_mod.flush_and_unmount = lambda: ran.append(("flush", {}))
    colab_mod = type(sys)("google.colab")
    colab_mod.drive = drive_mod
    monkeypatch.setitem(sys.modules, "google.colab", colab_mod)
    for name in ("OCR", "TRIAL", "SAVE", "COPIES", "ALLOW_MISSING", "BRANCH", "PDFS"):
        monkeypatch.setenv(name, "")
    ns = {"get_ipython": lambda: Shell()}
    for i, cell in enumerate(cells):
        cell = cell.replace("/content/drive/MyDrive", str(tmp_path)).replace("/content/", f"{tmp_path}/")
        if i == len(cells) - 1:  # the finished index
            done = tmp_path / "globe-added" / "index"
            done.mkdir(parents=True)
            for name in ("CRECSearch-final.tar", "CRECSearch-final.tar.sha256"):
                (done / name).write_text("x")
        exec(compile(cell, f"cell {i}", "exec"), ns)
    lines = [line for line, _ in ran if line.startswith(("bash", "curl"))]
    assert lines[0].startswith("curl") and "colab_globe_index.sh" in lines[0]
    assert [x.split(".sh ")[1] for x in lines if x.startswith("bash")] == ["check", "foreground"]
    env = ran[-2][1]
    assert env["OCR"] == "1" and env["TRIAL"] == f"{tmp_path}/globe-added" and env["COPIES"] == "2"
    assert env["BRANCH"] == "main" and env["ALLOW_MISSING"] == "0"
    assert (tmp_path / "globe-added" / "pdfs").is_dir() and ran[-1][0] == "flush"


def indexed(home):
    with Progress(home / "progress.db") as p:
        return sum(p.stage_of("globe-paddle", s)[0] == "indexed" for s in STEMS)


def test_join_refuses_vectors_this_computer_would_not_make(drive, tmp_path):
    class Other(FakeEmbedder):
        def documents(self, texts):
            return np.roll(super().documents(texts), 1, axis=1)
    assert _go(drive) == 0
    main = tmp_path / "main"
    with Index(main) as ix:
        ix.config.set("model_revision", gi.MODEL_REVISION)
    with pytest.raises(SystemExit, match="nothing was changed"):
        join.add(drive.home, main, "globe-paddle", embedder=Other(8))
    assert _count(main) == (0, 0)
    (main / "MOVED").write_text("away")
    with pytest.raises(SystemExit, match="away"):
        join.add(drive.home, main, "globe-paddle")


def test_the_launcher_parses_and_names_real_files():
    sh = SCRIPTS / "colab_globe_index.sh"
    assert subprocess.run(["bash", "-n", str(sh)]).returncode == 0
    assert "tmux new-session" in sh.read_text() and "globe_index_colab.py" in sh.read_text()


redate = _load("redate_globe")


def test_redate_corrects_dates_without_touching_text_or_vectors(drive, capsys):
    assert _go(drive) == 0
    db = drive.home / "record.db"
    import sqlite3

    def rows():
        c = sqlite3.connect(db)
        try:
            return (c.execute("SELECT debate_id, date FROM debates ORDER BY 1").fetchall(),
                    c.execute("SELECT passage_id, text, citation FROM passages ORDER BY 1").fetchall())
        finally:
            c.close()
    good, vectors = rows(), {p: p.read_bytes() for p in (drive.home / "vectors").rglob("*.npy")}
    c = sqlite3.connect(db)
    c.execute("UPDATE debates SET date='1854-07-07' WHERE unit_id=?", (STEMS[0],))
    c.execute("UPDATE passages SET citation=replace(citation, '1854', '1853')")
    c.commit()
    c.close()
    bad = rows()
    r = redate.redate(drive.home, "globe-paddle", dry_run=True, processes=2)
    assert r["redated"] > 0 and r["citations"] > 0 and not r["unmatched"] and rows() == bad
    assert redate.main([str(drive.home), "globe-paddle", "--processes", "2"]) == 0
    assert rows() == good
    assert vectors == {p: p.read_bytes() for p in (drive.home / "vectors").rglob("*.npy")}
    c = sqlite3.connect(db)
    c.execute("UPDATE passages SET text='other' WHERE id=1")
    c.commit()
    c.close()
    assert redate.main([str(drive.home), "globe-paddle", "--processes", "2"]) == 1
    assert "left as it was" in capsys.readouterr().out


def test_redate_files_passages_under_the_corrected_year(drive, capsys):
    assert _go(drive) == 0
    with Index(drive.home) as ix:
        good, vectors = ix.coverage(), sum(len(i) for _, i in ix.vectors())
        assert ix.misfiled("globe-paddle") == 0
        ix.conn.execute("UPDATE debates SET date='1849-01-05' WHERE unit_id=?", (STEMS[0],))
        assert ix.refile_years("globe-paddle") > 0 and ix.coverage() != good
    assert redate.main([str(drive.home), "globe-paddle", "--processes", "2"]) == 0
    with Index(drive.home, readonly=True) as ix:
        assert ix.coverage() == good and sum(len(i) for _, i in ix.vectors()) == vectors
    assert "filed under another year" in capsys.readouterr().out
