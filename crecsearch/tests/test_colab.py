"""Colab embedding: the helper module, the notebook, and the Mac pack/unpack scripts."""
from __future__ import annotations

import json
import os
import re
import signal
import sqlite3
import subprocess
import tarfile
from pathlib import Path

import numpy as np
import pytest

from crecsearch import cli, colab
from crecsearch.config import Config
from crecsearch.index import Index
from crecsearch.testing.fakes import FakeEmbedder
from crecsearch.testing.cli_env import Env

HERE = Path(__file__).resolve().parents[1]  # the crecsearch folder
NOTEBOOK = HERE / "notebooks" / "crecsearch_colab_embed.ipynb"
PACK = HERE / "scripts" / "pack_for_colab.sh"
UNPACK = HERE / "scripts" / "unpack_from_colab.sh"


def parse(argv):
    return cli.build_parser().parse_args(argv)


# ---- notebook ----------------------------------------------------------------------------------
def _notebook():
    return json.loads(NOTEBOOK.read_text())


def _code(nb) -> str:
    return "\n".join("".join(c["source"]) for c in nb["cells"] if c["cell_type"] == "code")


def test_notebook_is_valid_nbformat_4():
    nb = _notebook()
    assert nb["nbformat"] == 4 and isinstance(nb["nbformat_minor"], int)
    assert isinstance(nb["metadata"], dict) and nb["metadata"]["kernelspec"]["name"] == "python3"
    ids = set()
    for cell in nb["cells"]:
        assert cell["cell_type"] in ("markdown", "code")
        assert isinstance(cell["source"], list) and all(isinstance(s, str) for s in cell["source"])
        assert isinstance(cell["metadata"], dict)
        assert cell["id"] not in ids
        ids.add(cell["id"])
        if cell["cell_type"] == "code":
            assert cell["outputs"] == [] and cell["execution_count"] is None
            compile("".join(cell["source"]), cell["id"], "exec")  # valid Python
    kinds = [c["cell_type"] for c in nb["cells"]]
    assert kinds[0] == "markdown" and kinds.count("markdown") >= 8  # every step is explained
    nbformat = pytest.importorskip("nbformat")
    nbformat.validate(nbformat.reads(NOTEBOOK.read_text(), as_version=4))


def test_every_crecsearch_command_in_the_notebook_parses():
    code = _code(_notebook())
    # every command is built by colab.cli_args / colab.chunk_command (none spelled out by hand)
    assert code.count('"-m", "crecsearch"') == 1  # the cs() helper
    calls = re.findall(r'colab\.cli_args\("([a-z-]+)", HOME(?:, ([^)]*))?\)', code)
    assert {c for c, _ in calls} == {"status", "config", "config-set"}
    for command, extra in calls:
        args = ["embed_batch", "128"] if command == "config-set" else []
        argv = colab.cli_args(command, Path("/content/CRECSearch"), *args)
        parsed = parse(argv)
        assert parsed.command == command.split("-")[0]
        assert parsed.home == "/content/CRECSearch"
    assert "colab.chunk_command(sys.executable, HOME" in code
    argv = colab.chunk_command("python3", Path("/content/CRECSearch"), 1800)
    assert argv[:3] == ["timeout", "-s", "INT"] and "--preserve-status" in argv
    tail = argv[argv.index("crecsearch") + 1:]
    parsed = parse(tail)
    assert parsed.command == "index" and parsed.only == "embed" and parsed.home == "/content/CRECSearch"
    assert parse(colab.cli_args("pause", Path("/h"))).command == "pause"


def test_notebook_names_the_drive_folder_once_at_the_top():
    nb = _notebook()
    first_code = next(c for c in nb["cells"] if c["cell_type"] == "code")
    assert "DRIVE_FOLDER =" in "".join(first_code["source"])
    assert _code(nb).count("DRIVE_FOLDER =") == 1
    assert '"-c", constraints' in _code(nb)


@pytest.mark.parametrize("gpu, batch", [("NVIDIA A100-SXM4-40GB", "128"), ("NVIDIA L4", "64"),
                                        ("Tesla T4", "32"), ("Some GPU", "32")])
def test_gpu_settings_are_valid_config_values(gpu, batch):
    s = colab.gpu_settings(gpu)
    assert s["embed_batch"] == batch and s["embed_dtype"] == "auto"
    cfg = Config(sqlite3.connect(":memory:"))
    for name, value in s.items():
        cfg.set(name, value)  # raises when out of range
        assert name not in cli.REBUILD_SETTINGS


def test_search_requirements_keep_colabs_torch():
    install, held = colab.search_requirements(HERE / "pyproject.toml")
    names = {re.split(r"[=<>\[]", r)[0].lower() for r in install}
    assert "sentence-transformers" in names and "transformers" in names and "pypdf" in names
    assert not names & {"torch", "torchvision", "pillow", "numpy", "templatemerge"}
    pins = colab.pinned(install + held)
    assert pins["sentence-transformers"] == "6.3.0" and "torchvision" in pins


# ---- status ------------------------------------------------------------------------------------
def test_parse_status_reads_the_real_status_output(tmp_path, capsys):
    env = Env(tmp_path)
    assert env("index", "--source", "FAKEA", "--only", "download") == 0
    capsys.readouterr()
    assert env("status") == 0
    s = colab.parse_status(capsys.readouterr().out)
    assert s.index == str(env.home) and not s.running and not s.moved
    assert s.listed == 0 and s.downloaded > 0 and s.indexed == 0
    assert env("index", "--source", "FAKEA", "--only", "embed") == 0
    capsys.readouterr()
    env("status")
    s2 = colab.parse_status(capsys.readouterr().out)
    assert s2.downloaded == 0 and s2.indexed == s.downloaded and s2.passages > 0


def test_parse_status_nothing_yet():
    assert colab.parse_status("Nothing indexed yet (no progress in /x).").nothing


# ---- cli: embed without a key, SIGINT pauses, MOVED ---------------------------------------------
def test_embed_only_needs_no_govinfo_key(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr("crecsearch.govinfo.KEY_FILE", tmp_path / "nokey")
    env = Env(tmp_path)
    assert env("index", "--source", "FAKEA", "--only", "download") == 0
    keyless = Env(tmp_path, key=None, env={})
    keyless.deps.make_client = lambda *a: pytest.fail("embedding alone made a govinfo client")
    assert keyless("index", "--source", "FAKEA", "--only", "embed") == 0
    assert "Done." in capsys.readouterr().out
    assert keyless("index", "--source", "FAKEA") == 1  # downloading still needs it
    assert "GOVINFO_API_KEY" in capsys.readouterr().err


def test_sigint_pauses_an_embed_run_cleanly_and_it_resumes(tmp_path, capsys):
    """What the notebook's `timeout -s INT` relies on: one SIGINT finishes the group in hand,
    saves, prints "Paused." and exits 0; the next run carries on to the end."""
    env = Env(tmp_path)
    assert env("index", "--source", "FAKEA", "--only", "download") == 0
    env("config", "set", "batch_passages", "1")

    class Interrupting(FakeEmbedder):
        def documents(self, texts):
            if not self.calls:
                signal.raise_signal(signal.SIGINT)
            return super().documents(texts)

    env.deps.make_embedder = lambda cfg: Interrupting(8)
    capsys.readouterr()
    assert env("index", "--source", "FAKEA", "--only", "embed") == 0
    out = capsys.readouterr().out
    assert "Paused." in out
    with Index(env.home, readonly=True) as ix:
        first = sum(sum(v.values()) for v in ix.coverage().values())
    assert first > 0  # the group in hand was saved
    env.deps.make_embedder = lambda cfg: FakeEmbedder(8)
    assert env("index", "--source", "FAKEA", "--only", "embed") == 0
    assert "Done." in capsys.readouterr().out
    env("status")
    assert colab.parse_status(capsys.readouterr().out).downloaded == 0


def test_moved_index_refuses_runs_and_status_says_so(tmp_path, capsys):
    env = Env(tmp_path)
    assert env("index", "--source", "FAKEA", "--to", "2019") == 0
    (env.home / cli.MOVED_NAME).write_text("packed for Colab on 2026-12-17 10:00 to /drive")
    capsys.readouterr()
    for argv in (["index", "--source", "FAKEA"], ["index", "--only", "embed"],
                 ["update"], ["sources", "remove", "FAKEA", "--yes"],
                 ["sync", "u@h:/srv/record"]):
        assert env(*argv) == 1, argv
        err = capsys.readouterr().err
        assert "packed to be worked on elsewhere" in err and "unpack_from_colab.sh" in err
    assert env("status") == 0
    out = capsys.readouterr().out
    assert "Moved: packed for Colab on 2026-12-17" in out
    assert colab.parse_status(out).moved
    (env.home / cli.MOVED_NAME).unlink()
    assert env("index", "--source", "FAKEA", "--to", "2019") == 0


# ---- parity ------------------------------------------------------------------------------------
@pytest.fixture
def built(tmp_path):
    env = Env(tmp_path)
    assert env("index", "--source", "FAKEA") == 0
    return env.home


def test_parity_passes_with_the_same_embedder(built):
    with Index(built, readonly=True) as ix:
        samples = colab.sample_stored(ix, 20, seed=1)
        assert len(samples) == 20 and len({s.rowid for s in samples}) == 20
        texts = dict(ix.conn.execute("SELECT id, text FROM passages"))
    assert all(texts[s.rowid] == s.text for s in samples)
    result = colab.parity(FakeEmbedder(8), samples)
    assert result.ok and result.min > 0.999 and result.n == 20


def test_parity_fails_with_a_different_embedder(built):
    class Other(FakeEmbedder):
        def documents(self, texts):
            v = super().documents(texts)
            return np.roll(v, 1, axis=1)  # a different model in all but name

    with Index(built, readonly=True) as ix:
        samples = colab.sample_stored(ix, 50)
    result = colab.parity(Other(8), samples)
    assert not result.ok and result.min < colab.PARITY_MIN
    assert len(result.worst) == 5 and result.worst[0][1] == pytest.approx(result.min)


def test_parity_shape_mismatch_and_nothing_stored(built, tmp_path):
    with Index(built, readonly=True) as ix:
        samples = colab.sample_stored(ix, 5)
        assert colab.sample_stored(ix, 5, sources=["FAKEB"]) == []
    with pytest.raises(ValueError, match="dims"):
        colab.parity(FakeEmbedder(16), samples)
    assert not colab.parity(FakeEmbedder(8), []).ok


def test_parity_tolerates_quantisation_noise():
    rng = np.random.default_rng(0)
    v = rng.standard_normal((200, 256)).astype(np.float32)
    v /= np.linalg.norm(v, axis=1, keepdims=True)
    noisy = v + rng.normal(0, 0.002, v.shape).astype(np.float32)  # fp16-scale differences
    noisy /= np.linalg.norm(noisy, axis=1, keepdims=True)
    cos = colab.cosines(colab.quantize(v), colab.quantize(noisy))
    assert cos.min() >= colab.PARITY_MIN and cos.mean() >= colab.PARITY_MEAN


# ---- tars, checkpoints, restore --------------------------------------------------------------------
def _home(path: Path) -> Path:
    (path / "raw" / "SRC" / "pkg").mkdir(parents=True)
    (path / "raw" / "SRC" / "pkg" / "g1.htm.gz").write_bytes(b"raw text")
    (path / "vectors" / "SRC").mkdir(parents=True)
    (path / "vectors" / "SRC" / "1900.npy").write_bytes(b"v0")
    (path / "record.db").write_text("db0")
    (path / "progress.db").write_text("p0")
    for name in colab.RUN_FILES:
        (path / name).write_text("x")
    return path


def _names(tar: Path) -> set[str]:
    with tarfile.open(tar) as t:
        return {m.name for m in t.getmembers()}


def test_write_tar_is_atomic_and_leaves_out_run_files(tmp_path):
    home = _home(tmp_path / "home")
    full = tmp_path / "out" / "full.tar"
    full.parent.mkdir()
    digest = colab.write_tar(home, full, raw=True)
    assert digest == colab.sha256_file(full)
    assert colab.read_sums(full.with_name("full.tar.sha256")) == {"full.tar": digest}
    names = _names(full)
    assert "./raw/SRC/pkg/g1.htm.gz" in names and "./record.db" in names
    assert not any(n.lstrip("./") in colab.RUN_FILES for n in names)
    state = tmp_path / "out" / "state.tar"
    colab.write_tar(home, state, raw=False)
    assert not any(n.startswith("./raw") for n in _names(state)) and "./vectors/SRC/1900.npy" in _names(state)
    assert not list(full.parent.glob("*.tmp"))
    with pytest.raises(RuntimeError):
        colab.write_tar(tmp_path / "missing", tmp_path / "out" / "x.tar", raw=True)
    assert not (tmp_path / "out" / "x.tar").exists() and not (tmp_path / "out" / "x.tar.tmp").exists()


def _drive(tmp_path) -> tuple[Path, Path]:
    home = _home(tmp_path / "mac")
    drive = tmp_path / "drive"
    drive.mkdir()
    digest = colab.write_tar(home, drive / colab.HOME_TAR, raw=True)
    colab.write_sums(drive / colab.MANIFEST, {colab.HOME_TAR: digest})
    return home, drive


def test_restore_without_checkpoints_is_the_macs_copy(tmp_path):
    _, drive = _drive(tmp_path)
    got = tmp_path / "colab"
    assert "Mac" in colab.restore(drive, got, log=lambda *a: None)
    assert (got / "record.db").read_text() == "db0"
    assert (got / "raw" / "SRC" / "pkg" / "g1.htm.gz").read_bytes() == b"raw text"
    assert not (got / "RUNNING").exists() and not (got / "MOVED").exists()
    with pytest.raises(FileExistsError):
        colab.restore(drive, got)


def test_checkpoints_keep_two_and_restore_prefers_the_newest_good_one(tmp_path):
    _, drive = _drive(tmp_path)
    work = tmp_path / "colab"
    colab.restore(drive, work, log=lambda *a: None)
    for i in (1, 2, 3):
        (work / "record.db").write_text(f"db{i}")
        (work / "vectors" / "SRC" / f"19{i:02d}.npy").write_text("new")
        colab.save_checkpoint(work, drive)
    cps = colab.checkpoints(drive)
    assert [p.name for p in cps] == ["CRECSearch-state-0003.tar", "CRECSearch-state-0002.tar"]
    again = tmp_path / "colab2"
    assert "0003" in colab.restore(drive, again, log=lambda *a: None)
    assert (again / "record.db").read_text() == "db3"
    assert (again / "vectors" / "SRC" / "1903.npy").exists()
    assert (again / "raw" / "SRC" / "pkg" / "g1.htm.gz").exists()
    # the newest one damaged (an upload cut short): the one before is used, the bad one set aside
    cps[0].write_bytes(cps[0].read_bytes()[:-512])
    third = tmp_path / "colab3"
    assert "0002" in colab.restore(drive, third, log=lambda *a: None)
    assert (third / "record.db").read_text() == "db2"
    assert not (third / "vectors" / "SRC" / "1903.npy").exists()  # nothing of the newer state
    assert (drive / "CRECSearch-state-0003.tar.damaged").exists()
    assert not list(tmp_path.glob("*.partial")) and not list(tmp_path.glob("*.checkpoint"))


def test_restore_refuses_a_damaged_original(tmp_path):
    _, drive = _drive(tmp_path)
    colab.write_sums(drive / colab.MANIFEST, {colab.HOME_TAR: "0" * 64})
    with pytest.raises(ValueError, match="SHA-256"):
        colab.restore(drive, tmp_path / "colab", log=lambda *a: None)
    assert not (tmp_path / "colab").exists()


def test_read_settings_takes_only_known_safe_lines(tmp_path):
    p = tmp_path / "s.txt"
    p.write_text("embed_batch=8\nembed_clear_every=100\nembed_dtype=auto\nmodel=x\nembed_batch2=1\n"
                 "embed_dtype=$(rm -rf /)\n")
    assert colab.read_settings(p) == {"embed_batch": "8", "embed_clear_every": "100", "embed_dtype": "auto"}


# ---- shell scripts -------------------------------------------------------------------------------
@pytest.mark.parametrize("script", [PACK, UNPACK])
def test_scripts_pass_bash_n(script):
    assert subprocess.run(["bash", "-n", str(script)]).returncode == 0
    assert os.access(script, os.X_OK)


def _status(home: Path, *, running=False, listed=0, downloaded=5) -> str:
    run = "running (pid 4242)" if running else "not running"
    return (f"Index: {home}\nRun: {run}\n"
            f"CRECB-scanned 1930s: listed {listed}, downloaded {downloaded}, indexed 7, failed 1\n"
            f"CREC 2020s: listed 0, downloaded 0, indexed 30, failed 0\n"
            "Passages saved: 1234; 0.0 passages/s over the last 10 minutes\n"
            "Units to go: 5; estimated finish in unknown\n")


@pytest.fixture
def fake_cs(tmp_path):
    """A stand-in for crecsearch: `status` prints $FAKE_STATUS's file, `config` the settings,
    every call is logged."""
    log = tmp_path / "cs.log"
    status = tmp_path / "status.txt"
    fake = tmp_path / "fake-crecsearch"
    fake.write_text(f"""#!/usr/bin/env bash
echo "$*" >> {log}
case "$1" in
  status) cat {status} ;;
  config) if [ "$2" = set ]; then echo "$3 = $4"; else
            printf 'embed_dtype = auto\\nembed_batch = 8\\nembed_clear_every = 100\\nkeep_raw = 1\\n'; fi ;;
  *) exit 9 ;;
esac
""")
    fake.chmod(0o755)
    home = tmp_path / "CRECSearch"
    _home(home)
    for name in colab.RUN_FILES:
        (home / name).unlink()
    env = {**os.environ, "CRECSEARCH": str(fake), "HOME": str(tmp_path)}
    return home, status, log, env


def _run(script, *args, env):
    return subprocess.run(["bash", str(script), *map(str, args)], env=env, capture_output=True,
                          text=True)


def test_pack_refuses_a_running_build(tmp_path, fake_cs):
    home, status, log, env = fake_cs
    status.write_text(_status(home, running=True))
    r = _run(PACK, "--home", home, tmp_path / "dest", env=env)
    assert r.returncode == 1 and "An index run is going" in r.stderr and "pause" in r.stderr
    assert not (home / "MOVED").exists() and not (tmp_path / "dest").exists()


def test_pack_needs_force_while_downloads_remain(tmp_path, fake_cs):
    home, status, log, env = fake_cs
    status.write_text(_status(home, listed=3))
    r = _run(PACK, "--home", home, tmp_path / "dest", env=env)
    assert r.returncode == 1 and "not downloaded yet" in r.stderr and "--force" in r.stderr
    assert not (home / "MOVED").exists()


def test_pack_refuses_a_rebuild_folder(tmp_path, fake_cs):
    home, status, log, env = fake_cs
    status.write_text(_status(Path(str(home) + ".rebuild-1")))
    r = _run(PACK, "--home", home, tmp_path / "dest", env=env)
    assert r.returncode == 1 and "rebuild" in r.stderr


def test_pack_then_unpack_round_trip(tmp_path, fake_cs):
    home, status, log, env = fake_cs
    status.write_text(_status(home))
    (home / "PAUSE").write_text("")
    dest = tmp_path / "drive"
    r = _run(PACK, "--home", home, dest, env=env)
    assert r.returncode == 0, r.stderr
    assert "Next:" in r.stdout and "CRECSearch.tar" in r.stdout
    assert (home / "MOVED").read_text().startswith("packed for Colab on")
    sums = colab.read_sums(dest / "SHA256SUMS")
    assert set(sums) == {"crecsearch-code.tar.gz", "CRECSearch.tar"}
    for name, digest in sums.items():
        assert colab.sha256_file(dest / name) == digest
    names = _names(dest / "CRECSearch.tar")
    assert "./raw/SRC/pkg/g1.htm.gz" in names and "./record.db" in names
    assert not any(Path(n).name in colab.RUN_FILES for n in names)
    code = _names(dest / "crecsearch-code.tar.gz")
    assert "crecsearch/src/crecsearch/cli.py" in code and "crecsearch/pyproject.toml" in code  # (HEAD)
    assert not any(n.startswith(".venv") or Path(n).name in (".env", "govinfo_key") for n in code)
    assert colab.read_settings(dest / "mac-settings.txt") == {
        "embed_batch": "8", "embed_clear_every": "100", "embed_dtype": "auto"}

    # Colab: restore, embed (simulated), send the final copy back
    work = tmp_path / "content" / "CRECSearch"
    work.parent.mkdir()
    colab.restore(dest, work, log=lambda *a: None)
    (work / "record.db").write_text("embedded on colab")
    colab.write_tar(work, dest / colab.FINAL_TAR, raw=True)

    log.write_text("")
    status.write_text(_status(home, downloaded=0))
    r = _run(UNPACK, "--home", home, dest, env=env)
    assert r.returncode == 0, r.stderr
    assert (home / "record.db").read_text() == "embedded on colab"
    assert (home / "raw" / "SRC" / "pkg" / "g1.htm.gz").exists()
    assert not (home / "MOVED").exists()
    backups = list(tmp_path.glob("CRECSearch.before-colab-*"))
    assert len(backups) == 1 and (backups[0] / "record.db").read_text() == "db0"
    assert (backups[0] / "MOVED").exists()  # the backup stays locked
    calls = log.read_text().splitlines()
    assert f"config set embed_batch 8 --home {home}" in calls
    assert f"config set embed_clear_every 100 --home {home}" in calls
    assert calls[-1] == f"status --home {home}"
    assert "delete it" in r.stdout
    # every crecsearch command the scripts run exists in the real parser
    for line in calls:
        parse(line.split())


def test_unpack_refuses_a_bad_checksum_and_changes_nothing(tmp_path, fake_cs):
    home, status, log, env = fake_cs
    status.write_text(_status(home))
    dest = tmp_path / "drive"
    dest.mkdir()
    colab.write_tar(home, dest / colab.FINAL_TAR, raw=True)
    with open(dest / colab.FINAL_TAR, "ab") as fh:
        fh.write(b"junk")
    r = _run(UNPACK, "--home", home, dest, env=env)
    assert r.returncode == 1 and "does not match" in r.stderr
    assert not list(tmp_path.glob("CRECSearch.before-colab-*")) and (home / "record.db").read_text() == "db0"


def test_unpack_refuses_a_running_build(tmp_path, fake_cs):
    home, status, log, env = fake_cs
    status.write_text(_status(home, running=True))
    dest = tmp_path / "drive"
    dest.mkdir()
    colab.write_tar(home, dest / colab.FINAL_TAR, raw=True)
    r = _run(UNPACK, "--home", home, dest, env=env)
    assert r.returncode == 1 and "An index run is going" in r.stderr
    assert not list(tmp_path.glob("CRECSearch.before-colab-*"))


def test_notebook_also_runs_as_a_script_from_the_colab_cli():
    # `colab drivemount` mounts Drive first; then the notebook, converted to a script and run
    # in `colab console`, must neither mount again nor fail to flush from a plain process
    code = _code(_notebook())
    assert 'if not os.path.ismount("/content/drive"):' in code
    assert "drive.flush_and_unmount()" in code
    flush = code.index("drive.flush_and_unmount()")
    assert "try:" in code[flush - 40:flush] and "os.sync()" in code[flush:flush + 200]


def test_gpu_settings_prepare_units_in_processes_by_cpu_count():
    assert colab.gpu_settings("NVIDIA L4", cpus=8)["prepare_processes"] == "6"
    assert colab.gpu_settings("NVIDIA A100", cpus=12)["prepare_processes"] == "8"   # at most 8
    assert colab.gpu_settings("NVIDIA L4", cpus=2)["prepare_processes"] == "1"
    assert "prepare_processes" in colab.GPU_SETTINGS  # the Mac's value goes back with the others


def test_chunk_command_shows_a_progress_bar_when_asked():
    argv = colab.chunk_command("python3", Path("/content/CRECSearch"), 1800, progress="bar")
    assert parse(argv[argv.index("crecsearch") + 1:]).progress == "bar"
    argv = colab.chunk_command("python3", Path("/content/CRECSearch"), 1800)
    assert parse(argv[argv.index("crecsearch") + 1:]).progress == "lines"


def test_notebook_uses_the_bar_only_as_a_script():
    code = _code(_notebook())
    assert "get_ipython()" in code and "progress=PROGRESS" in code
    assert 'stderr=None if PROGRESS == "bar" else subprocess.STDOUT' in code


def test_mac_settings_carry_prepare_processes():
    assert "prepare_processes" in PACK.read_text().split("for name in ", 1)[1].split(";", 1)[0]
    assert "|prepare_processes" in UNPACK.read_text()


def test_notebook_converts_to_a_py_script():
    # `jupyter nbconvert --to script` names the file by language_info.file_extension (.txt without)
    info = _notebook()["metadata"]["language_info"]
    assert info["name"] == "python" and info["file_extension"] == ".py"


@pytest.mark.parametrize("gpu, batch, tokens", [("NVIDIA L4", "64", "16384"),
                                                ("NVIDIA A100-SXM4-40GB", "128", "49152"),
                                                ("Tesla T4", "32", "8192")])
def test_gpu_settings_batch_by_a_token_budget(gpu, batch, tokens):
    s = colab.gpu_settings(gpu, cpus=8)
    assert s["embed_batch"] == batch and s["embed_tokens"] == tokens
    assert "embed_tokens" in colab.GPU_SETTINGS
    assert "embed_tokens" in PACK.read_text() and "|embed_tokens" in UNPACK.read_text()
