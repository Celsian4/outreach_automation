from __future__ import annotations

import os
import sqlite3
import subprocess
import sys
import time
from datetime import date
from pathlib import Path

import pytest

from crecsearch import cli
from crecsearch.index import Index
from crecsearch.progress import Progress
from crecsearch.sources import DEFAULT_REGISTRY
from crecsearch.testing import corpus
from crecsearch.testing.cli_env import Env





@pytest.fixture
def env(tmp_path):
    return Env(tmp_path)


@pytest.fixture(autouse=True)
def _no_log_file_after():
    # `index` logs to a file and stops crecsearch's logs reaching the root (and caplog)
    yield
    cli._close_log()
    os.environ.pop(cli.LOG_ENV, None)


def passages(home) -> int:
    with Index(home, readonly=True) as ix:
        return sum(sum(v.values()) for v in ix.coverage().values())


def test_pause_file_created(env):
    assert env("pause") == 0
    assert (env.home / "PAUSE").is_file()


def test_status_prints_counts_per_decade(env, capsys):
    env.home.mkdir()
    p = Progress(env.home / "progress.db")
    p.add_listed("FAKEA", date(2019, 1, 1), date(2019, 12, 31), [("g1", "p1", 2019), ("g2", "p1", 2019)])
    p.add_listed("FAKEA", date(2021, 1, 1), date(2021, 12, 31), [("g3", "p2", 2021)])
    p.mark_downloaded("FAKEA", "g1")
    p.mark_failure("FAKEA", "g3", "boom")
    p.close()
    assert env("status") == 0
    out = capsys.readouterr().out
    assert "FAKEA 2020s" in out and "FAKEA 2010s" in out
    line = [x for x in out.splitlines() if x.startswith("FAKEA 2010s")][0]
    assert "listed 1" in line and "downloaded 1" in line and "indexed 0" in line
    assert "boom" in out and "passages/s" in out


def test_status_without_progress(env, capsys):
    assert env("status") == 0
    assert "Nothing indexed yet" in capsys.readouterr().out


def test_index_runs_and_reports_done(env, capsys):
    assert env("index", "--source", "FAKEA") == 0
    assert passages(env.home) > 0
    assert not (env.home / "RUNNING").exists()
    assert env.embedders == 1


def test_index_incomplete_exits_3_with_reasons(tmp_path, capsys):
    bad = corpus.granules(corpus.packages("FAKEA", 2020)[0])[0]
    e = Env(tmp_path, transport=corpus.transport(missing_summaries=(bad,)))
    assert e("index", "--source", "FAKEA") == 3
    assert "failed" in capsys.readouterr().out


def test_index_unknown_source_lists_available(env, capsys):
    assert env("index", "--source", "NOPE") == 2
    assert "FAKEA, FAKEB" in capsys.readouterr().err


def test_index_refuses_second_run(env, capsys):
    env.home.mkdir()
    (env.home / "RUNNING").write_text(str(os.getppid()))
    assert env("index", "--source", "FAKEA") == 1
    assert "already running" in capsys.readouterr().err


def test_index_ignores_stale_running_file(env):
    env.home.mkdir()
    (env.home / "RUNNING").write_text("999999999")
    assert env("index", "--source", "FAKEA", "--to", "2019") == 0


def test_missing_api_key_message(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr("crecsearch.govinfo.KEY_FILE", tmp_path / "nokey")
    e = Env(tmp_path, key=None, env={})
    assert e("index", "--source", "FAKEA") == 1
    err = capsys.readouterr().err
    assert err.strip() == "Set GOVINFO_API_KEY to your api.data.gov key."
    assert "Traceback" not in err
    assert e.embedders == 0


def test_sources_list_add_remove_validate_names(env, capsys):
    assert env("sources", "add", "NOPE") == 2
    err = capsys.readouterr().err
    assert "FAKEA, FAKEB" in err
    assert env("sources", "remove", "NOPE") == 2
    assert env("sources", "add", "FAKEA", "--from", "2020", "--to", "2021") == 0
    capsys.readouterr()
    assert env("sources") == 0
    out = capsys.readouterr().out
    assert "FAKEA" in out and "2020-2021" in out and "FAKEB" in out and "not enabled" in out


def test_sources_list_shows_each_real_sources_years(env, capsys):
    env.deps.registry = DEFAULT_REGISTRY
    assert env("sources") == 0
    out = capsys.readouterr().out.splitlines()
    assert "CREC: enabled 1994-present" in out
    assert "CRECB-digital: enabled 2000-present" in out
    assert "CRECB-scanned: enabled 1873-1999" in out  # registered since Task 5
    # a range stored by an older version, wider than the source: shown as the source's years
    assert env("sources", "add", "CRECB-digital", "--from", "1873") == 0
    assert "CRECB-digital enabled for 2000-present." in capsys.readouterr().out
    assert env("sources") == 0
    assert "CRECB-digital: enabled 2000-present" in capsys.readouterr().out.splitlines()
    assert env("sources", "add", "CREC", "--from", "2010", "--to", "2012") == 0
    assert "CREC enabled for 2010-2012." in capsys.readouterr().out


def test_sources_add_outside_the_sources_years_says_so(env, capsys):
    env.deps.registry = DEFAULT_REGISTRY
    assert env("sources", "add", "CRECB-digital", "--from", "1900", "--to", "1950") == 0
    out = capsys.readouterr().out
    assert "CRECB-digital enabled for no years (it covers 2000-present)." in out


def test_sources_remove_needs_confirmation(env, capsys):
    assert env("index", "--source", "FAKEA") == 0
    before = passages(env.home)
    env.answers = ["n"]
    assert env("sources", "remove", "FAKEA") == 0
    assert env.prompts == [f"Remove {before} passages from FAKEA? [y/N] "]
    assert passages(env.home) == before
    env.answers = ["y"]
    assert env("sources", "remove", "FAKEA") == 0
    assert passages(env.home) == 0
    assert "FAKEA" not in cli.indexer._read_config(env.home).sources_enabled


def test_sources_remove_yes_and_year_range(env):
    assert env("index", "--source", "FAKEA") == 0
    assert env("sources", "add", "FAKEA", "--from", "2019") == 0
    before = passages(env.home)
    assert env("sources", "remove", "FAKEA", "--from", "2019", "--to", "2019", "--yes") == 0
    with Index(env.home, readonly=True) as ix:
        assert 2019 not in ix.coverage()["FAKEA"] and 2020 in ix.coverage()["FAKEA"]
    assert cli.indexer._read_config(env.home).sources_enabled["FAKEA"] == [2020, None]
    assert passages(env.home) < before
    assert env("sources", "remove", "FAKEA", "--from", "2021", "--to", "2021", "--yes") == 1  # middle


def test_config_lists_and_sets(env, capsys):
    assert env("config", "set", "batch_seconds", "30") == 0
    assert "restart" not in capsys.readouterr().out
    assert env("config") == 0
    out = capsys.readouterr().out
    assert "batch_seconds" in out and "30" in out and "passage_words" in out
    assert env("config", "set", "batch_seconds", "x") == 1
    assert env("config", "set", "nope", "1") == 1


def test_config_set_rebuild_warning(env, capsys):
    assert env("config", "set", "passage_words", "250") == 0
    assert ('This changes how the index is built; run "crecsearch index --rebuild" to apply it.'
            in capsys.readouterr().out)


def test_sync_excludes_raw_and_refuses_while_running(env, capsys):
    env.home.mkdir()
    (env.home / "record.db").write_bytes(b"")
    (env.home / "RUNNING").write_text(str(os.getppid()))
    assert env("sync", "carter@host:/opt/data/record") == 1
    assert env.commands == [] and "in progress" in capsys.readouterr().err
    (env.home / "RUNNING").unlink()
    assert env("sync", "carter@host:/opt/data/record") == 0
    files, dbs, ssh = env.commands
    for rsync in (files, dbs):
        assert rsync[:6] == ["rsync", "-a", "--no-owner", "--no-group", "--chmod=D2775,F664",
                             "--partial"]
        for ex in ("raw/", ".writer.lock", "PAUSE", "RUNNING"):
            assert f"--exclude={ex}" in rsync
        assert rsync[-2] == str(env.home) + "/"
    assert files[-1] == dbs[-1]
    dest = files[-1]
    assert dest.startswith("carter@host:/opt/data/record/incoming-") and dest.endswith("/")
    incoming = dest.split(":", 1)[1].rstrip("/")
    assert ssh[:3] == ["ssh", "--", "carter@host"]
    assert ssh[3:] == ["sudo /usr/local/bin/crecsearch-swap-in --incoming " + incoming
                       + " --current /opt/data/record/current"]


def test_sync_hard_links_unchanged_files_and_copies_the_databases(env):
    # I3: unchanged files (vector shards) are hard-linked from the server's current index;
    # the SQLite files, which the nightly update changes in place, are always copied
    env.home.mkdir()
    (env.home / "record.db").write_bytes(b"")
    assert env("sync", "carter@host:/opt/data/record") == 0
    files, dbs, _ = env.commands
    assert "--link-dest=/opt/data/record/current" in files
    assert "--exclude=/*.db" in files and "--exclude=/*.db-*" in files
    assert not any(a.startswith("--link-dest") for a in dbs)
    assert dbs[-5:-2] == ["--include=/*.db", "--include=/*.db-*", "--exclude=*"]


def test_sync_checks_server_space_before_copying(env, capsys):
    env.home.mkdir()
    (env.home / "record.db").write_bytes(b"x" * 1000)
    (env.home / "vectors").mkdir()
    (env.home / "vectors" / "a.npy").write_bytes(b"x" * 5000)
    assert env("sync", "carter@host:/opt/data/record") == 0
    df, dry = env.captured
    assert df == ["ssh", "--", "carter@host", "df -Pk /opt/data/record"]
    assert dry[0] == "rsync" and "--dry-run" in dry and "--stats" in dry
    assert "--link-dest=/opt/data/record/current" in dry
    assert cli._sync_bytes(env.home, env.deps, dry) == (1000 + 1234, True)
    env.stats = "nothing parseable"  # no stats: every file counted as copied
    assert cli._sync_bytes(env.home, env.deps, dry) == (6000, False)


def test_sync_refuses_when_the_server_disk_is_short(env, capsys):
    env.home.mkdir()
    (env.home / "record.db").write_bytes(b"x" * 3_000_000)
    env.free_kb = 1024  # 1 MiB free; the margin alone is 1 GiB
    assert env("sync", "carter@host:/opt/data/record") == 1
    err = capsys.readouterr().err
    assert "free" in err and "needs about" in err and "/opt/data/record" in err
    assert env.commands == []  # nothing copied, nothing swapped
    assert not (env.home / "RUNNING").exists()


def test_sync_refuses_when_the_free_space_cannot_be_read(env, capsys):
    env.home.mkdir()
    (env.home / "record.db").write_bytes(b"")
    env.free_kb = None
    assert env("sync", "carter@host:/opt/data/record") == 1
    assert "free space" in capsys.readouterr().err and env.commands == []


def test_sync_remote_command_is_configurable(env):
    env.home.mkdir()
    (env.home / "record.db").write_bytes(b"")
    assert env("sync", "carter@host:/opt/data/record", "--remote-command",
               "python -m crecsearch swap-in") == 0
    ssh = env.commands[2]
    assert ssh[:3] == ["ssh", "--", "carter@host"]
    assert ssh[3].startswith("python -m crecsearch swap-in --incoming /opt/data/record/incoming-")
    assert ssh[3].endswith(" --current /opt/data/record/current")


def test_sync_stops_when_rsync_fails(env, capsys):
    env.home.mkdir()
    (env.home / "record.db").write_bytes(b"")
    env.deps.run = lambda argv: env.commands.append(argv) or 23
    assert env("sync", "h:/d") == 1
    assert len(env.commands) == 1 and "rsync failed" in capsys.readouterr().err


def test_sync_needs_host_and_index(env, capsys):
    assert env("sync", "/just/a/path") == 2
    assert env("sync", "h:/d") == 1  # no index in home
    assert "No Record index" in capsys.readouterr().err


def test_swap_in_command(tmp_path, env, capsys):
    new, cur = tmp_path / "incoming-1", tmp_path / "current"
    for d, marker in ((new, "new"), (cur, "old")):
        with Index(d) as ix:
            pass
        (d / "marker").write_text(marker)
    assert env("swap-in", "--incoming", str(new), "--current", str(cur), home=False) == 0
    assert (cur / "marker").read_text() == "new" and not new.exists()
    assert len(list(tmp_path.glob("current.old-*"))) == 1  # kept for the nightly remove_old
    assert env("swap-in", "--incoming", str(new), "--current", str(cur), home=False) == 1
    # --drop-old (the server's swap wrapper): the previous index goes right after the swap
    with Index(new) as ix:
        pass
    assert env("swap-in", "--incoming", str(new), "--current", str(cur), "--drop-old",
               home=False) == 0
    assert list(tmp_path.glob("current.old-*")) == [] and (cur / "record.db").is_file()


def test_update_indexes_recent_years_without_keeping_raw(tmp_path, capsys):
    e = Env(tmp_path)
    assert e("index", "--source", "FAKEA", "--source", "FAKEB") == 0
    old = e.home.parent / "home.old-1"
    old.mkdir()
    (old / "x").write_text("x")
    e.transport = corpus.transport()
    e.deps.make_client = lambda k, share: corpus.client(e.transport)
    e.answers.clear()
    assert e("sources", "add", "FAKEA") == 0 and e("sources", "add", "FAKEB") == 0
    assert e("update") == 0
    lists = {c[0].split("/published/")[1] for c in e.transport.calls if "/published/" in c[0]}
    assert lists == {"2020-01-01/2020-12-31", "2021-01-01/2021-12-31"}  # both re-listed, 2019 not
    with Index(e.home, readonly=True) as ix:
        assert ix.setting("keep_raw") == "0"
    assert not old.exists()  # remove_old swept the aged-out folder


def test_update_without_index_says_so(env, capsys):
    assert env("update") == 1
    assert "No Record index" in capsys.readouterr().err


def test_rebuild_uses_kept_raw_and_swaps_in(env, capsys):
    assert env("index", "--source", "FAKEA", "--source", "FAKEB") == 0
    assert env("sources", "add", "FAKEA") == 0 and env("sources", "add", "FAKEB") == 0
    before = passages(env.home)
    assert env("config", "set", "passage_words", "250") == 0
    env.transport = corpus.transport()
    env.deps.make_client = lambda k, share: corpus.client(env.transport)
    assert env("index", "--rebuild") == 0
    assert not [c for c in env.transport.calls if "/content/" in c[0] or "/summary" in c[0]]
    with Index(env.home, readonly=True) as ix:
        assert ix.setting("passage_words") == "250"
        assert sum(sum(v.values()) for v in ix.coverage().values()) > 0
    assert (env.home / "raw").is_dir() and not (env.home / "raw").is_symlink()
    assert len(list(env.home.parent.glob("home.old-*"))) == 1
    assert not list(env.home.parent.glob("home.rebuild-*"))
    db = sqlite3.connect(env.home / "progress.db")
    assert db.execute("SELECT count(*) FROM units WHERE stage='indexed'").fetchone()[0] == len(
        corpus.all_units())


def test_rebuild_without_raw_files(env, capsys):
    assert env("config", "set", "keep_raw", "0") == 0
    assert env("index", "--source", "FAKEA") == 0
    assert env("index", "--rebuild") == 1
    assert "raw" in capsys.readouterr().err
    assert not list(env.home.parent.glob("home.rebuild-*"))


def test_rebuild_rejects_other_options(env):
    assert env("index", "--rebuild", "--source", "FAKEA") == 2


def test_rebuild_rejects_retry_failed(env):
    assert env("index", "--rebuild", "--retry-failed") == 2


def test_index_retry_failed_reparses_failed_units_from_raw(env, capsys):
    import dataclasses
    bad = tuple(g for s, p, g, y in corpus.all_units() if s == "FAKEA" and y == 2021)
    good = env.deps
    env.deps = dataclasses.replace(good, registry=corpus.registry(split_broken={"FAKEA": bad}))
    assert env("index", "--source", "FAKEA") == 3
    env.deps = good
    env.transport = corpus.transport()
    env.deps.make_client = lambda k, share: corpus.client(env.transport)
    assert env("index", "--source", "FAKEA", "--retry-failed") == 0
    assert not [c for c in env.transport.calls if "/content/" in c[0] or "/summary" in c[0]]
    db = sqlite3.connect(env.home / "progress.db")
    assert db.execute("SELECT count(*) FROM units WHERE stage != 'indexed'").fetchone()[0] == 0
    assert f"{len(bad)} failed unit(s) to parse again from their raw files" in capsys.readouterr().out


def test_index_reexecs_under_caffeinate_on_mac(tmp_path):
    e = Env(tmp_path, platform="darwin")
    assert e("index", "--source", "FAKEA") == 0
    argv, env_ = e.execs[0]
    assert argv[:2] == ["caffeinate", "-i"] and argv[-2:] == ["--home", str(e.home)]
    assert "-m" in argv and "crecsearch" in argv and env_["CRECSEARCH_CAFFEINATED"] == "1"
    e2 = Env(tmp_path, platform="darwin", env={"GOVINFO_API_KEY": "k", "CRECSEARCH_CAFFEINATED": "1"})
    assert e2("index", "--source", "FAKEA", "--to", "2019") == 0
    assert e2.execs == []
    e3 = Env(tmp_path / "x", platform="linux")
    assert e3("index", "--source", "FAKEA", "--to", "2019") == 0 and e3.execs == []


def test_other_commands_work_without_sentence_transformers():
    code = ("import sys, tempfile\nfrom crecsearch import cli\n"
            "d = tempfile.mkdtemp()\n"
            "assert cli.main(['status', '--home', d]) == 0\n"
            "assert cli.main(['config', '--home', d]) == 0\n"
            "assert cli.main(['pause', '--home', d]) == 0\n"
            "assert 'sentence_transformers' not in sys.modules and 'torch' not in sys.modules\n")
    r = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True,
                       cwd=Path(__file__).resolve().parents[2])
    assert r.returncode == 0, r.stderr


def test_usage_errors_exit_2(env):
    assert env("nonsense") == 2
    assert env() == 2


def test_sync_holds_running_for_the_whole_copy(env, capsys):
    env.home.mkdir()
    (env.home / "record.db").write_bytes(b"")
    seen = []

    def run(argv):
        seen.append((argv[0], (env.home / "RUNNING").read_text()))
        return 0
    env.deps.run = run
    assert env("sync", "h:/d") == 0
    assert [a for a, _ in seen] == ["rsync", "rsync", "ssh"]
    assert all(pid == str(os.getpid()) for _, pid in seen)  # RUNNING held through rsync and ssh
    assert not (env.home / "RUNNING").exists()


def test_sync_resumes_the_same_incoming_folder(env, capsys):
    env.home.mkdir()
    (env.home / "record.db").write_bytes(b"")
    codes = iter([23, 0, 0, 0, 0, 0, 0])
    env.deps.run = lambda argv: env.commands.append(argv) or next(codes)
    assert env("sync", "h:/d") == 1
    assert (env.home / ".sync-incoming").is_file()
    assert env("sync", "h:/d") == 0
    first, second = env.commands[0], env.commands[1]
    assert first[-1] == second[-1]
    assert "--exclude=.sync-incoming" in first
    assert not (env.home / ".sync-incoming").exists()
    time.sleep(1.1)
    assert env("sync", "h:/d") == 0
    assert env.commands[4][-1] != first[-1]


def test_sources_remove_then_add_then_index_brings_passages_back(env):
    assert env("index", "--source", "FAKEA") == 0
    before = passages(env.home)
    assert env("sources", "remove", "FAKEA", "--yes") == 0
    assert passages(env.home) == 0
    assert env("sources", "add", "FAKEA") == 0
    assert env("index", "--source", "FAKEA") == 0
    assert passages(env.home) == before


def test_sources_remove_year_range_resets_only_those_units(env):
    assert env("index", "--source", "FAKEA") == 0
    before = passages(env.home)
    assert env("sources", "add", "FAKEA", "--from", "2019") == 0
    assert env("sources", "remove", "FAKEA", "--from", "2019", "--to", "2019", "--yes") == 0
    db = sqlite3.connect(env.home / "progress.db")
    assert db.execute("SELECT count(*) FROM units WHERE source='FAKEA' AND year=2019").fetchone()[0] == 0
    assert db.execute("SELECT count(*) FROM units WHERE source='FAKEA' AND year=2020").fetchone()[0] > 0
    db.close()
    assert env("sources", "add", "FAKEA", "--from", "2019") == 0
    assert env("index", "--source", "FAKEA") == 0
    assert passages(env.home) == before


def test_rebuild_refused_while_running_leaves_no_folder(env, capsys):
    assert env("index", "--source", "FAKEA") == 0
    (env.home / "RUNNING").write_text(str(os.getppid()))
    assert env("index", "--rebuild") == 1
    assert "already running" in capsys.readouterr().err
    assert not list(env.home.parent.glob("home.rebuild-*"))


def test_rebuild_folder_keeps_raw(env):
    assert env("index", "--source", "FAKEA") == 0
    assert env("config", "set", "keep_raw", "0") == 0
    new = env.home.parent / "home.rebuild-1"
    cli._prepare_rebuild(env.home, new)
    assert cli._config(new).get("keep_raw") == "1"


def test_govinfo_error_is_one_line(env, capsys):
    def boom(*a, **k):
        raise cli.govinfo.GovInfoError("down")
    env.deps.make_client = boom
    assert env("index", "--source", "FAKEA") == 1
    assert "Traceback" not in capsys.readouterr().err


def test_missing_model_is_reported_plainly(tmp_path, capsys):
    from crecsearch.embed import ModelNotInstalled
    e = Env(tmp_path)

    def no_model(cfg):
        raise ModelNotInstalled(cfg.get("model"))

    e.deps.make_embedder = no_model
    assert e("index", "--source", "FAKEA") == 1
    err = capsys.readouterr().err
    assert err.startswith("Search model not installed") and "Traceback" not in err


def test_sources_remove_refuses_while_an_index_run_is_in_progress(env, capsys):
    # M2: a concurrent run (e.g. `index --only download`) would keep fetching the removed source
    assert env("index", "--source", "FAKEA") == 0
    before = passages(env.home)
    (env.home / "RUNNING").write_text(str(os.getppid()))
    assert env("sources", "remove", "FAKEA", "--yes") == 1
    assert "already running" in capsys.readouterr().err
    assert passages(env.home) == before
    (env.home / "RUNNING").unlink()
    assert env("sources", "remove", "FAKEA", "--yes") == 0
    assert not (env.home / "RUNNING").exists()


def test_sync_marker_is_reused_only_for_the_same_host(env):
    # M15 (ledger Task 8): a copy left on one server is never resumed on another
    env.home.mkdir()
    (env.home / "record.db").write_bytes(b"")
    marker = env.home / ".sync-incoming"
    marker.write_text("a@one:/d/incoming-1")
    env.deps.run = lambda argv: env.commands.append(argv) or 23
    assert env("sync", "a@two:/d") == 1
    assert env.commands[-1][-1] != "a@two:/d/incoming-1/"
    assert marker.read_text().startswith("a@two:/d/incoming-")
    marker.write_text("a@one:/d/incoming-1")
    assert env("sync", "a@one:/d") == 1
    assert env.commands[-1][-1] == "a@one:/d/incoming-1/"


def test_status_shows_downloads_at_once_ceiling_and_rate(env, capsys):
    env.home.mkdir()
    p = Progress(env.home / "progress.db")
    p.set_downloads({"workers": 3, "ceiling": 3.5, "mbps": 0.62, "adaptive": True})
    p.close()
    assert env("status") == 0
    line = [x for x in capsys.readouterr().out.splitlines() if x.startswith("Downloads:")][0]
    assert "3 at once" in line and "adaptive" in line and "ceiling 3.5" in line and "0.62 MB/s" in line


def test_status_downloads_fixed_without_ceiling(env, capsys):
    env.home.mkdir()
    p = Progress(env.home / "progress.db")
    p.set_downloads({"workers": 4, "ceiling": None, "mbps": None, "adaptive": False})
    p.close()
    assert env("status") == 0
    line = [x for x in capsys.readouterr().out.splitlines() if x.startswith("Downloads:")][0]
    assert "4 at once" in line and "fixed" in line and "ceiling" not in line


def test_config_set_download_max_clears_the_slow_down_ceiling(env, capsys):
    env.home.mkdir()
    p = Progress(env.home / "progress.db")
    p.set_download_ceiling(3.5)
    p.close()
    assert env("config", "set", "batch_seconds", "30") == 0
    p = Progress(env.home / "progress.db")
    assert p.download_ceiling() == 3.5  # other settings leave it
    p.close()
    capsys.readouterr()
    assert env("config", "set", "download_max", "8") == 0
    assert "ceiling" in capsys.readouterr().out
    p = Progress(env.home / "progress.db")
    assert p.download_ceiling() is None
    p.close()


# ---- warnings to a log file, a clean console (index --log / --progress) -----------------------
def test_index_writes_warnings_to_a_log_file_not_the_console(env, capsys):
    import logging
    assert env("index", "--source", "FAKEA") == 0
    logging.getLogger("crecsearch.sources.test").warning("PDF page 3's header reads 887")
    log = env.home / "index-warnings.log"
    assert log.is_file() and "PDF page 3's header reads 887" in log.read_text()
    err = capsys.readouterr().err
    assert "887" not in err
    cli._close_log()


def test_index_log_option_names_the_file(env, tmp_path, capsys):
    import logging
    target = tmp_path / "elsewhere.log"
    assert env("index", "--source", "FAKEA", "--log", str(target)) == 0
    logging.getLogger("crecsearch.x").warning("noted")
    assert "noted" in target.read_text()
    assert os.environ.get("CRECSEARCH_LOG") == str(target)  # (worker processes log there too)
    cli._close_log()


def test_progress_bar_replaces_status_lines(env, capsys):
    pytest.importorskip("tqdm")
    assert env("index", "--source", "FAKEA", "--progress", "bar") == 0
    out, err = capsys.readouterr()
    assert "units indexed, " not in out  # no status lines on stdout
    assert "units" in err and "passages/s" in err  # the bar, on stderr
    assert "Done." in out
    cli._close_log()


def test_progress_lines_keeps_status_lines(env, capsys):
    assert env("index", "--source", "FAKEA", "--progress", "lines") == 0
    assert "units indexed, " in capsys.readouterr().out
    cli._close_log()


# ---- search ----------------------------------------------------------------------------------
def test_search_prints_ranked_debates_with_citations(env, capsys):
    assert env("index", "--source", "FAKEA") == 0
    capsys.readouterr()
    assert env("search", "tariff on wheat", "-n", "3") == 0
    out = capsys.readouterr().out
    assert "debates for 'tariff on wheat'" in out and "\n1. " in out and "\n4. " not in out
    assert "Cong. Rec." in out and "PDF: " in out


def test_search_can_score_neighbors_together(env, capsys, monkeypatch):
    from crecsearch import search as search_mod
    asked = []
    real = search_mod.search
    monkeypatch.setattr(search_mod, "search", lambda *a, settings, **kw: asked.append(settings) or real(*a, settings=settings, **kw))
    assert env("index", "--source", "FAKEA") == 0
    assert env("search", "tariff on wheat") == 0
    assert env("search", "tariff on wheat", "--neighbors", "3", "--neighbors-weight", "40") == 0
    assert [(s.run_length, s.run_weight_pct) for s in asked] == [(1, 50), (3, 40)]


def test_search_filters_years_and_chamber(env, capsys):
    assert env("index", "--source", "FAKEA") == 0
    capsys.readouterr()
    assert env("search", "tariff", "--from", "1800", "--to", "1801") == 0
    assert "No debates found" in capsys.readouterr().out
    assert env("search", "tariff", "--chamber", "nowhere") == 2


def test_search_without_an_index_says_so(env, capsys):
    assert env("search", "tariff") == 1
    assert "No index" in capsys.readouterr().err


def test_search_links_are_clickable_only_in_a_terminal(env, capsys, monkeypatch):
    assert env("index", "--source", "FAKEA") == 0
    capsys.readouterr()
    assert env("search", "tariff", "-n", "1") == 0
    plain = capsys.readouterr().out
    assert "\x1b]8;;" not in plain and "PDF: https://" in plain
    monkeypatch.setattr(cli, "_links", lambda: True)
    assert env("search", "tariff", "-n", "1") == 0
    out = capsys.readouterr().out
    # the citation opens the PDF (OSC 8), and the plain URL stays for terminals without it
    assert "\x1b]8;;https://" in out and "\x1b]8;;\x1b\\" in out and "PDF: https://" in out


# ---- search: Record and Statutes in separate lists; private laws hidden ----------------------
def _as_statutes(env, hidden=("senate",)):
    src = env.deps.registry.get("FAKEB")
    src.group = "Statutes at Large"
    src.chambers = ("senate", "public-law")
    src.hidden_chambers = hidden  # FAKEB's units are all "senate": hidden stands in for private laws
    return src


def test_search_shows_each_group_as_its_own_list(env, capsys):
    _as_statutes(env, hidden=())
    assert env("index", "--source", "FAKEA") == 0 and env("index", "--source", "FAKEB") == 0
    capsys.readouterr()
    assert env("search", "tariff", "-n", "2") == 0
    out = capsys.readouterr().out
    assert "Congressional Record:" in out and "Statutes at Large:" in out
    rec, stat = out.split("Statutes at Large:")
    assert "FAKEA" in rec or "\n1. " in rec
    assert "\n1. " in stat and "\n3. " not in stat


def test_search_one_source_shows_one_list(env, capsys):
    _as_statutes(env, hidden=())
    assert env("index", "--source", "FAKEA") == 0 and env("index", "--source", "FAKEB") == 0
    capsys.readouterr()
    assert env("search", "tariff", "--source", "FAKEB") == 0
    out = capsys.readouterr().out
    assert "Statutes at Large" not in out and "Congressional Record" not in out and "\n1. " in out


def test_search_hides_private_laws_unless_asked(env, capsys):
    _as_statutes(env)
    assert env("index", "--source", "FAKEA") == 0 and env("index", "--source", "FAKEB") == 0
    capsys.readouterr()
    assert env("search", "tariff", "--source", "FAKEB") == 0
    assert "No debates found" in capsys.readouterr().out
    assert env("search", "tariff", "--source", "FAKEB", "--private") == 0
    assert "\n1. " in capsys.readouterr().out


def test_no_index_pages_leaves_the_globe_pdfs_front_matter_out(env, capsys):
    src = env.deps.registry.get("FAKEB")
    src.imported = True
    assert env("index", "--source", "FAKEB") == 0
    db = sqlite3.connect(env.home / "record.db")

    def chamber(name: str) -> None:  # as the indexer writes it: a passage's chamber is its debate's
        db.execute("UPDATE debates SET chamber=?", (name,))
        db.execute("UPDATE passages SET chamber=?", (name,))
        db.commit()

    chamber("index")
    capsys.readouterr()
    assert env("search", "tariff") == 0
    assert "\n1. " in capsys.readouterr().out
    assert env("search", "tariff", "--no-index-pages") == 0
    assert "No debates found" in capsys.readouterr().out
    chamber("unknown")
    db.close()
    assert env("search", "tariff", "--no-index-pages") == 0
    assert "\n1. " in capsys.readouterr().out


def test_search_chamber_applies_to_its_own_group(env, capsys):
    _as_statutes(env, hidden=())
    assert env("index", "--source", "FAKEA") == 0 and env("index", "--source", "FAKEB") == 0
    capsys.readouterr()
    # a statute kind leaves the Record out; a Record chamber leaves the Statutes out
    assert env("search", "tariff", "--chamber", "public-law") == 0
    assert "No debates found" in capsys.readouterr().out
    assert env("search", "tariff", "--chamber", "house") == 0
    assert "No debates found" in capsys.readouterr().out
    assert env("search", "tariff", "--chamber", "private-law") == 0  # a known kind, accepted


def test_key_free_sources_index_without_an_api_key(tmp_path, capsys, monkeypatch):
    monkeypatch.setattr("crecsearch.govinfo.KEY_FILE", tmp_path / "nokey")
    e = Env(tmp_path, key=None, env={})
    monkeypatch.setattr(e.deps.registry.get("FAKEA"), "needs_key", False, raising=False)
    assert e("index", "--source", "FAKEA", "--to", "2019") == 0
    assert "GOVINFO_API_KEY" not in capsys.readouterr().err
    # a source that needs the key still asks for it
    assert e("index", "--source", "FAKEB") == 1


# ---- search session: the model loaded once, many queries ---------------------------------------
def _indexed(env, capsys, *sources):
    for s in sources or ("FAKEA",):
        assert env("index", "--source", s) == 0
    capsys.readouterr()
    env.embedders = 0


def test_search_without_a_query_loads_the_model_once_for_many_queries(env, capsys):
    _indexed(env, capsys)
    env.lines = ["tariff on wheat -n 2", "", "tariff"]
    assert env("search") == 0
    out = capsys.readouterr().out
    assert env.embedders == 1
    assert "debates for 'tariff on wheat'" in out and "debates for 'tariff'" in out
    assert "Model loaded" in out and "quit" in out  # how to leave, said once at the start
    assert env.prompts.count("search> ") == 4  # three lines, then end of input (Ctrl-D)


def test_search_session_line_options_apply_to_that_query_only(env, capsys):
    _indexed(env, capsys)
    env.lines = ["tariff --from 1800 --to 1801", "tariff -n 1"]
    assert env("search") == 0
    out = capsys.readouterr().out
    first, second = out.split("No debates found for 'tariff'")
    assert "Model loaded" in first and "1 debates for 'tariff'" in second


def test_search_session_start_options_are_the_defaults(env, capsys):
    _indexed(env, capsys)
    env.lines = ["tariff", "tariff --from 1900 --to 2100"]
    assert env("search", "--from", "1800", "--to", "1801") == 0
    out = capsys.readouterr().out
    # the session's --from/--to hold for every line, unless a line gives its own
    assert out.count("No debates found for 'tariff'") == 1
    assert "debates for 'tariff' (" in out.replace("No debates found for 'tariff' (", "")


def test_search_session_bad_line_is_reported_and_the_session_goes_on(env, capsys):
    _indexed(env, capsys)
    env.lines = ["tariff --chamber nowhere", "--from 1900", "tariff -n 1"]
    assert env("search") == 0
    out, err = capsys.readouterr()
    assert "invalid choice" in err and "Type what to search for" in err
    assert "1 debates for 'tariff'" in out


def test_search_session_quit_and_help(env, capsys):
    _indexed(env, capsys)
    env.lines = ["help", "quit", "tariff"]
    assert env("search") == 0
    out = capsys.readouterr().out
    assert "--from YEAR" in out and "debates for" not in out


def test_search_session_ctrl_c_stops_a_query_or_ends_at_the_prompt(env, capsys, monkeypatch):
    _indexed(env, capsys)
    real = cli._print_search
    calls = []

    def interrupted_once(*a, **k):
        calls.append(1)
        if len(calls) == 1:
            raise KeyboardInterrupt
        return real(*a, **k)

    monkeypatch.setattr(cli, "_print_search", interrupted_once)
    env.lines = ["tariff", "tariff -n 1", KeyboardInterrupt(), "tariff"]
    assert env("search") == 0
    out, err = capsys.readouterr()
    assert "Stopped that search." in err and out.count("1 debates for 'tariff'") == 1
    assert len(calls) == 2  # Ctrl-C at the prompt ended the session


def test_search_session_sees_sources_indexed_while_it_runs(env, capsys):
    _as_statutes(env, hidden=())
    _indexed(env, capsys)

    def index_fakeb():
        assert env("index", "--source", "FAKEB") == 0
        return "tariff -n 2"

    env.lines = ["tariff -n 2", index_fakeb]
    assert env("search") == 0
    out = capsys.readouterr().out
    before, after = out.split("Done.", 1)  # the index run between the two searches
    assert "debates for 'tariff'" in before and "Statutes at Large:" not in before
    assert "Statutes at Large:" in after


def test_search_session_without_an_index_does_not_load_the_model(env, capsys):
    assert env("search") == 1
    assert "No index" in capsys.readouterr().err and env.embedders == 0


def test_search_session_keeps_the_quotes_around_a_phrase(env, capsys):
    """The quotes make the phrase required, so they must reach the search."""
    _indexed(env, capsys)
    env.lines = ['"no such phrase" tariff', 'Lincoln\'s "tariff" -n 1', '"tariff" --chamber "senate" --from "1800"']
    assert env("search") == 0
    out, err = capsys.readouterr()
    assert "No debates found for '\"no such phrase\" tariff'" in out
    assert "1 debates for 'Lincoln\\'s \"tariff\"'" in out or '1 debates for \'Lincoln\\\'s "tariff"\'' in out
    assert err == ""  # an option's value may be quoted, as before
