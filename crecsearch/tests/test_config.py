from __future__ import annotations

import json
import sqlite3

import pytest

from crecsearch.sources import DIGITAL_BOUND_FROM, SCANNED_FROM, get
from crecsearch.config import DEFAULTS, REBUILD_SETTINGS, Config


@pytest.fixture
def cfg():
    return Config(sqlite3.connect(":memory:"))


def test_config_defaults_and_set_validates(cfg):
    assert cfg.get("passage_words") == "300"
    assert cfg.int("dims") == 256
    assert cfg.get("sections") == "house,senate,extensions"
    assert cfg.get("model") == "google/embeddinggemma-2"
    assert cfg.get("model_revision") == ""  # the latest
    cfg.set("model_revision", " 0123abcdef ")
    assert cfg.get("model_revision") == "0123abcdef"
    cfg.set("model_revision", "")
    assert cfg.get("model_revision") == ""
    cfg.set("passage_words", "350")
    assert cfg.int("passage_words") == 350
    cfg.set("sections", "house,digest")
    assert cfg.get("sections") == "house,digest"
    cfg.set("keep_raw", 0)
    assert cfg.get("keep_raw") == "0"
    cfg.set("model", "some/model")
    assert cfg.get("model") == "some/model"


@pytest.mark.parametrize("name,value", [
    ("passage_words", "49"), ("passage_words", "2001"), ("passage_words", "3.5"),
    ("passage_words", "abc"), ("passage_words", "150"),  # below min 200
    ("passage_min_words", "350"), ("passage_max_words", "250"),
    ("overlap_paragraphs", "6"), ("overlap_paragraphs", "-1"),
    ("dims", "300"), ("batch_passages", "0"), ("batch_passages", "100001"),
    ("batch_seconds", "3601"), ("rate_share_pct", "0"), ("rate_share_pct", "101"),
    ("cpu_cores", "257"), ("keep_raw", "2"), ("keep_daily_where_bound", "yes"),
    ("model", ""), ("sections", ""), ("sections", "house,bogus"),
    ("embed_dtype", "bfloat16"), ("embed_dtype", ""), ("embed_batch", "0"), ("embed_batch", "257"),
    ("embed_batch", "8.5"), ("embed_batch", "x"),
    ("embed_clear_every", "0"), ("embed_clear_every", "10001"), ("embed_clear_every", "1.5"),
    ("embed_clear_every", "x"), ("embed_oom_retries", "0"), ("embed_oom_retries", "101"),
    ("embed_oom_wait", "-1"), ("embed_oom_wait", "601"), ("embed_oom_wait", "2.5"),
    ("download_workers", "0"), ("download_workers", "17"), ("download_workers", "2.5"),
    ("model_revision", "a b"), ("model_revision", "x" * 101), ("model_revision", "../x"),
])
def test_invalid_values_rejected(cfg, name, value):
    with pytest.raises(ValueError):
        cfg.set(name, value)
    assert cfg.get(name) == DEFAULTS[name]


def test_unknown_setting_is_an_error(cfg):
    with pytest.raises(KeyError):
        cfg.set("nope", "1")
    with pytest.raises(KeyError):
        cfg.get("nope")
    with pytest.raises(KeyError):
        cfg.set("sources_enabled", "{}")


def test_embed_settings_defaults_validation_and_not_rebuild(cfg):
    assert cfg.get("embed_dtype") == "auto" and cfg.int("embed_batch") == 8
    for v in ("auto", "float32", "float16"):
        cfg.set("embed_dtype", v)
        assert cfg.get("embed_dtype") == v
    cfg.set("embed_batch", "256")
    assert cfg.int("embed_batch") == 256
    cfg.set("embed_batch", 1)
    assert cfg.int("embed_batch") == 1
    assert not Config.needs_rebuild("embed_dtype") and not Config.needs_rebuild("embed_batch")


def test_embed_memory_settings_defaults_validation_and_not_rebuild(cfg):
    assert cfg.int("embed_clear_every") == 100 and cfg.int("embed_oom_retries") == 3
    assert cfg.int("embed_oom_wait") == 10
    for name, low, high in (("embed_clear_every", 1, 10000), ("embed_oom_retries", 1, 100),
                            ("embed_oom_wait", 0, 600)):
        cfg.set(name, str(low))
        cfg.set(name, high)
        assert cfg.int(name) == high
        assert not Config.needs_rebuild(name)


def test_rebuild_settings_flagged(cfg):
    assert REBUILD_SETTINGS == {"sections", "keep_daily_where_bound", "passage_words",
                                "passage_min_words", "passage_max_words",
                                "overlap_paragraphs", "model", "model_revision", "dims"}
    assert Config.needs_rebuild("dims") and not Config.needs_rebuild("batch_seconds")


def test_persists_in_meta_table():
    conn = sqlite3.connect(":memory:")
    Config(conn).set("dims", "512")
    assert Config(conn).int("dims") == 512
    assert conn.execute("SELECT value FROM meta WHERE name='dims'").fetchone() == ("512",)


def test_sources_enabled_default_and_roundtrip(cfg):
    # the sources' own years: scanned bound 1873-1999, born-digital bound 2000 on, daily 1994 on
    assert cfg.sources_enabled == {"CRECB-scanned": [1873, 1999],
                                   "CRECB-digital": [2000, None], "CREC": [1994, None]}
    assert cfg.sources_enabled == {
        "CRECB-scanned": [SCANNED_FROM, DIGITAL_BOUND_FROM - 1],
        "CRECB-digital": list(get("CRECB-digital").years), "CREC": list(get("CREC").years)}
    cfg.set_sources_enabled({"CREC": [2000, 2010]})
    assert cfg.sources_enabled == {"CREC": [2000, 2010]}


@pytest.mark.parametrize("bad", [{"A": [1]}, {"A": ["x", None]}, {"A": [2000, 1990]},
                                 {"A": [1900, "2000"]}, [], {"A": 1}])
def test_sources_enabled_shape_validated(cfg, bad):
    with pytest.raises(ValueError):
        cfg.set_sources_enabled(bad)


def test_sections_normalised_and_whole_numbers_strict(cfg):
    # M15 (ledger Task 3): one spelling per value, so a setting compares equal to itself
    cfg.set("sections", "senate,house,senate")
    assert cfg.get("sections") == "house,senate"
    for bad in ("1_000", "+5", "５", "0x10"):
        with pytest.raises(ValueError):
            cfg.set("batch_passages", bad)
    cfg.set("batch_passages", " 500 ")
    assert cfg.get("batch_passages") == "500"


def test_download_workers_default_range_and_not_rebuild(cfg):
    assert cfg.int("download_workers") == 4
    for v in (1, "16"):
        cfg.set("download_workers", v)
        assert cfg.get("download_workers") == str(v)
    assert not Config.needs_rebuild("download_workers")


ADAPTIVE = {"download_adaptive": ("1", (0, 1)), "download_min": ("2", (1, 16)),
            "download_max": ("16", (1, 32)), "download_check_seconds": ("120", (10, 3600)),
            "download_gain_pct": ("10", (0, 100)), "download_error_threshold": ("2", (0, 1000)),
            "download_hold_checks": ("5", (1, 1000))}


@pytest.mark.parametrize("name", list(ADAPTIVE))
def test_adaptive_download_settings_defaults_ranges_and_not_rebuild(cfg, name):
    default, (low, high) = ADAPTIVE[name]
    assert DEFAULTS[name] == default and cfg.get(name) == default
    assert not Config.needs_rebuild(name)
    for bad in (low - 1, high + 1, "1.5", "x"):
        with pytest.raises(ValueError):
            cfg.set(name, bad)
    for good in (low, high):
        if name in ("download_min", "download_max"):
            continue  # (checked against each other below)
        cfg.set(name, good)
        assert cfg.int(name) == good


def test_download_min_may_not_exceed_download_max(cfg):
    cfg.set("download_max", 32)
    cfg.set("download_min", 16)
    with pytest.raises(ValueError):
        cfg.set("download_max", 8)
    with pytest.raises(ValueError):
        cfg.set("download_min", 17)
    cfg.set("download_min", 1)
    cfg.set("download_max", 1)
    assert (cfg.int("download_min"), cfg.int("download_max")) == (1, 1)
