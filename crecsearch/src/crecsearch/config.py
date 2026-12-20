"""Index-build settings, stored in the index database's `meta` table."""
from __future__ import annotations

import json
import re
import sqlite3

from crecsearch.sources import DAILY_FROM, DIGITAL_BOUND_FROM, SCANNED_FROM

DEFAULTS: dict[str, str] = {
    "sections": "house,senate,extensions",
    "keep_daily_where_bound": "0",
    "passage_words": "300",
    "passage_min_words": "200",
    "passage_max_words": "400",
    "overlap_paragraphs": "1",
    "model": "google/embeddinggemma-2",  # EmbeddingGemma 2, text encoder only (see embed.py)
    "model_revision": "",  # a Hugging Face revision (commit hash) to pin; empty: the latest
    "dims": "256",
    "embed_dtype": "auto",  # auto: float16 on mps/cuda, float32 on cpu (vectors practically equal)
    "embed_batch": "8",  # passages per model call
    "embed_clear_every": "100",  # passages between GPU cache clears (mps/cuda): memory stays flat
    "embed_tokens": "0",  # tokens per model call (batches made by length); 0: embed_batch passages per call
    "embed_oom_retries": "3",  # out-of-memory errors in a row (cache cleared, waited) before pausing
    "embed_oom_wait": "10",  # seconds to wait after the first out-of-memory error (doubles each time)
    "batch_passages": "1000",
    "batch_seconds": "60",
    "rate_share_pct": "80",
    "download_workers": "4",  # units downloaded at once (one connection each); adaptive: the start
    "download_adaptive": "1",  # 1: adapt the downloads at once to govinfo's speed; 0: download_workers
    "download_min": "2",  # adaptive: never fewer at once (except under a slow-down ceiling)
    "download_max": "16",  # adaptive: never more at once (setting it clears a slow-down ceiling)
    "download_check_seconds": "120",  # adaptive: seconds between throughput checks
    "download_gain_pct": "10",  # adaptive: a step up stays only if MB/s rose more than this
    "download_error_threshold": "2",  # adaptive: more network errors than this in a check halve
    "download_hold_checks": "5",  # adaptive: checks held after a step back or a cut before probing
    "pdf_processes": "2",  # processes reading scanned PDFs' text (off the GIL); 0: on the fetch threads
    "prepare_processes": "0",  # processes preparing saved units for embedding ahead of the GPU; 0: on the embed thread
    "cpu_cores": "0",
    "keep_raw": "1",
    # Statutes at Large (sources/statutes.py)
    "statute_group_words": "20000",  # a statute longer than this is ranked by its titles, divisions...; 0: never
    "statute_footnotes": "0",  # 1: index the editors' footnotes (case notes in volumes 1-17)
    "statute_skip_parts": "usCode,parallelReferenceAndRepealed,tablesOfLawsAffected",  # volume parts not indexed
}
# every source over its own years (the constants the sources are registered with)
DEFAULT_SOURCES_ENABLED: dict[str, list] = {
    "CRECB-scanned": [SCANNED_FROM, DIGITAL_BOUND_FROM - 1],
    "CRECB-digital": [DIGITAL_BOUND_FROM, None],
    "CREC": [DAILY_FROM, None],
}
# "statutes" is opt-in: crecsearch sources add statutes
REBUILD_SETTINGS = {"sections", "keep_daily_where_bound", "passage_words", "passage_min_words",
                    "passage_max_words", "overlap_paragraphs", "model", "model_revision", "dims"}
SECTION_NAMES = ("house", "senate", "extensions", "digest")
_RANGES = {
    "passage_words": (50, 2000), "passage_min_words": (50, 2000), "passage_max_words": (50, 2000),
    "overlap_paragraphs": (0, 5), "batch_passages": (1, 100000), "batch_seconds": (1, 3600),
    "rate_share_pct": (1, 100), "cpu_cores": (0, 256), "keep_raw": (0, 1), "embed_batch": (1, 256),
    "embed_clear_every": (1, 10000), "embed_tokens": (0, 1000000), "embed_oom_retries": (1, 100), "embed_oom_wait": (0, 600),
    "keep_daily_where_bound": (0, 1), "download_workers": (1, 16),
    "download_adaptive": (0, 1), "download_min": (1, 16), "download_max": (1, 32),
    "download_check_seconds": (10, 3600), "download_gain_pct": (0, 100),
    "download_error_threshold": (0, 1000), "download_hold_checks": (1, 1000),
    "pdf_processes": (0, 16),
    "prepare_processes": (0, 32),
    "statute_group_words": (0, 10000000), "statute_footnotes": (0, 1),
}
_EMBED_DTYPES = ("auto", "float32", "float16")
_DIMS = (128, 256, 512, 768)
_REVISION = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]{0,99}")  # a commit hash, tag or branch
_SOURCES_KEY = "sources_enabled"


def _whole(name: str, value) -> int:
    text = str(value).strip()
    if not re.fullmatch(r"-?[0-9]+", text):  # not int()'s "1_000", "+5" or other digits
        raise ValueError(f"{name} must be a whole number, got {value!r}")
    return int(text)


class Config:
    def __init__(self, conn: sqlite3.Connection):
        self.conn = conn
        conn.execute("CREATE TABLE IF NOT EXISTS meta (name TEXT PRIMARY KEY, value TEXT NOT NULL)")
        conn.commit()

    @staticmethod
    def needs_rebuild(name: str) -> bool:
        return name in REBUILD_SETTINGS

    def _stored(self, name: str) -> str | None:
        row = self.conn.execute("SELECT value FROM meta WHERE name=?", (name,)).fetchone()
        return row[0] if row else None

    def _store(self, name: str, value: str) -> None:
        self.conn.execute(
            "INSERT INTO meta(name, value) VALUES(?, ?) "
            "ON CONFLICT(name) DO UPDATE SET value=excluded.value", (name, value))
        self.conn.commit()

    def get(self, name: str) -> str:
        if name not in DEFAULTS:
            raise KeyError(f"unknown setting: {name}")
        stored = self._stored(name)
        return DEFAULTS[name] if stored is None else stored

    def int(self, name: str) -> int:
        return int(self.get(name))

    def set(self, name: str, value) -> None:
        if name not in DEFAULTS:
            raise KeyError(f"unknown setting: {name}")
        text = self._validate(name, value)
        self._store(name, text)

    def _validate(self, name: str, value) -> str:
        if name == "model":
            text = str(value).strip()
            if not text:
                raise ValueError("model must not be empty")
            return text
        if name == "model_revision":
            text = str(value).strip()
            if text and not _REVISION.fullmatch(text):
                raise ValueError("model_revision must be empty (the latest) or a revision such as "
                                 "a commit hash (letters, digits, . _ -, at most 100)")
            return text
        if name == "embed_dtype":
            text = str(value).strip()
            if text not in _EMBED_DTYPES:
                raise ValueError(f"embed_dtype must be one of {', '.join(_EMBED_DTYPES)}")
            return text
        if name == "statute_skip_parts":
            parts = [p.strip() for p in str(value).split(",") if p.strip()]
            if any(not re.fullmatch(r"[A-Za-z][A-Za-z0-9]*", p) for p in parts):
                raise ValueError("statute_skip_parts must be a comma list of part names (e.g. usCode)")
            return ",".join(parts)
        if name == "sections":
            parts = [p.strip() for p in str(value).split(",")]
            if not parts or any(p not in SECTION_NAMES for p in parts):
                raise ValueError(f"sections must be a comma list from {','.join(SECTION_NAMES)}")
            return ",".join(n for n in SECTION_NAMES if n in parts)  # one spelling per set
        number = _whole(name, value)
        if name == "dims":
            if number not in _DIMS:
                raise ValueError(f"dims must be one of {', '.join(map(str, _DIMS))}")
            return str(number)
        low, high = _RANGES[name]
        if not low <= number <= high:
            raise ValueError(f"{name} must be between {low} and {high}")
        if name in ("passage_words", "passage_min_words", "passage_max_words"):
            vals = {k: self.int(k) for k in ("passage_min_words", "passage_words", "passage_max_words")}
            vals[name] = number
            if not vals["passage_min_words"] <= vals["passage_words"] <= vals["passage_max_words"]:
                raise ValueError("passage_min_words <= passage_words <= passage_max_words is required")
        if name in ("download_min", "download_max"):
            vals = {k: self.int(k) for k in ("download_min", "download_max")}
            vals[name] = number
            if vals["download_min"] > vals["download_max"]:
                raise ValueError("download_min <= download_max is required")
        return str(number)

    @property
    def sources_enabled(self) -> dict[str, list]:
        stored = self._stored(_SOURCES_KEY)
        if stored is None:
            return {k: list(v) for k, v in DEFAULT_SOURCES_ENABLED.items()}
        return json.loads(stored)

    def set_sources_enabled(self, value: dict) -> None:
        """Store {name: [from_year, to_year|null]}; checks shape only (names are checked by the CLI)."""
        if not isinstance(value, dict):
            raise ValueError("sources_enabled must be an object")
        for name, rng in value.items():
            if not (isinstance(rng, (list, tuple)) and len(rng) == 2):
                raise ValueError(f"{name}: range must be [from_year, to_year|null]")
            start, end = rng
            if isinstance(start, bool) or not isinstance(start, int):
                raise ValueError(f"{name}: from_year must be a whole number")
            if end is not None and (isinstance(end, bool) or not isinstance(end, int)):
                raise ValueError(f"{name}: to_year must be a whole number or null")
            if end is not None and end < start:
                raise ValueError(f"{name}: to_year is before from_year")
        self._store(_SOURCES_KEY, json.dumps({k: list(v) for k, v in value.items()}))
