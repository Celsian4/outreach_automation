"""The recorded govinfo fixtures exist (recorded on the Mac, Task 2 step 4)."""
from __future__ import annotations

from pathlib import Path

import pytest

FIXTURES = Path(__file__).parent / "fixtures"
ERAS = ("CRECB-1873", "CRECB-1935", "CRECB-2005", "CREC-2025")
MIN_CHARS = 2000


def problems(root: Path, eras=ERAS) -> list[str]:
    """What is missing: each era needs summaries and a body, either <id>.htm or (eras with only a
    PDF on govinfo) <id>.pdf.txt, the PDF's extracted text; every body >= MIN_CHARS characters."""
    out = []
    for era in eras:
        d = root / era
        for name in ("package-summary.json", "granules.json"):
            if not (d / name).is_file():
                out.append(f"{era}: no {name}")
        if not list(d.glob("*.summary.json")):
            out.append(f"{era}: no granule summary")
        bodies = list(d.glob("*.htm")) + list(d.glob("*.pdf.txt"))
        if not bodies:
            out.append(f"{era}: no .htm or .pdf.txt body")
        for b in bodies:
            if len(b.read_text(encoding="utf-8", errors="replace")) < MIN_CHARS:
                out.append(f"{b}: under {MIN_CHARS} chars")
    return out


def _era(root: Path, era: str, body_name: str, chars: int) -> None:
    d = root / era
    d.mkdir(parents=True)
    for name in ("package-summary.json", "granules.json", "G.summary.json"):
        (d / name).write_text("{}")
    (d / body_name).write_text("x" * chars)


def test_problems_accepts_htm_or_pdf_text(tmp_path):
    _era(tmp_path, "A", "G.htm", 2000)
    _era(tmp_path, "B", "G.pdf.txt", 2500)
    assert problems(tmp_path, ("A", "B")) == []


def test_problems_reports_missing_and_short(tmp_path):
    _era(tmp_path, "A", "G.pdf.txt", 10)
    (tmp_path / "B").mkdir()
    got = problems(tmp_path, ("A", "B"))
    assert any("under 2000" in p for p in got)
    assert "B: no .htm or .pdf.txt body" in got and "B: no granules.json" in got


@pytest.mark.skipif(not FIXTURES.exists() or not any(FIXTURES.glob("*/manifest.json")),
                    reason="fixtures recorded on the Mac (Task 2 step 4)")
def test_every_era_has_summary_and_html():
    assert problems(FIXTURES) == []
