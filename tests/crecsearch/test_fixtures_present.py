"""The recorded govinfo fixtures exist (recorded on the Mac, Task 2 step 4)."""
from __future__ import annotations

from pathlib import Path

import pytest

FIXTURES = Path(__file__).parent / "fixtures"
ERAS = ("CRECB-1873", "CRECB-1935", "CRECB-2005", "CREC-2025")


@pytest.mark.skipif(not FIXTURES.exists() or not any(FIXTURES.glob("*/manifest.json")),
                    reason="fixtures recorded on the Mac (Task 2 step 4)")
def test_every_era_has_summary_and_html():
    for era in ERAS:
        d = FIXTURES / era
        assert (d / "package-summary.json").is_file(), era
        assert (d / "granules.json").is_file(), era
        assert list(d.glob("*.summary.json")), era
        htms = list(d.glob("*.htm"))
        assert htms, era
        for h in htms:
            assert len(h.read_text(encoding="utf-8", errors="replace")) >= 2000, h
