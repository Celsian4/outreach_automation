"""scripts/drop_covered.py: the older Globe text goes only where the newer covers its pages."""
from __future__ import annotations

import importlib.util
import sys
from datetime import date
from pathlib import Path

import numpy as np
import pytest

from crecsearch.index import Index
from crecsearch.model import Debate, Passage
from crecsearch.testing import factories as f

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "drop_covered.py"
spec = importlib.util.spec_from_file_location("drop_covered", SCRIPT)
drop = importlib.util.module_from_spec(spec)
sys.modules["drop_covered"] = drop
spec.loader.exec_module(drop)


@pytest.mark.parametrize("citation, pages", [
    ("Cong. Globe, 39th Cong., 1st Sess. 2544 (1866)", {(False, 39, 1, 2544)}),
    ("Cong. Globe App., 37th Cong., 2d Sess. 99-101 (1862)", {(True, 37, 2, n) for n in (99, 100, 101)}),
    ("Cong. Globe, 41st Cong., Spec. Sess. 742 (1869)", {(False, 41, 0, 742)}),
    ("Cong. Globe, 40th Cong., 2d Sess. Supp. 4 (1868)", set()),  # the trial has page numbers of its own
    ("Cong. Globe, 40th Cong., 2d Sess. xxiv (1868)", set()),
    ("Cong. Globe, 33d Cong., 1st Sess. 40-900 (1854)", set()),  # a misread end page
    ("151 Cong. Rec. 1234 (2005)", set()),
])
def test_pages_of_a_citation(citation, pages):
    assert drop.pages_of(citation) == pages


def _add(ix, source, unit_id, day, citations, chamber="Senate"):
    u = f.unit(unit_id, source=source, day=day)
    d = Debate(debate_id=f"{unit_id}-d0", unit_id=unit_id, source=source, heading="", date=day,
               chamber=chamber, ordinal=0)
    ps = [Passage(passage_id=f"{unit_id}-p{i}", debate_id=d.debate_id, source=source, ordinal=i,
                  text=f"{source} {c}", page_start="1", page_end="1", citation=c, pdf_url="", scanned=True)
          for i, c in enumerate(citations)]
    ix.add(u, [(d, ps)], np.ones((len(ps), 8), dtype=np.int8))


@pytest.fixture
def home(tmp_path):
    day, c = date(1862, 2, 26), "Cong. Globe, 37th Cong., 2d Sess. {} (1862)".format
    with Index(tmp_path / "main") as ix:
        _add(ix, "globe", "old-1", day, [c(958), c(959), c("960-961"), c(962)])
        _add(ix, "globe", "old-app", day, ["Cong. Globe App., 37th Cong., 2d Sess. 959 (1862)"])
        _add(ix, "globe", "old-41", date(1869, 4, 12), ["Cong. Globe, 41st Cong., 1st Sess. 742 (1869)"])
        _add(ix, "globe", "sim_annals_march-3-1791", date(1834, 1, 5),
             ["Cong. Globe, 23d Cong., 1st Sess. 77 (1834)"])
        _add(ix, "globe-paddle", "new-1", day, [c("958-960")])
        _add(ix, "globe-paddle", "new-41", date(1869, 4, 12), ["Cong. Globe, 41st Cong., Spec. Sess. 742 (1869)"])
        _add(ix, "CREC", "rec", day, [c(958)])
        ix.flush_shards()
    return tmp_path / "main"


def _old(home, source="globe"):
    with Index(home, readonly=True) as ix:
        rows = [r[0] for r in ix.conn.execute("SELECT citation FROM passages WHERE source=? ORDER BY id", (source,))]
        assert sum(len(i) for _, i in ix.vectors([source])) == len(rows)
    return [r.split("Sess. ")[1] for r in rows]


def test_only_passages_whose_every_page_is_covered_go(home, capsys):
    before = _old(home)
    assert drop.main([str(home), "globe", "globe-paddle", "--dry-run"]) == 0
    out = capsys.readouterr().out
    assert "2 of 7" in out and "37th Cong., 2d Sess." in out and _old(home) == before
    assert drop.main([str(home), "globe", "globe-paddle"]) == 0
    assert _old(home) == ["960-961 (1862)", "962 (1862)", "959 (1862)", "742 (1869)", "77 (1834)"]
    assert _old(home, "globe-paddle") and _old(home, "CREC")
    assert drop.main([str(home), "globe", "globe-paddle"]) == 0
    assert "0 of 5" in capsys.readouterr().out


def test_sessions_filed_differently_and_units_that_are_not_globe(home):
    assert drop.main([str(home), "globe", "globe-paddle", "--same", "41-1=41-0",
                      "--drop-units", "annals"]) == 0
    assert _old(home) == ["960-961 (1862)", "962 (1862)", "959 (1862)"]


def test_refuses_without_the_newer_text_or_while_away(home):
    with pytest.raises(SystemExit, match="no passages of nothing"):
        drop.main([str(home), "globe", "nothing"])
    with pytest.raises(SystemExit, match="matches no unit"):
        drop.main([str(home), "globe", "globe-paddle", "--drop-units", "typo"])
    (home / "MOVED").write_text("away")
    with pytest.raises(SystemExit, match="away"):
        drop.main([str(home), "globe", "globe-paddle"])
