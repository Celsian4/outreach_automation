"""The golden-case file that the VBA self-test replays (see templatemerge/docs/2026-12-11-vba-plan.md)."""

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import export_vba_cases  # noqa: E402
import vba_cases  # noqa: E402


def test_round_trip():
    value = {
        "plain": "a:b\nc",
        "empty": "",
        "emoji": "José \U0001F600",
        "items": ["x", "", "y\n"],
        "nested": {"inner": ["1", {"k": "v"}]},
    }
    assert vba_cases.decode(vba_cases.encode(value)) == value


def test_lengths_count_utf16_units():
    assert vba_cases.encode_item("k", "\U0001F600") == "k:s2\n\U0001F600\n"


def test_case_file_round_trips(tmp_path):
    cases = [{"name": "one", "fn": "f", "args": {"a": "1"}, "expect": ["x"]}]
    path = tmp_path / "cases.txt"
    vba_cases.write_file(cases, path)
    assert path.read_bytes()[:2] == b"\xff\xfe"
    assert vba_cases.read_file(path) == cases


def test_cases_file_is_current(tmp_path):
    fresh = tmp_path / "cases.txt"
    vba_cases.write_file(export_vba_cases.build_cases(), fresh)
    committed = ROOT / "vba" / "tests" / "cases.txt"
    assert fresh.read_bytes() == committed.read_bytes(), (
        "vba/tests/cases.txt is out of date: run python scripts/export_vba_cases.py")


def test_self_test_knows_its_own_cases():
    """The macro refuses another version's cases.txt by this mark (TM_Tests.MarkOf does the same sum)."""
    data = (ROOT / "vba" / "tests" / "cases.txt").read_bytes()[2:]
    total = 0
    for low, high in zip(data[::2], data[1::2]):
        total = (total * 31 + low + 256 * high) % 16777213
    mark = f"{len(data) // 2}-{total}"
    code = (ROOT / "vba" / "tests" / "TM_Tests.bas").read_text(encoding="ascii")
    assert f'CASES_MARK As String = "{mark}"' in code, f'set CASES_MARK in TM_Tests.bas to "{mark}"'
