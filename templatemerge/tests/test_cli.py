import subprocess
import sys

import pytest

from templatemerge.cli import main
from templatemerge.model import TemplateInfo
from templatemerge.outlook import OutlookNotAvailable
from templatemerge.testing.fakes import FakeOutlook
from templatemerge.testing.helpers import make_wb


@pytest.fixture
def workbook(tmp_path):
    (tmp_path / "t.oft").write_text("x")
    info = TemplateInfo(tmp_path / "t.oft", "Hello {FirstName}", "<p>Hi {FirstName}</p>", True)
    fake = FakeOutlook({tmp_path / "t.oft": info})

    def make(rows=(["a@x.com", "Ann"], ["b@x.com", "Bob"])):
        return make_wb(tmp_path, headers=("To", "FirstName"), rows=rows,
                       settings={"Template": "t.oft", "Output folder": "Output", "Output format": "oft"})

    return make, (lambda: fake), fake


def test_new_workbook(tmp_path, capsys):
    assert main(["new-workbook", str(tmp_path / "M.xlsx")]) == 0
    assert (tmp_path / "M.xlsx").exists() and (tmp_path / "Build.bat").exists()
    assert (tmp_path / "Templates").is_dir()
    assert "M.xlsx" in capsys.readouterr().out


def test_new_workbook_refuses_overwrite(tmp_path, capsys):
    (tmp_path / "M.xlsx").write_text("mine")
    assert main(["new-workbook", str(tmp_path / "M.xlsx")]) == 2
    assert "already exists" in capsys.readouterr().out
    assert (tmp_path / "M.xlsx").read_text() == "mine"


def test_new_workbook_does_not_need_outlook(tmp_path):
    def boom():
        raise AssertionError("Outlook should not be started")

    assert main(["new-workbook", str(tmp_path / "M.xlsx")], adapter_factory=boom) == 0


def test_build_uses_adapter_and_returns_0(workbook, capsys):
    make, factory, fake = workbook
    assert main(["build", str(make())], adapter_factory=factory) == 0
    out = capsys.readouterr().out
    assert "Built 2 of 2" in out and len(fake.calls) == 2


def test_check_returns_0_and_builds_nothing(workbook, capsys):
    make, factory, fake = workbook
    assert main(["check", str(make())], adapter_factory=factory) == 0
    assert "2 of 2 rows ready" in capsys.readouterr().out and fake.calls == []


def test_row_error_returns_1(workbook, capsys):
    make, factory, _ = workbook
    assert main(["build", str(make(rows=[["a@x.com", None]]))], adapter_factory=factory) == 1
    assert "Errors:" in capsys.readouterr().out


def test_relative_workbook_path_is_resolved(workbook, monkeypatch):
    make, factory, fake = workbook
    wb = make()
    monkeypatch.chdir(wb.parent)
    assert main(["build", wb.name], adapter_factory=factory) == 0
    assert fake.calls[0][1].is_absolute()


def test_outlook_missing_returns_2(workbook, capsys):
    make, _, _ = workbook

    def boom():
        raise OutlookNotAvailable("Classic Outlook is required")

    assert main(["check", str(make())], adapter_factory=boom) == 2
    assert "Classic Outlook is required" in capsys.readouterr().out


def test_unexpected_error_is_reported_without_traceback(workbook, capsys, monkeypatch):
    make, factory, _ = workbook

    def explode(*args, **kwargs):
        raise PermissionError("Access is denied: 'Output'")

    monkeypatch.setattr("templatemerge.cli.run_build", explode)
    assert main(["build", str(make())], adapter_factory=factory) == 1
    out = capsys.readouterr().out
    assert "Access is denied" in out and "Traceback" not in out


def test_help_lists_commands():
    out = subprocess.run([sys.executable, "-m", "templatemerge", "--help"], capture_output=True, text=True).stdout
    for command in ("new-workbook", "check", "build"):
        assert command in out


def test_no_command_shows_usage(capsys):
    assert main([]) == 2
