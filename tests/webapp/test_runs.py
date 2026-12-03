import time
import zipfile
from pathlib import Path

import pytest

from templatemerge.model import TemplateInfo
from tests.fakes import FakeOutlook
from tests.helpers import make_wb
from webapp.runs import AlreadyRunning, RunManager

HTML = "<p>Hi {FirstName},</p>"
NOTE = "Output folder is ignored on the website; download the zip instead."
OFT_WARNING = (".oft files made on the website haven't been checked in Outlook yet; "
               "open one in classic Outlook before sending the batch.")


@pytest.fixture
def batch(tmp_path):
    d = tmp_path / "batch"
    (d / "files").mkdir(parents=True)
    return d


def info(path):
    return TemplateInfo(path, "Hello {FirstName}", HTML, True)


def setup(batch, *, template="t.oft", fmt="oft", rows=(("a@x.com", "Ann"),), files=(), extra=()):
    for name in (template, *extra):
        p = batch / "files" / name
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text("template")
    wb = make_wb(batch, settings={"Template": template, "Output folder": "Out", "Output format": fmt},
                 files=files, headers=("To", "FirstName"), rows=rows)
    fake = FakeOutlook({(batch / "files" / n): info(batch / "files" / n) for n in (template, *extra)})
    return wb, RunManager(adapter_factory=lambda: fake)


def wait(mgr, batch):
    for _ in range(500):
        s = mgr.status(batch)
        if s.state != "running":
            return s
        time.sleep(0.01)
    raise AssertionError("run did not finish")


def run(mgr, batch, wb, mode="build"):
    mgr.start(batch, wb, mode)
    return wait(mgr, batch)


def test_build_produces_zip_with_emails_and_report(batch):
    wb, mgr = setup(batch, rows=(("a@x.com", "Ann"), ("b@x.com", "Bob")))
    s = run(mgr, batch, wb)
    assert s.state == "done" and s.done == s.total == 2
    assert s.zip_name.startswith("Merge ") and s.zip_name.endswith(".zip")
    with zipfile.ZipFile(batch / "zips" / s.zip_name) as zf:
        assert sorted(zf.namelist()) == ["a@x.com.oft", "b@x.com.oft", "report.txt"]
        assert zf.read("report.txt").decode() == s.report_text
    assert (batch / "builds").is_dir()


def test_check_has_no_zip(batch):
    wb, mgr = setup(batch)
    s = run(mgr, batch, wb, "check")
    assert s.state == "done" and s.zip_name is None and "ready to build" in s.report_text
    assert not (batch / "builds").exists()


def test_report_has_output_folder_note(batch):
    wb, mgr = setup(batch)
    s = run(mgr, batch, wb)
    assert NOTE in s.report_text
    with zipfile.ZipFile(batch / "zips" / s.zip_name) as zf:
        assert NOTE in zf.read("report.txt").decode()


def test_oft_output_adds_warning(batch):
    wb, mgr = setup(batch, rows=(("a@x.com", "Ann"), ("b@x.com", "Bob")))
    s = run(mgr, batch, wb)
    assert s.report_text.count(OFT_WARNING) == 1
    assert s.report_text.index("Warnings:") < s.report_text.index(OFT_WARNING)
    assert "Errors:" not in s.report_text


def test_msg_output_has_no_oft_warning(batch):
    wb, mgr = setup(batch, template="t.msg", fmt="msg")
    assert OFT_WARNING not in run(mgr, batch, wb).report_text


def test_ambiguous_upload_stops_batch_naming_both(batch):
    wb, mgr = setup(batch, template="x/t.oft", extra=("y/t.oft",))
    wb = make_wb(batch, settings={"Template": "t.oft", "Output folder": "Out", "Output format": "oft"},
                 headers=("To", "FirstName"), rows=[("a@x.com", "Ann")])
    s = run(mgr, batch, wb)
    assert s.state == "done" and s.zip_name is None
    assert "x/t.oft" in s.report_text and "y/t.oft" in s.report_text
    assert "Stopped before building anything" in s.report_text
    assert "not found" not in s.report_text
    assert not (batch / "builds").exists()


def test_missing_file_message_says_upload_it(batch):
    wb, mgr = setup(batch, files=("a.pdf",), rows=(("a@x.com", "Ann"),))
    (batch / "files" / "t.oft").unlink()
    s = run(mgr, batch, wb, "check")
    assert "Template not found: " in s.report_text
    assert "Attachment on the Attachments tab not found: " in s.report_text
    lines = [l for l in s.report_text.splitlines() if "not found" in l]
    assert len(lines) == 2 and all(l.endswith(" (upload it on the batch page)") for l in lines)


def test_row_attachment_missing_message(batch):
    wb = make_wb(batch, headers=("To", "FirstName", "Attachments"), rows=[("a@x.com", "Ann", "+b.pdf")],
                 settings={"Template": "t.oft", "Output folder": "Out", "Output format": "oft"})
    (batch / "files" / "t.oft").write_text("t")
    mgr = RunManager(adapter_factory=lambda: FakeOutlook({batch / "files" / "t.oft": info(batch / "files" / "t.oft")}))
    s = run(mgr, batch, wb, "check")
    assert "Attachment not found: " in s.report_text
    assert "(upload it on the batch page)" in s.report_text


def test_second_start_while_running_refused(batch):
    import threading
    wb, _ = setup(batch)
    gate = threading.Event()

    def factory():
        gate.wait(5)
        return FakeOutlook({batch / "files" / "t.oft": info(batch / "files" / "t.oft")})

    mgr = RunManager(adapter_factory=factory)
    mgr.start(batch, wb, "build")
    assert mgr.status(batch).state == "running"
    with pytest.raises(AlreadyRunning):
        mgr.start(batch, wb, "check")
    gate.set()
    assert wait(mgr, batch).state == "done"


def test_zip_entry_names_keep_unicode(batch):
    wb, mgr = setup(batch, rows=(("jörg@x.com", "Jörg"),))
    s = run(mgr, batch, wb)
    with zipfile.ZipFile(batch / "zips" / s.zip_name) as zf:
        assert "jörg@x.com.oft" in zf.namelist()


def test_restart_shows_failed_not_running(batch):
    batch.mkdir(exist_ok=True)
    (batch / "status.json").write_text('{"state": "running", "done": 1, "total": 3}')
    s = RunManager().status(batch)
    assert s.state == "failed" and (s.done, s.total) == (1, 3)


def test_idle_and_crash(batch):
    mgr = RunManager(adapter_factory=lambda: 1 / 0)
    assert mgr.status(batch).state == "idle"
    wb = make_wb(batch)
    s = run(mgr, batch, wb)
    assert s.state == "failed" and "division" in s.report_text


def test_no_output_note_when_build_stopped(batch):
    wb, mgr = setup(batch)
    (batch / "files" / "t.oft").unlink()
    s = run(mgr, batch, wb)
    assert NOTE not in s.report_text and OFT_WARNING not in s.report_text


def test_no_output_note_on_ambiguous_or_check(batch):
    wb, mgr = setup(batch)
    assert NOTE not in run(mgr, batch, wb, "check").report_text
    assert run(mgr, batch, wb).report_text.count(NOTE) == 1


def test_no_output_note_when_zero_rows(batch):
    wb, mgr = setup(batch, rows=())
    assert NOTE not in run(mgr, batch, wb).report_text


def test_start_does_not_stick_on_running_if_submit_fails(batch):
    wb, mgr = setup(batch)
    mgr._pool.shutdown()
    with pytest.raises(RuntimeError):
        mgr.start(batch, wb, "build")
    assert mgr.status(batch).state == "failed"
    (batch / "status.json").unlink(missing_ok=True)


def test_reports_show_no_server_paths(batch):
    wb, mgr = setup(batch, files=("a.pdf",), rows=(("a@x.com", "Ann"),))
    s = run(mgr, batch, wb, "check")
    assert str(batch) not in s.report_text
    assert "Attachment on the Attachments tab not found: a.pdf (upload it on the batch page)" in s.report_text
    (batch / "files" / "a.pdf").write_text("pdf")
    s = run(mgr, batch, wb)
    assert str(batch) not in s.report_text
    assert f"Built 1 of 1 emails into {s.zip_name}" in s.report_text
    with zipfile.ZipFile(batch / "zips" / s.zip_name) as zf:
        text = zf.read("report.txt").decode()
    assert str(batch) not in text and text == s.report_text


def test_ambiguous_report_shows_no_server_paths(batch):
    wb, mgr = setup(batch, template="x/t.oft", extra=("y/t.oft",))
    (batch / "files" / "t.oft").write_text("plain")  # forces the .incoming-ambiguous fallback
    s = run(mgr, batch, wb, "check")
    assert str(batch) not in s.report_text and ".incoming-" not in s.report_text


def test_crash_report_shows_no_server_paths(batch):
    wb, _ = setup(batch)

    def broken():
        raise RuntimeError(f"can't open {batch / 'files' / 't.oft'}")

    s = run(RunManager(adapter_factory=broken), batch, wb, "check")
    assert s.state == "failed" and str(batch) not in s.report_text and "t.oft" in s.report_text
