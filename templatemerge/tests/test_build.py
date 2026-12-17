from datetime import datetime
from pathlib import Path

import pytest

from templatemerge.build import Report, run_build, run_check
from templatemerge.model import Problem, TemplateInfo
from templatemerge.testing.fakes import FakeOutlook
from templatemerge.testing.helpers import make_wb

NOW = datetime(2026, 11, 30, 9, 51)
HTML = "<p>Hi {FirstName},</p>"


@pytest.fixture
def setup(tmp_path):
    (tmp_path / "t.oft").write_text("template")
    (tmp_path / "a.pdf").write_text("pdf")

    def make(rows=(["a@x.com", "Ann"], ["b@x.com", "Bob"]), files=("a.pdf",), settings=None,
             headers=("To", "FirstName"), templates=None, **fake_kw):
        s = {"Template": "t.oft", "Output folder": "Output", "Output format": "oft"} | (settings or {})
        wb = make_wb(tmp_path, settings=s, files=files, headers=headers, rows=rows)
        infos = templates or {tmp_path / "t.oft": TemplateInfo(tmp_path / "t.oft", "Hello {FirstName}", HTML, True)}
        return wb, FakeOutlook(infos, **fake_kw)

    return tmp_path, make


def test_build_writes_folder_files_and_report(setup):
    tmp_path, make = setup
    wb, fake = make()
    r = run_build(wb, fake, now=NOW)
    assert not r.stopped and not r.has_errors
    assert r.folder == tmp_path / "Output" / "2026-11-30 0951"
    assert sorted(p.name for p in r.built) == ["a@x.com.oft", "b@x.com.oft"]
    assert all(p.exists() for p in r.built)
    report = (r.folder / "report.txt").read_text(encoding="utf-8")
    assert report.startswith("Workbook: Merge.xlsx (saved ")
    assert "Built 2 of 2 emails" in report
    plan = fake.calls[0][0]
    assert plan.subject == "Hello Ann" and plan.html == "<p>Hi Ann,</p>"
    assert plan.attachments == [tmp_path / "a.pdf"]
    assert fake.calls[0][2] == "oft" and fake.calls[0][3] is False


def test_each_template_read_once(setup):
    _, make = setup
    wb, fake = make()
    run_build(wb, fake, now=NOW)
    assert len(fake.reads) == 1


def test_msg_format_and_drop_setting_passed_to_adapter(setup):
    _, make = setup
    wb, fake = make(settings={"Output format": "msg", "Template attachments": "drop"})
    r = run_build(wb, fake, now=NOW)
    assert sorted(p.name for p in r.built) == ["a@x.com.msg", "b@x.com.msg"]
    assert all(call[2] == "msg" and call[3] is True for call in fake.calls)


def test_second_build_same_minute_gets_suffix(setup):
    tmp_path, make = setup
    wb, fake = make()
    first = run_build(wb, fake, now=NOW)
    second = run_build(wb, fake, now=NOW)
    assert second.folder == tmp_path / "Output" / "2026-11-30 0951 (2)"
    assert sorted(p.name for p in first.folder.iterdir()) == ["a@x.com.oft", "b@x.com.oft", "report.txt"]


def test_missing_attachment_stops_batch(setup):
    tmp_path, make = setup
    wb, fake = make(files=("missing.pdf",))
    r = run_build(wb, fake, now=NOW)
    assert r.stopped and r.folder is None and fake.calls == []
    assert any("missing.pdf" in p.message for p in r.problems)
    assert not (tmp_path / "Output").exists()


def test_missing_template_stops_batch(setup):
    _, make = setup
    wb, fake = make(settings={"Template": "nope.oft"})
    r = run_check(wb, fake)
    assert r.stopped and "nope.oft" in r.problems[0].message


def test_missing_row_template_stops_batch(setup):
    _, make = setup
    wb, fake = make(headers=("To", "FirstName", "Template"), rows=[["a@x.com", "Ann", "other.oft"]])
    r = run_check(wb, fake)
    assert r.stopped and "other.oft" in r.problems[0].message


def test_row_template_used_for_that_row(setup):
    tmp_path, make = setup
    (tmp_path / "other.oft").write_text("x")
    other = TemplateInfo(tmp_path / "other.oft", "Other {FirstName}", "<p>Other</p>", True)
    main = TemplateInfo(tmp_path / "t.oft", "Hello {FirstName}", HTML, True)
    wb, fake = make(headers=("To", "FirstName", "Template"),
                    rows=[["a@x.com", "Ann", "other.oft"], ["b@x.com", "Bob", None]],
                    templates={tmp_path / "t.oft": main, tmp_path / "other.oft": other})
    r = run_build(wb, fake, now=NOW)
    subjects = sorted(call[0].subject for call in fake.calls)
    assert subjects == ["Hello Bob", "Other Ann"] and not r.has_errors


def test_unreadable_template_stops_batch(setup):
    tmp_path, make = setup
    wb, fake = make(unreadable={tmp_path / "t.oft"})
    r = run_check(wb, fake)
    assert r.stopped and "Couldn't open t.oft in Outlook" in r.problems[0].message


def test_template_problem_stops_batch(setup):
    tmp_path, make = setup
    bad = TemplateInfo(tmp_path / "t.oft", "Hi {Region}", HTML, True)
    wb, fake = make(templates={tmp_path / "t.oft": bad})
    r = run_build(wb, fake, now=NOW)
    assert r.stopped and fake.calls == [] and "{Region}" in r.problems[0].message


def test_workbook_error_stops_batch(setup):
    _, make = setup
    wb, fake = make(settings={"Output format": "pdf"})
    r = run_build(wb, fake, now=NOW)
    assert r.stopped and "Output format" in r.problems[0].message
    assert r.to_text().startswith("Workbook: Merge.xlsx")


def test_bad_row_skipped_others_built(setup):
    _, make = setup
    wb, fake = make(rows=[["a@x.com", "Ann"], [None, "Bob"]])
    r = run_build(wb, fake, now=NOW)
    assert [p.name for p in r.built] == ["a@x.com.oft"]
    assert r.has_errors and not r.stopped
    assert [(p.row, p.level) for p in r.problems] == [(3, "error")]
    assert "Row 3: To is empty" in r.to_text()


def test_adapter_failure_is_a_row_error(setup):
    _, make = setup
    wb, fake = make(fail_on={"a@x.com"})
    r = run_build(wb, fake, now=NOW)
    assert [p.name for p in r.built] == ["b@x.com.oft"]
    assert r.problems[0].row == 2 and "Disk full" in r.problems[0].message


def test_check_writes_nothing(setup):
    tmp_path, make = setup
    wb, fake = make()
    r = run_check(wb, fake)
    assert not r.stopped and r.folder is None and fake.calls == []
    assert not (tmp_path / "Output").exists()
    assert "2 of 2 rows ready to build" in r.to_text()


def test_drop_warning_deduplicated(setup):
    _, make = setup
    wb, fake = make(settings={"Template attachments": "drop"}, removed=["old.pdf"])
    r = run_build(wb, fake, now=NOW)
    warnings = [p for p in r.problems if p.level == "warning"]
    assert len(warnings) == 1 and "old.pdf" in warnings[0].message and "t.oft" in warnings[0].message


def test_unused_column_warning(setup):
    _, make = setup
    wb, fake = make(headers=("To", "FirstName", "Notes"), rows=[["a@x.com", "Ann", None]])
    r = run_check(wb, fake)
    assert [p.level for p in r.problems] == ["warning"] and "notes" in r.problems[0].message


def test_no_rows_builds_nothing(setup):
    tmp_path, make = setup
    wb, fake = make(rows=())
    r = run_build(wb, fake, now=NOW)
    assert r.built == [] and r.folder is None
    assert "no rows" in r.to_text().casefold()
    assert not (tmp_path / "Output").exists()


def test_report_text_layout():
    r = Report(Path("M.xlsx"), datetime(2026, 11, 30, 9, 5), "build",
               [Problem("warning", "W"), Problem("error", "E", 4)], [Path("x.oft")], Path("Out/f"), rows_total=2)
    lines = r.to_text().splitlines()
    assert lines[0] == "Workbook: M.xlsx (saved 2026-11-30 09:05)"
    assert lines[1].startswith("Built 1 of 2 emails into ")
    assert "Errors:" in lines and "  Row 4: E" in lines
    assert "Warnings:" in lines and "  W" in lines


def test_notes_column_with_text_still_builds(setup):
    _, make = setup
    wb, fake = make(headers=("To", "FirstName", "Notes"), rows=[["a@x.com", "Ann", "met at expo"]])
    r = run_build(wb, fake, now=NOW)
    assert len(r.built) == 1 and not r.has_errors


def test_kept_template_attachments_are_reported(setup):
    tmp_path, make = setup
    info = TemplateInfo(tmp_path / "t.oft", "Hello {FirstName}", HTML, True, attachment_names=["Proposal v1.pdf"])
    wb, fake = make(templates={tmp_path / "t.oft": info})
    r = run_check(wb, fake)
    warnings = [p.message for p in r.problems if p.level == "warning"]
    assert len(warnings) == 1 and "Proposal v1.pdf" in warnings[0] and "t.oft" in warnings[0]


def test_row_replacing_attachments_drops_template_ones(setup):
    _, make = setup
    wb, fake = make(headers=("To", "FirstName", "Attachments"),
                    rows=[["a@x.com", "Ann", "(none)"], ["b@x.com", "Bob", None]])
    run_build(wb, fake, now=NOW)
    drops = {call[0].file_name: call[3] for call in fake.calls}
    assert drops == {"a@x.com": True, "b@x.com": False}


def test_custom_resolver_is_used_everywhere(tmp_path):
    from pathlib import PureWindowsPath
    seen = []

    def resolve(folder, text):
        seen.append(text)
        return tmp_path / "up" / PureWindowsPath(text).name

    wb = make_wb(tmp_path, files=["C:\\docs\\a.pdf"], headers=("To", "Template", "Attachments"),
                 rows=[("x@y.com", "Other\\r.oft", "+b.pdf")])
    run_check(wb, FakeOutlook({}), resolve=resolve)
    assert {"t.oft", "C:\\docs\\a.pdf", "Other\\r.oft"} <= set(seen)


def test_same_as_template_follows_each_rows_template(setup):
    tmp_path, make = setup
    (tmp_path / "r.msg").write_text("template")
    infos = {tmp_path / "t.oft": TemplateInfo(tmp_path / "t.oft", "Hi", HTML, True),
             tmp_path / "r.msg": TemplateInfo(tmp_path / "r.msg", "Hi", HTML, True)}
    wb, fake = make(rows=[("a@x.com", "Ann", ""), ("b@x.com", "Bob", "r.msg")],
                    headers=("To", "FirstName", "Template"), files=(), templates=infos,
                    settings={"Output format": "same as template"})
    r = run_build(wb, fake, now=NOW)
    assert sorted(p.name for p in r.built) == ["a@x.com.oft", "b@x.com.msg"]
    assert sorted((c[0].to[0], c[2]) for c in fake.calls) == [("a@x.com", "oft"), ("b@x.com", "msg")]


def test_same_as_template_extension_is_case_insensitive(setup):
    tmp_path, make = setup
    (tmp_path / "U.MSG").write_text("template")
    infos = {tmp_path / "U.MSG": TemplateInfo(tmp_path / "U.MSG", "Hi", HTML, True)}
    wb, fake = make(settings={"Template": "U.MSG", "Output format": ""}, templates=infos, files=())
    r = run_build(wb, fake, now=NOW)
    assert sorted(p.name for p in r.built) == ["a@x.com.msg", "b@x.com.msg"]


def test_explicit_msg_overrides_oft_templates(setup):
    _, make = setup
    wb, fake = make(settings={"Output format": "msg"})
    r = run_build(wb, fake, now=NOW)
    assert sorted(p.name for p in r.built) == ["a@x.com.msg", "b@x.com.msg"]
    assert all(c[2] == "msg" for c in fake.calls)


def test_out_root_replaces_output_folder(setup):
    tmp_path, make = setup
    wb, fake = make()
    report = run_build(wb, fake, now=NOW, out_root=tmp_path / "site")
    assert report.folder.parent == tmp_path / "site"
    assert not (tmp_path / "Output").exists()


def test_progress_reports_every_email(setup):
    _, make = setup
    calls = []
    wb, fake = make()
    run_build(wb, fake, now=NOW, progress=lambda d, t: calls.append((d, t)))
    assert calls == [(0, 2), (1, 2), (2, 2)]


def test_progress_counts_failed_emails_too(setup):
    _, make = setup
    calls = []
    wb, fake = make(fail_on={"a@x.com"})
    run_build(wb, fake, now=NOW, progress=lambda d, t: calls.append((d, t)))
    assert calls == [(0, 2), (1, 2), (2, 2)]


def test_custom_resolver_is_used_for_row_attachments(tmp_path):
    seen = []

    def resolve(folder, text):
        seen.append(text)
        return tmp_path / text

    (tmp_path / "t.oft").write_text("x")
    (tmp_path / "b.pdf").write_text("x")
    info = TemplateInfo(tmp_path / "t.oft", "Hi", "<p>Hi</p>", True)
    wb = make_wb(tmp_path, headers=("To", "Template", "Attachments"), rows=[("x@y.com", "", "+b.pdf")])
    run_check(wb, FakeOutlook({tmp_path / "t.oft": info}), resolve=resolve)
    assert "b.pdf" in seen


def test_font_passed_by_caller_overrides_workbook(setup):
    tmp_path, make = setup
    wb, fake = make(settings={"Font": "Arial"})
    run_build(wb, fake, NOW, font="Georgia")
    assert all('font-family:"Georgia"' in plan.html for plan, *_ in fake.calls)


def test_font_none_uses_workbook_setting(setup):
    tmp_path, make = setup
    wb, fake = make(settings={"Font": "Arial"})
    run_build(wb, fake, NOW, font=None)
    assert all('font-family:"Arial"' in plan.html for plan, *_ in fake.calls)


def test_font_same_as_template_from_caller_keeps_template(setup):
    tmp_path, make = setup
    wb, fake = make(settings={"Font": "Arial"})
    run_build(wb, fake, NOW, font="same as template")
    assert all(plan.html == "<p>Hi Ann,</p>" or plan.html == "<p>Hi Bob,</p>" for plan, *_ in fake.calls)


def test_bad_font_from_caller_stops_batch(setup):
    tmp_path, make = setup
    wb, fake = make()
    report = run_check(wb, fake, font="x;y")
    assert report.stopped
    assert any(p.message.startswith("Font: ") for p in report.problems)
