from datetime import date, datetime
from pathlib import Path

import openpyxl
import pytest

from templatemerge.workbook import WorkbookError, cell_text, read_workbook, write_starter

BASE_SETTINGS = {"Template": "t.oft", "Output folder": "Out", "Output format": "oft"}


def make_wb(tmp_path: Path, *, settings=None, files=(), headers=("To",), rows=(), name="Merge.xlsx",
            skip_tabs=()) -> Path:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    if "Settings" not in skip_tabs:
        ws = wb.create_sheet("Settings")
        ws.append(["Setting", "Value"])
        for key, value in (BASE_SETTINGS if settings is None else settings).items():
            ws.append([key, value])
    if "Attachments" not in skip_tabs:
        ws = wb.create_sheet("Attachments")
        ws.append(["File"])
        for f in files:
            ws.append([f])
    if "Recipients" not in skip_tabs:
        ws = wb.create_sheet("Recipients")
        ws.append(list(headers))
        for row in rows:
            ws.append(list(row))
    path = tmp_path / name
    wb.save(path)
    return path


class FakeCell:
    def __init__(self, value, number_format="General"):
        self.value = value
        self.number_format = number_format


def test_reads_settings_attachments_rows(tmp_path):
    b = read_workbook(make_wb(
        tmp_path,
        settings={"Template": "t.oft", "Output folder": "Out", "Output format": "MSG"},
        files=["a.pdf"],
        headers=[" First Name ", "TO"],
        rows=[["Jane", "j@x.com"], [None, None]],
    ))
    assert b.settings.template == tmp_path / "t.oft"
    assert b.settings.output_folder == tmp_path / "Out"
    assert b.settings.output_format == "msg"
    assert b.settings.file_name == "{To}"
    assert b.settings.template_attachments == "keep" and b.settings.blank_fields == "skip row"
    assert b.attachments == [tmp_path / "a.pdf"]
    assert b.headers == ["firstname", "to"]
    assert [r.values for r in b.rows] == [{"firstname": "Jane", "to": "j@x.com"}]
    assert b.rows[0].number == 2
    assert b.workbook == tmp_path / "Merge.xlsx"


def test_trailing_blank_rows_dropped_but_numbers_kept(tmp_path):
    b = read_workbook(make_wb(tmp_path, rows=[["a@x.com"], [None], ["b@x.com"], [" "]]))
    assert [(r.number, r.values["to"]) for r in b.rows] == [(2, "a@x.com"), (4, "b@x.com")]


def test_optional_settings_parsed_case_insensitively(tmp_path):
    b = read_workbook(make_wb(tmp_path, settings=BASE_SETTINGS | {
        "template ATTACHMENTS": "Drop", "Blank Fields": "Allow", "File name": "{LastName}"}))
    assert b.settings.template_attachments == "drop"
    assert b.settings.blank_fields == "allow"
    assert b.settings.file_name == "{LastName}"


def test_absolute_paths_kept(tmp_path):
    absolute = str(tmp_path / "elsewhere" / "t.oft")
    b = read_workbook(make_wb(tmp_path, settings=BASE_SETTINGS | {"Template": absolute}))
    assert b.settings.template == Path(absolute)


def test_cell_text_numbers_and_dates():
    assert cell_text(FakeCell(None)) == ""
    assert cell_text(FakeCell("  hi ")) == "hi"
    assert cell_text(FakeCell(True)) == "TRUE"
    assert cell_text(FakeCell(2134)) == "2134"
    assert cell_text(FakeCell(2134.0)) == "2134"
    assert cell_text(FakeCell(12.5)) == "12.5"
    assert cell_text(FakeCell(12.5, "0.00")) == "12.50"
    assert cell_text(FakeCell(1234567.891, "#,##0.00")) == "1,234,567.89"
    assert cell_text(FakeCell(0.25, "0%")) == "25%"
    assert cell_text(FakeCell(2134, "00000")) == "02134"
    d = datetime(2026, 11, 30)
    assert cell_text(FakeCell(d, "mmmm d, yyyy")) == "November 30, 2026"
    assert cell_text(FakeCell(d, "m/d/yyyy")) == "11/30/2026"
    assert cell_text(FakeCell(datetime(2026, 1, 5), "mm/dd/yyyy")) == "01/05/2026"
    assert cell_text(FakeCell(d, "d-mmm-yy")) == "30-Nov-26"
    assert cell_text(FakeCell(d, "yyyy-mm-dd")) == "2026-11-30"
    assert cell_text(FakeCell(d, "General")) == "2026-11-30"
    assert cell_text(FakeCell(date(2026, 11, 30), "[$-409]mmmm d, yyyy;@")) == "November 30, 2026"


def test_bad_output_format(tmp_path):
    with pytest.raises(WorkbookError, match="Output format"):
        read_workbook(make_wb(tmp_path, settings=BASE_SETTINGS | {"Output format": "pdf"}))


def test_bad_blank_fields_value(tmp_path):
    with pytest.raises(WorkbookError, match="Blank fields"):
        read_workbook(make_wb(tmp_path, settings=BASE_SETTINGS | {"Blank fields": "maybe"}))


def test_missing_required_setting(tmp_path):
    with pytest.raises(WorkbookError, match="Template"):
        read_workbook(make_wb(tmp_path, settings={"Output folder": "Out", "Output format": "oft"}))


def test_unknown_setting_is_an_error(tmp_path):
    with pytest.raises(WorkbookError, match="Outptu folder"):
        read_workbook(make_wb(tmp_path, settings=BASE_SETTINGS | {"Outptu folder": "x"}))


def test_missing_tab(tmp_path):
    with pytest.raises(WorkbookError, match="Attachments"):
        read_workbook(make_wb(tmp_path, skip_tabs=("Attachments",)))


def test_duplicate_header(tmp_path):
    with pytest.raises(WorkbookError, match="name"):
        read_workbook(make_wb(tmp_path, headers=["To", "Name", "name "]))


def test_values_under_blank_header_are_an_error(tmp_path):
    with pytest.raises(WorkbookError, match="column C"):
        read_workbook(make_wb(tmp_path, headers=["To", "Name", None], rows=[["a@x.com", "A", "oops"]]))


def test_not_a_workbook(tmp_path):
    p = tmp_path / "x.xlsx"
    p.write_text("nope")
    with pytest.raises(WorkbookError):
        read_workbook(p)
    with pytest.raises(WorkbookError):
        read_workbook(tmp_path / "missing.xlsx")


def test_starter_round_trips(tmp_path):
    p = tmp_path / "Merge.xlsx"
    write_starter(p)
    b = read_workbook(p)
    assert b.settings.file_name == "{To}"
    assert b.settings.template == tmp_path / "Templates" / "Standard.oft"
    assert b.settings.template_attachments == "keep" and b.settings.blank_fields == "skip row"
    assert b.rows == [] and b.attachments == []
    assert b.headers == ["to", "cc", "bcc", "subject", "attachments", "template", "firstname"]
    bat = (tmp_path / "Build.bat").read_text().splitlines()
    assert bat[2] == 'python -m templatemerge build "Merge.xlsx"'


def test_starter_refuses_to_overwrite(tmp_path):
    p = tmp_path / "Merge.xlsx"
    p.write_text("existing")
    with pytest.raises(WorkbookError, match="already exists"):
        write_starter(p)
