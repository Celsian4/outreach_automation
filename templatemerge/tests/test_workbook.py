from datetime import date, datetime
from pathlib import Path

import pytest

import openpyxl

from templatemerge.workbook import WorkbookError, cell_text, read_workbook, write_starter

from templatemerge.testing.helpers import BASE_SETTINGS, make_wb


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
    assert b.settings.font == ""
    assert b.rows == [] and b.attachments == []
    assert b.headers == ["to", "cc", "bcc", "subject", "attachments", "template", "font", "firstname"]
    bat = (tmp_path / "Build.bat").read_text().splitlines()
    assert 'python -m templatemerge build "Merge.xlsx"' in bat


def test_starter_refuses_to_overwrite(tmp_path):
    p = tmp_path / "Merge.xlsx"
    p.write_text("existing")
    with pytest.raises(WorkbookError, match="already exists"):
        write_starter(p)


def test_general_numbers_have_no_float_noise():
    assert cell_text(FakeCell(0.1 + 0.2)) == "0.3"
    assert cell_text(FakeCell(1 / 3)) == "0.333333333333333"


def test_excel_error_cells_are_reported(tmp_path):
    p = make_wb(tmp_path, headers=["To", "Name"], rows=[["a@x.com", "#N/A"]])
    wb = openpyxl.load_workbook(p)
    wb["Recipients"]["B2"].data_type = "e"
    wb.save(p)
    b = read_workbook(p)
    assert b.rows[0].cell_errors == {"name": "#N/A"}


def test_build_bat_handles_non_ascii_and_percent(tmp_path):
    p = tmp_path / "Café 100%.xlsx"
    write_starter(p)
    raw = (tmp_path / "Build.bat").read_bytes().decode("utf-8")
    lines = raw.splitlines()
    assert "chcp 65001 >nul" in lines
    assert 'python -m templatemerge build "Café 100%%.xlsx"' in lines


def test_excel_error_in_settings_is_a_workbook_error(tmp_path):
    p = make_wb(tmp_path, settings=BASE_SETTINGS | {"File name": "#REF!"})
    wb = openpyxl.load_workbook(p)
    ws = wb["Settings"]
    for row in ws.iter_rows(min_row=2):
        if row[0].value == "File name":
            row[1].data_type = "e"
    wb.save(p)
    with pytest.raises(WorkbookError, match="#REF!"):
        read_workbook(p)


def test_output_format_defaults_to_same_as_template(tmp_path):
    b = read_workbook(make_wb(tmp_path, settings={"Template": "t.oft", "Output folder": "Out"}))
    assert b.settings.output_format == "same as template"
    b = read_workbook(make_wb(tmp_path, settings=BASE_SETTINGS | {"Output format": "  "}))
    assert b.settings.output_format == "same as template"
    b = read_workbook(make_wb(tmp_path, settings=BASE_SETTINGS | {"Output format": "Same As  Template"}))
    assert b.settings.output_format == "same as template"


def test_bad_output_format_message_lists_three_choices(tmp_path):
    with pytest.raises(WorkbookError, match="same as template, oft or msg"):
        read_workbook(make_wb(tmp_path, settings=BASE_SETTINGS | {"Output format": "docx"}))


def test_output_folder_does_not_go_through_the_resolver(tmp_path):
    # A Resolver finds files (on the website: among uploads); the Output folder is a folder.
    seen = []

    def resolve(folder, text):
        seen.append(text)
        return folder / text

    b = read_workbook(make_wb(tmp_path, settings={"Template": "t.oft", "Output folder": "Out"}), resolve)
    assert seen == ["t.oft"]
    assert b.settings.output_folder == tmp_path / "Out"


def test_font_setting_defaults_to_same_as_template(tmp_path):
    assert read_workbook(make_wb(tmp_path)).settings.font == ""
    b = read_workbook(make_wb(tmp_path, settings=BASE_SETTINGS | {"Font": "Same as template"}))
    assert b.settings.font == ""


def test_font_setting_read(tmp_path):
    b = read_workbook(make_wb(tmp_path, settings=BASE_SETTINGS | {"font": "  Times New  Roman "}))
    assert b.settings.font == "Times New Roman"


def test_bad_font_setting_is_a_workbook_error(tmp_path):
    with pytest.raises(WorkbookError, match='Setting "Font": .*isn\'t a font name'):
        read_workbook(make_wb(tmp_path, settings=BASE_SETTINGS | {"Font": "Arial; color:red"}))


def test_starter_has_font_setting_and_column(tmp_path):
    path = tmp_path / "Starter.xlsx"
    write_starter(path)
    wb = openpyxl.load_workbook(path)
    assert ["Font", "same as template"] == [c.value for c in next(
        r for r in wb["Settings"].iter_rows() if r[0].value == "Font")][:2]
    assert "Font" in [c.value for c in wb["Recipients"][1]]
