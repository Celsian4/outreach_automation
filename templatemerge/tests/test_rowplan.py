from datetime import datetime
from pathlib import Path

import pytest

from templatemerge.model import Batch, Row, Settings, TemplateInfo
from templatemerge.rowplan import leftover_markers, make_file_name, plan_row, template_problems, unused_columns

HTML = "<p>Hi {FirstName},</p><p>[Intro]</p><p>Std.</p><p>[/Intro]</p>"
HEADERS = ["to", "cc", "bcc", "subject", "attachments", "template", "font", "firstname", "company", "intro"]


@pytest.fixture
def folder(tmp_path):
    (tmp_path / "shared.pdf").write_text("x")
    (tmp_path / "extra.pdf").write_text("x")
    return tmp_path


def make_info(html=HTML, subject="Proposal for {Company}", **kw):
    return TemplateInfo(Path("t.oft"), subject, html, kw.pop("is_html", True), cc=kw.pop("cc", ["team@us.com"]), **kw)


def make_batch(folder, **settings):
    s = Settings(folder / "t.oft", folder / "Out", "oft", **settings)
    return Batch(folder / "Merge.xlsx", datetime(2026, 11, 30), s, [folder / "shared.pdf"], HEADERS, [])


def row(number=2, **values):
    base = {h: "" for h in HEADERS}
    base.update({"to": "j@x.com", "firstname": "Jane", "company": "ACME"})
    base.update(values)
    return Row(number, base)


def plan(folder, r=None, info=None, taken=None, **settings):
    return plan_row(make_batch(folder, **settings), r or row(), info or make_info(), taken=set() if taken is None else taken)


def errors(problems):
    return [p.message for p in problems if p.level == "error"]


# ---- happy path and overrides -------------------------------------------

def test_happy_path(folder):
    p, probs = plan(folder)
    assert probs == []
    assert p.row == 2
    assert p.template == Path("t.oft")
    assert p.to == ["j@x.com"]
    assert p.subject == "Proposal for ACME"
    assert p.html == "<p>Hi Jane,</p><p>Std.</p>"
    assert p.cc == ["team@us.com"] and p.bcc == []
    assert p.attachments == [folder / "shared.pdf"]
    assert p.file_name == "j@x.com"


def test_section_override_with_field(folder):
    p, _ = plan(folder, row(intro="Hi again {FirstName}"))
    assert p.html == "<p>Hi Jane,</p><p>Hi again Jane</p>"


def test_section_override_text_with_brackets_is_not_a_leftover(folder):
    p, probs = plan(folder, row(intro="Re: [Intro] meeting"))
    assert errors(probs) == []
    assert "&#91;Intro&#93;" in p.html


def test_section_removed(folder):
    p, _ = plan(folder, row(intro="(none)"))
    assert p.html == "<p>Hi Jane,</p>"


def test_cc_plus_and_none(folder):
    assert plan(folder, row(cc="+ boss@us.com"))[0].cc == ["team@us.com", "boss@us.com"]
    assert plan(folder, row(cc="(none)"))[0].cc == []
    assert plan(folder, row(cc="x@us.com"))[0].cc == ["x@us.com"]
    assert plan(folder, row(bcc="+ audit@us.com"))[0].bcc == ["audit@us.com"]


def test_to_none_is_an_error(folder):
    p, probs = plan(folder, row(to="(none)"))
    assert p is None and any("To" in m for m in errors(probs))


def test_empty_to(folder):
    p, probs = plan(folder, row(to=""), make_info())
    assert p is None and "To is empty" in errors(probs)[0]


def test_to_falls_back_to_template(folder):
    p, _ = plan(folder, row(to=""), make_info(to=["default@x.com"]))
    assert p.to == ["default@x.com"]


def test_attachments_add_replace_none_and_dedupe(folder):
    assert plan(folder, row(attachments="+ extra.pdf"))[0].attachments == [folder / "shared.pdf", folder / "extra.pdf"]
    assert plan(folder, row(attachments="extra.pdf"))[0].attachments == [folder / "extra.pdf"]
    assert plan(folder, row(attachments="(none)"))[0].attachments == []
    assert plan(folder, row(attachments="+ shared.pdf"))[0].attachments == [folder / "shared.pdf"]


def test_missing_row_attachment(folder):
    p, probs = plan(folder, row(attachments="+ missing.pdf"))
    assert p is None and "missing.pdf" in errors(probs)[0]


def test_subject_override_with_field_and_newline(folder):
    p, _ = plan(folder, row(subject="Hello {FirstName}\nagain"))
    assert p.subject == "Hello Jane again"


# ---- blanks and stray text ----------------------------------------------

def test_blank_field_skips_row_by_default(folder):
    p, probs = plan(folder, row(firstname=""))
    assert p is None and "FirstName" in errors(probs)[0]


def test_blank_field_allowed(folder):
    p, probs = plan(folder, row(firstname=""), blank_fields="allow")
    assert errors(probs) == [] and p.html.startswith("<p>Hi ,</p>")


def test_blank_field_inside_override_text_counts(folder):
    p, probs = plan(folder, row(intro="About {Company}", company=""))
    assert p is None and "Company" in errors(probs)[0]


def test_override_uses_field_with_no_column(folder):
    p, probs = plan(folder, row(intro="Hi {Nickname}"))
    assert p is None and "Nickname" in errors(probs)[0]


# ---- template-level checks ----------------------------------------------

def test_template_problems_ok():
    assert template_problems(make_info(), HEADERS) == []


def test_template_field_without_column():
    probs = template_problems(make_info(subject="For {Region}"), HEADERS)
    assert len(probs) == 1 and "{Region}" in probs[0].message and probs[0].level == "error"


def test_template_not_html():
    assert "HTML" in template_problems(make_info(is_html=False), HEADERS)[0].message


def test_template_syntax_error():
    probs = template_problems(make_info(html="<p>[/Intro]</p>"), HEADERS)
    assert "[/Intro]" in probs[0].message


def test_name_both_field_and_section():
    probs = template_problems(make_info(html="<p>{Intro} [Intro]x[/Intro]</p>"), HEADERS)
    assert any("both" in p.message for p in probs)


def test_unclosed_marker_matching_a_column():
    probs = template_problems(make_info(html="<p>[Intro] Std.</p>"), HEADERS)
    assert any("[/Intro]" in p.message for p in probs)


def test_unclosed_marker_not_matching_a_column_only_warns():
    probs = template_problems(make_info(html="<p>Note [1] {FirstName}</p>"), HEADERS)
    assert [p.level for p in probs] == ["warning"]


def test_section_with_reserved_name():
    probs = template_problems(make_info(html="<p>[CC]x[/CC]</p>"), HEADERS)
    assert any("CC" in p.message for p in probs)


def test_unused_columns_warn_once():
    probs = unused_columns(HEADERS + ["notes"], [make_info(), make_info()])
    assert [p.level for p in probs] == ["warning"] and "notes" in probs[0].message.casefold()


def test_columns_of_the_file_name_and_the_contact_book_are_not_unused():
    headers = HEADERS + ["notes", "lastname", "amicusid", "personid"]
    probs = unused_columns(headers, [make_info()], "{Last name} {To}")
    assert len(probs) == 1 and '"notes"' in probs[0].message


# ---- file names ---------------------------------------------------------

def test_file_names_sanitized_and_deduplicated():
    taken: set[str] = set()
    assert make_file_name("{Name}", {"name": 'a/b: "x"'}, taken) == ("a_b_ _x_", None)
    name, warn = make_file_name("{Name}", {"name": 'A/B: "X"'}, taken)
    assert name == "A_B_ _X_ (2)" and warn.level == "warning"
    name, _ = make_file_name("{Name}", {"name": "a/b: 'x'"}, taken)
    assert name == "a_b_ 'x'"


def test_file_name_edge_cases():
    assert make_file_name("{N}", {"n": "CON"}, set())[0] == "CON_"
    assert make_file_name("{N}", {"n": "  a.  "}, set())[0] == "a"
    assert len(make_file_name("{N}", {"n": "x" * 300}, set())[0]) == 120
    assert make_file_name("{N}", {"n": ""}, set())[0] == ""


def test_empty_file_name_falls_back_to_row_number(folder):
    p, _ = plan(folder, r=row(number=7), info=make_info(), file_name="{CC}")
    assert p.file_name == "team@us.com"
    p, _ = plan(folder, r=row(number=7, cc="(none)"), file_name="{CC}", blank_fields="allow")
    assert p.file_name == "Row 7"


def test_duplicate_names_across_rows_warn(folder):
    taken: set[str] = set()
    plan(folder, row(number=2), taken=taken)
    p, probs = plan(folder, row(number=3), taken=taken)
    assert p.file_name == "j@x.com (2)" and probs[0].level == "warning" and probs[0].row == 3


# ---- safety net ---------------------------------------------------------

def test_leftover_markers():
    assert leftover_markers("Subject", "<p>{X} and [Intro]</p>", {"intro"}) == ["{X}", "[Intro]"]
    assert leftover_markers("Subject", "<p>&#123;X&#125;</p>", {"intro"}) == []


def test_empty_to_reported_once_even_when_used_in_file_name(folder):
    p, probs = plan(folder, row(to=""), make_info())
    assert p is None and len(errors(probs)) == 1


def test_excel_error_cell_skips_row(folder):
    r = row()
    r = Row(r.number, r.values | {"firstname": "#N/A"}, {"firstname": "#N/A"})
    p, probs = plan(folder, r)
    assert p is None and "#N/A" in errors(probs)[0] and "firstname" in errors(probs)[0].casefold()


def test_bookkeeping_column_with_text_does_not_skip_row(folder):
    info = make_info(html="<p>Hi {FirstName}</p>", subject="S {Company}")
    p, probs = plan(folder, row(intro="just a note"), info)
    assert p is not None and errors(probs) == []


def test_text_for_a_section_of_another_template_skips_row(folder):
    info = make_info(html="<p>Hi {FirstName}</p>", subject="S {Company}")
    p, probs = plan_row(make_batch(folder), row(intro="Tailored"), info, taken=set(), batch_sections={"intro"})
    assert p is None and "intro" in errors(probs)[0].casefold()


def test_row_attachment_override_decides_template_attachments(folder):
    assert plan(folder, row())[0].drop_template_attachments is False
    assert plan(folder, row(attachments="+ extra.pdf"))[0].drop_template_attachments is False
    assert plan(folder, row(attachments="extra.pdf"))[0].drop_template_attachments is True
    assert plan(folder, row(attachments="(none)"))[0].drop_template_attachments is True


def test_recipient_edits_only_for_overridden_columns(folder):
    from templatemerge.model import RecipientEdit

    p, _ = plan(folder, row(cc="+ boss@us.com", bcc="(none)"))
    assert p.recipient_edits == {
        "to": RecipientEdit("replace", ["j@x.com"]),
        "cc": RecipientEdit("add", ["boss@us.com"]),
        "bcc": RecipientEdit("replace", []),
    }
    p, _ = plan(folder, row(to=""), make_info(to=["default@x.com"]))
    assert p.recipient_edits == {}


def test_near_miss_markers_stop_the_batch():
    probs = template_problems(make_info(html="<p>Hi {First-Name}</p><p>[Intro]x[\\Intro]</p>"), HEADERS)
    msgs = [p.message for p in probs if p.level == "error"]
    assert any("{First-Name}" in m for m in msgs) and any("[\\Intro]" in m for m in msgs)


def test_unclosed_bracket_text_gets_a_warning():
    probs = template_problems(make_info(html="<p>Hi {FirstName} [sic]</p>"), HEADERS)
    assert [p.level for p in probs] == ["warning"] and "[sic]" in probs[0].message


def test_near_miss_in_override_text_skips_row(folder):
    p, probs = plan(folder, row(intro="Hi {Nick-Name}"))
    assert p is None and "{Nick-Name}" in errors(probs)[0]


# ---- font -------------------------------------------------------------------

def test_no_font_leaves_html_alone(folder):
    p, _ = plan(folder)
    assert p.html == "<p>Hi Jane,</p><p>Std.</p>"


def test_font_setting_applied(folder):
    p, probs = plan(folder, font="Arial")
    assert probs == []
    assert p.html.startswith('<style>') and 'font-family:"Arial"' in p.html
    assert p.html.endswith("<p>Hi Jane,</p><p>Std.</p>")


def test_font_column_overrides_setting(folder):
    p, _ = plan(folder, row(font="Georgia"), font="Arial")
    assert 'font-family:"Georgia"' in p.html and "Arial" not in p.html


def test_font_column_same_as_template_keeps_template_font(folder):
    p, _ = plan(folder, row(font="same as template"), font="Arial")
    assert p.html == "<p>Hi Jane,</p><p>Std.</p>"


def test_bad_font_column_is_a_row_error(folder):
    p, probs = plan(folder, row(font="Arial;color:red"))
    assert p is None
    assert any(m.startswith("Font: ") and "isn't a font name" in m for m in errors(probs))


def test_font_not_applied_to_cell_text(folder):
    p, _ = plan(folder, row(firstname="<span style='font-family:X'>"), font="Arial")
    assert "font-family:X" in p.html.split("</style>", 1)[1]  # typed text is never rewritten


LINK_HTML = '<p>Hi {FirstName}, see <a href="{Website}">our site</a>.</p>'


def test_link_address_value_must_be_a_web_or_mail_address(folder):
    info = make_info(html=LINK_HTML, subject="Hello")
    p, probs = plan(folder, row(website="https://example.org/a?b=1"), info)
    assert probs == [] and '<a href="https://example.org/a?b=1">' in p.html
    p, probs = plan(folder, row(website="www.example.org"), info)
    assert p is None
    assert errors(probs) == [
        '{Website} is a link address in t.oft, so its value must start with http://, https:// '
        'or mailto: (this row has "www.example.org").']


def test_blank_link_address_follows_the_blank_fields_setting(folder):
    info = make_info(html=LINK_HTML, subject="Hello")
    p, probs = plan(folder, row(website=""), info, blank_fields="allow")
    assert probs == [] and '<a href="">' in p.html
