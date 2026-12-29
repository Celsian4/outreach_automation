import pytest

from templatemerge.merge import TemplateSyntaxError, apply_sections, find_sections, find_unclosed

P = (
    "<p class=MsoNormal>Hi,</p>"
    "<p class=MsoNormal>[Intro]<o:p></o:p></p>"
    '<p class=MsoNormal style="margin:0">Standard intro.</p>'
    "<p class=MsoNormal>[/Intro]</p>"
    "<p class=MsoNormal>Bye</p>"
)


def test_find_sections():
    assert find_sections(P) == {"intro"}


def test_paragraph_keep_removes_marker_lines():
    assert apply_sections(P, {}) == (
        "<p class=MsoNormal>Hi,</p>"
        '<p class=MsoNormal style="margin:0">Standard intro.</p>'
        "<p class=MsoNormal>Bye</p>"
    )


def test_paragraph_remove():
    assert apply_sections(P, {"intro": "(none)"}) == "<p class=MsoNormal>Hi,</p><p class=MsoNormal>Bye</p>"


def test_paragraph_replace_copies_style_and_escapes():
    out = apply_sections(P, {"intro": "Great to see you at A&B.\n\nSecond **para**."})
    assert out == (
        "<p class=MsoNormal>Hi,</p>"
        '<p class=MsoNormal style="margin:0">Great to see you at A&amp;B.</p>'
        '<p class=MsoNormal style="margin:0">Second <b>para</b>.</p>'
        "<p class=MsoNormal>Bye</p>"
    )


def test_paragraph_replace_with_no_standard_text_uses_marker_paragraph_style():
    html = "<p class=A>[X]</p><p class=B>[/X]</p>"
    assert apply_sections(html, {"x": "new"}) == "<p class=A>new</p>"


def test_marker_line_with_nbsp_and_spellcheck_span():
    html = (
        "<div class=WordSection1>"
        "<p class=MsoNormal>&nbsp;[<span class=SpellE>Intro</span>]&nbsp;</p>\n"
        "<p class=MsoNormal>Std.</p>\n"
        "<p class=MsoNormal>[/Intro]</p>"
        "</div>"
    )
    assert find_sections(html) == {"intro"}
    assert apply_sections(html, {"intro": "Hello"}) == "<div class=WordSection1><p class=MsoNormal>Hello</p></div>"


def test_inline_replace_and_keep():
    html = "<p>Thanks [Why]for your interest[/Why].</p>"
    assert apply_sections(html, {"why": "for meeting with us"}) == "<p>Thanks for meeting with us.</p>"
    assert apply_sections(html, {}) == "<p>Thanks for your interest.</p>"
    assert apply_sections(html, {"why": "(none)"}) == "<p>Thanks .</p>"


def test_inline_remove_keeps_tags_balanced():
    html = "<p>A [Why]<b>bold</b>[/Why] B</p>"
    assert apply_sections(html, {"why": "(none)"}) == "<p>A <b></b> B</p>"


def test_case_insensitive_marker_names():
    html = "<p>[Why]x[/WHY]</p>"
    assert find_sections(html) == {"why"}
    assert apply_sections(html, {"why": "y"}) == "<p>y</p>"


def test_section_used_twice_is_filled_twice():
    html = "<p>[A]x[/A] and [A]y[/A]</p>"
    assert apply_sections(html, {"a": "z"}) == "<p>z and z</p>"


def test_two_different_sections():
    html = "<p>[A]x[/A]</p><p>[B]</p><p>y</p><p>[/B]</p>"
    assert apply_sections(html, {"a": "1", "b": "2"}) == "<p>1</p><p>2</p>"


def test_bracketed_text_without_closer_is_plain_text():
    html = "<p>See note [1] and [sic].</p>"
    assert find_sections(html) == set()
    assert find_unclosed(html) == {"1", "sic"}
    assert apply_sections(html, {}) == html


def test_closer_without_opener_is_an_error():
    with pytest.raises(TemplateSyntaxError, match=r"\[/Intro\]"):
        find_sections("<p>text</p><p>[/Intro]</p>")


def test_nested_sections_are_an_error():
    with pytest.raises(TemplateSyntaxError, match="inside"):
        find_sections("<p>[A] x [B] y [/B] z [/A]</p>")


def test_mixed_form_is_an_error():
    with pytest.raises(TemplateSyntaxError, match="own lines"):
        find_sections("<p>Hello [Intro] there</p><p>[/Intro]</p>")


def test_override_text_keeps_field_markers_for_later_fill():
    assert apply_sections("<p>[A]x[/A]</p>", {"a": "Hi {FirstName}"}) == "<p>Hi {FirstName}</p>"


def test_override_brackets_are_encoded():
    assert apply_sections("<p>[A]x[/A]</p>", {"a": "see [A] and [1]"}) == "<p>see &#91;A&#93; and &#91;1&#93;</p>"
    assert apply_sections("<p>[A]</p><p>x</p><p>[/A]</p>", {"a": "[B]"}) == "<p>&#91;B&#93;</p>"


def test_section_markers_left():
    from templatemerge.merge import section_markers_left

    assert section_markers_left("<p>[Intro] [/intro] [Other]</p>", {"intro"}) == ["[Intro]", "[/intro]"]


def test_paragraph_replace_keeps_the_standard_text_font():
    html = (
        "<p class=MsoNormal><span style='font-family:Arial'>[Intro]</span></p>"
        "<p class=MsoNormal><span style='font-size:10.0pt;font-family:\"Arial\"'><b>Std.</b></span></p>"
        "<p class=MsoNormal><span style='font-family:Arial'>[/Intro]</span></p>"
    )
    out = apply_sections(html, {"intro": "One\n\nTwo"})
    assert out == (
        "<p class=MsoNormal><span style='font-size:10.0pt;font-family:\"Arial\"'><b>One</b></span></p>"
        "<p class=MsoNormal><span style='font-size:10.0pt;font-family:\"Arial\"'><b>Two</b></span></p>"
    )


def test_paragraph_replace_without_standard_uses_marker_line_font():
    html = "<p class=A><span style='color:red'>[X]</span></p><p class=B>[/X]</p>"
    assert apply_sections(html, {"x": "new"}) == "<p class=A><span style='color:red'>new</span></p>"
