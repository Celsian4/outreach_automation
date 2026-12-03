from pathlib import Path

import pytest

from templatemerge.fonts import FontError, apply_font, parse_font

SAMPLE = (Path(__file__).parent / "fixtures" / "outlook_sample.html").read_text(encoding="utf-8")


# ---- parse_font ----------------------------------------------------------------

def test_parse_font_blank_is_none():
    assert parse_font("") is None
    assert parse_font("   ") is None


def test_parse_font_same_as_template_is_empty():
    assert parse_font("same as template") == ""
    assert parse_font("  Same As   Template ") == ""


def test_parse_font_name_kept_with_spaces_collapsed():
    assert parse_font("  Times   New Roman ") == "Times New Roman"
    assert parse_font("Segoe UI") == "Segoe UI"
    assert parse_font("Source Sans 3") == "Source Sans 3"


@pytest.mark.parametrize("bad", ['Arial"; color:red', "Arial;", "<b>", "Arial, sans-serif", "a" * 65, "-x",
                                 "Ar{ial}", "x'y"])
def test_parse_font_refuses_unsafe_or_odd_names(bad):
    with pytest.raises(FontError):
        parse_font(bad)


# ---- apply_font ----------------------------------------------------------------

def test_inline_style_font_family_replaced_with_entity_quotes():
    html = "<p style='font-family:\"Calibri\",sans-serif;color:red'>Hi</p>"
    out = apply_font(html, "Arial")
    assert "style='font-family:&quot;Arial&quot;;color:red'" in out
    assert "Calibri" not in out


def test_double_quoted_attribute_with_entities():
    html = '<span style="font-size:11pt;font-family:&quot;Aptos&quot;,sans-serif">x</span>'
    out = apply_font(html, "Times New Roman")
    assert 'style="font-size:11pt;font-family:&quot;Times New Roman&quot;"' in out


def test_style_block_rules_replaced_but_font_face_left_alone():
    out = apply_font(SAMPLE, "Georgia")
    assert '{font-family:"Cambria Math";' in out  # @font-face definition untouched
    assert 'font-family:"Georgia";}' in out
    assert '"Calibri",sans-serif' not in out


def test_mso_ascii_and_hansi_fonts_replaced_and_theme_fonts_removed():
    html = ("<p style='mso-ascii-font-family:Calibri;mso-hansi-font-family:Calibri;"
            "mso-ascii-theme-font:minor-latin;mso-hansi-theme-font:minor-latin;"
            "mso-fareast-font-family:\"MS Mincho\"'>x</p>")
    out = apply_font(html, "Arial")
    assert "mso-ascii-font-family:&quot;Arial&quot;" in out
    assert "mso-hansi-font-family:&quot;Arial&quot;" in out
    assert "theme-font" not in out
    assert 'mso-fareast-font-family:"MS Mincho"' in out  # East Asian text keeps its font


def test_font_tag_face_replaced():
    out = apply_font('<font face="Comic Sans MS" size=2>x</font>', "Verdana")
    assert '<font face="Verdana" size=2>x</font>' in out


def test_font_shorthand_followed_by_family():
    out = apply_font("<p style='font:bold 12pt Calibri'>x</p>", "Arial")
    assert "style='font:bold 12pt Calibri;font-family:&quot;Arial&quot;'" in out


def test_important_kept():
    out = apply_font("<p style='font-family:Calibri !important'>x</p>", "Arial")
    assert "font-family:&quot;Arial&quot; !important" in out


def test_body_text_never_changed():
    html = "<html><head></head><body><p>Use font-family: Calibri; in CSS</p></body></html>"
    out = apply_font(html, "Arial")
    assert "<p>Use font-family: Calibri; in CSS</p>" in out


def test_base_rule_added_to_head_or_front():
    out = apply_font("<html><head><title>t</title></head><body><p>x</p></body></html>", "Arial")
    assert out.count("<style>") == 1
    assert out.index("<style>") < out.index("</head>")
    assert 'body, p, div, span, td, th, li, a, font, h1, h2, h3, h4, h5, h6 {font-family:"Arial";}' in out
    bare = apply_font("<p>x</p>", "Arial")
    assert bare.startswith("<style>") and bare.endswith("<p>x</p>")


def test_sample_keeps_text_and_images():
    out = apply_font(SAMPLE, "Arial")
    assert "I hope things are going well at {Company}." in out
    assert 'src="cid:image001.png@01DB4321.ABCDEF00"' in out
    assert "style='word-wrap:break-word'" in out


def test_empty_font_changes_nothing():
    assert apply_font(SAMPLE, "") == SAMPLE
