from templatemerge.celltext import cell_to_inline_html, cell_to_paragraphs


def test_escapes_special_characters():
    assert cell_to_inline_html('AT&T <Legal> "x"') == "AT&amp;T &lt;Legal&gt; &quot;x&quot;"


def test_bold_italic_link():
    assert cell_to_inline_html("**Hi** *there* [site](https://a.com/?q=1&r=2)") == (
        '<b>Hi</b> <i>there</i> <a href="https://a.com/?q=1&amp;r=2">site</a>'
    )


def test_mailto_link():
    assert cell_to_inline_html("[mail me](mailto:j@x.com)") == '<a href="mailto:j@x.com">mail me</a>'


def test_unsafe_link_left_as_text():
    assert cell_to_inline_html("[x](javascript:alert(1))") == "[x](javascript:alert(1))"


def test_lone_asterisks_left_alone():
    assert cell_to_inline_html("5 * 3 = 15") == "5 * 3 = 15"


def test_inline_newline_is_br():
    assert cell_to_inline_html("a\nb") == "a<br>b"
    assert cell_to_inline_html("a\r\nb") == "a<br>b"


def test_paragraphs_split_on_blank_lines():
    assert cell_to_paragraphs("one\ntwo\n\n three ") == ["one<br>two", "three"]


def test_paragraphs_blank_lines_with_spaces():
    assert cell_to_paragraphs("one\n   \ntwo") == ["one", "two"]


def test_paragraphs_empty():
    assert cell_to_paragraphs("  \n ") == []


def test_braces_untouched():
    assert cell_to_inline_html("Hi {FirstName}") == "Hi {FirstName}"
