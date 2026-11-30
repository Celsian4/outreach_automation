from templatemerge.merge import fill_fields, find_fields, visible_text

V = {"firstname": "Jane", "company": "AT&T"}


def test_plain_subject():
    assert fill_fields("Proposal for {Company}", V, is_html=False) == "Proposal for AT&T"


def test_html_escapes_value():
    assert fill_fields("<p>{Company}</p>", V, is_html=True) == "<p>AT&amp;T</p>"


def test_spellcheck_span_inside_placeholder():
    html = "<p>Hi {<span class=SpellE>FirstName</span>},</p>"
    assert find_fields(html, is_html=True) == {"firstname"}
    assert fill_fields(html, V, is_html=True) == "<p>Hi Jane<span class=SpellE></span>,</p>"


def test_tag_with_newline_inside_placeholder():
    html = "<p>{First<span\nstyle='color:red'>Name</span>}</p>"
    assert fill_fields(html, V, is_html=True) == "<p>Jane<span\nstyle='color:red'></span></p>"


def test_case_insensitive_names():
    assert fill_fields("{FIRSTNAME}", V, is_html=False) == "Jane"


def test_several_fields_in_one_paragraph():
    assert fill_fields("<p>{FirstName} at {Company}</p>", V, is_html=True) == "<p>Jane at AT&amp;T</p>"


def test_literal_braces_plain():
    assert fill_fields("{{x}} {FirstName}", V, is_html=False) == "{x} Jane"
    assert find_fields("{{x}}", is_html=False) == set()


def test_literal_braces_html_become_entities():
    assert fill_fields("<p>{{x}}</p>", V, is_html=True) == "<p>&#123;x&#125;</p>"


def test_unknown_field_left_in_place():
    assert fill_fields("{Missing}", V, is_html=False) == "{Missing}"


def test_style_block_and_comments_ignored():
    html = "<style>p {margin:0} {Hidden}</style><!-- {AlsoHidden} --><p>{FirstName}</p>"
    assert find_fields(html, is_html=True) == {"firstname"}
    assert fill_fields(html, V, is_html=True).endswith("<p>Jane</p>")


def test_outlook_conditional_markup_ignored():
    html = "<p><![if !supportLists]>1.<![endif]>{FirstName}</p>"
    assert fill_fields(html, V, is_html=True) == "<p><![if !supportLists]>1.<![endif]>Jane</p>"


def test_value_markers_are_not_rescanned():
    values = {"firstname": "{Company} [Intro]"}
    out = fill_fields("<p>{FirstName}</p>", values | {"company": "X"}, is_html=True)
    assert out == "<p>&#123;Company&#125; &#91;Intro&#93;</p>"


def test_visible_text_maps_back_to_html():
    html = "<p>a<b>b</b></p>"
    text, index = visible_text(html)
    assert text == "ab"
    assert [html[i] for i in index] == ["a", "b"]


def test_field_spellings():
    from templatemerge.merge import field_spellings

    assert field_spellings("<p>{<span>FirstName</span>} {firstname} {Co}</p>", is_html=True) == {
        "firstname": "{FirstName}", "co": "{Co}"}


def test_field_names_may_contain_spaces():
    assert find_fields("<p>{First Name} {<span>First</span>&nbsp;Name}</p>", is_html=True) == {"firstname"}
    assert fill_fields("<p>{ First Name }</p>", V, is_html=True) == "<p>Jane</p>"


def test_suspicious_markers():
    from templatemerge.merge import suspicious_markers

    html = "<p>{First-Name} {{literal}} {FirstName} [\\Intro] [/ Intro] [/Intro] [Intro] {a}</p>"
    assert suspicious_markers(html, is_html=True) == ["{First-Name}", "[\\Intro]", "[/ Intro]"]
    assert suspicious_markers("Hi {First.Name}", is_html=False) == ["{First.Name}"]
    assert suspicious_markers("<style>p {margin:0}</style><p>ok</p>", is_html=True) == []


def test_fields_in_link_addresses_and_attributes():
    html = '<p><a href="https://x.com/?id={ID}&amp;n=%7bFirstName%7d" title="For {FirstName}">link</a></p>'
    values = {"id": "A B&C", "firstname": 'Jo "J"'}
    assert find_fields(html, is_html=True) == {"id", "firstname"}
    assert fill_fields(html, values, is_html=True) == (
        '<p><a href="https://x.com/?id=A%20B%26C&amp;n=Jo%20%22J%22" title="For Jo &quot;J&quot;">link</a></p>'
    )


def test_attribute_fields_ignore_style_blocks():
    assert find_fields("<style>a[href^='{x}'] {color:red}</style><p>x</p>", is_html=True) == set()
