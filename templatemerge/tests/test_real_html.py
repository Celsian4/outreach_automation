"""Merge logic against Outlook-generated HTML.

``outlook_sample.html`` imitates what classic Outlook writes. When the user
captures a real template with ``scripts/capture_template_html.py`` and saves it
as ``tests/fixtures/outlook_real.html`` (with the same fields and sections), the
same checks run against it too.
"""

from pathlib import Path

import pytest

from templatemerge.merge import apply_sections, fill_fields, find_fields, find_sections, visible_text

FIXTURES = Path(__file__).parent / "fixtures"
FILES = [p for p in (FIXTURES / "outlook_sample.html", FIXTURES / "outlook_real.html") if p.exists()]
VALUES = {"firstname": "Jane", "company": "AT&T"}


@pytest.fixture(params=FILES, ids=[p.name for p in FILES])
def html(request):
    return request.param.read_text(encoding="utf-8")


def test_finds_fields_and_sections(html):
    assert find_fields(html, is_html=True) == {"firstname", "company"}
    assert find_sections(html) == {"intro", "why"}


@pytest.mark.parametrize("cells, paragraphs_removed", [
    ({}, 2),  # the two marker lines
    ({"intro": "Great to see you, {FirstName}.", "why": "for meeting us"}, 2),  # 3 lines become 1
    ({"intro": "(none)", "why": "(none)"}, 3),  # markers and the standard line
])
def test_merge_leaves_no_markers_and_keeps_structure(html, cells, paragraphs_removed):
    out = fill_fields(apply_sections(html, cells), VALUES, is_html=True)
    text = visible_text(out)[0]
    body = text[text.index("Hi"):]
    assert "{" not in body and "[Intro" not in body and "[/Intro" not in body and "[Why" not in body
    assert out.count("<p") == html.count("<p") - paragraphs_removed
    assert out.count("cid:") == html.count("cid:")
    assert out.count("<div") == html.count("<div") and out.count("</div>") == html.count("</div>")
    assert "Hi Jane" in body


def test_replacement_text_lands_where_the_section_was(html):
    out = fill_fields(apply_sections(html, {"intro": "Great to see you, {FirstName}."}), VALUES, is_html=True)
    body = visible_text(out)[0]
    assert body.index("Great to see you, Jane.") < body.index("Thanks")
    assert "going well at" not in body
