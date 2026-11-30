import pytest

from templatemerge.overrides import OverrideError, apply_list, section_action, split_list

STD = ["a@x.com", "b@x.com"]


def test_split_list():
    assert split_list(" a@x.com; ;b@x.com ;") == ["a@x.com", "b@x.com"]


def test_blank_keeps_standard():
    assert apply_list(STD, "  ", allow_add=True, allow_none=True) == STD


def test_text_replaces():
    assert apply_list(STD, "c@x.com", allow_add=True, allow_none=True) == ["c@x.com"]


def test_plus_adds():
    assert apply_list(STD, "+ c@x.com; d@x.com", allow_add=True, allow_none=True) == STD + ["c@x.com", "d@x.com"]


def test_none_removes():
    assert apply_list(STD, "(none)", allow_add=True, allow_none=True) == []
    assert apply_list(STD, " (None) ", allow_add=True, allow_none=True) == []


def test_none_not_allowed_for_to():
    with pytest.raises(OverrideError):
        apply_list(STD, "(none)", allow_add=True, allow_none=False)


def test_plus_not_allowed_raises():
    with pytest.raises(OverrideError):
        apply_list(STD, "+ c@x.com", allow_add=False, allow_none=True)


def test_section_action():
    assert section_action("") == "keep"
    assert section_action("   ") == "keep"
    assert section_action("(none)") == "remove"
    assert section_action("Great to see you") == "replace"


def test_standard_list_not_mutated():
    std = list(STD)
    apply_list(std, "+ c@x.com", allow_add=True, allow_none=True)
    assert std == STD
