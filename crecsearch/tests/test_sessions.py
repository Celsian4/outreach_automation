from datetime import date

import pytest

from crecsearch.sessions import ordinal, session_label, session_of


def test_regular_sessions():
    assert session_of(date(1866, 6, 1)) == (39, 1)
    assert session_of(date(1867, 2, 1)) == (39, 2)
    assert session_of(date(1789, 3, 4)) == (1, 1)
    assert session_of(date(1873, 3, 3)) == (42, 3)


def test_first_and_last_days_inclusive():
    assert session_of(date(1865, 12, 4)) == (39, 1)
    assert session_of(date(1866, 7, 28)) == (39, 1)


def test_three_session_congress():
    assert session_of(date(1837, 9, 10)) == (25, 1)
    assert session_of(date(1838, 1, 10)) == (25, 2)
    assert session_of(date(1839, 1, 10)) == (25, 3)


def test_senate_special_session_after_march_4():
    # between sessions, after a new Congress began on March 4: the Senate's special session
    assert session_of(date(1853, 3, 10)) == (33, 0)
    assert session_of(date(1857, 3, 5)) == (35, 0)


def test_recess_outside_any_session_is_none():
    assert session_of(date(1866, 9, 1)) is None


def test_overlapping_days_go_to_the_later_session():
    # 45th Congress: 1st session ended Dec 3, 1877, the 2nd began that day
    assert session_of(date(1877, 12, 3)) == (45, 2)


def test_ordinals_bluebook():
    assert [ordinal(n) for n in (1, 2, 3, 4, 11, 12, 13, 21, 22, 23, 42)] == [
        "1st", "2d", "3d", "4th", "11th", "12th", "13th", "21st", "22d", "23d", "42d"]


def test_session_label():
    assert session_label(39, 1) == "39th Cong., 1st Sess."
    assert session_label(33, 0) == "33d Cong., Spec. Sess."


def test_out_of_table_raises():
    with pytest.raises(ValueError):
        session_of(date(1900, 1, 1))
