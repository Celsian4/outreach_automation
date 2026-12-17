from __future__ import annotations

from datetime import date

import pytest

from crecsearch.citations import cite
from crecsearch.testing.factories import unit


def bound(vol: int, year: int):
    return unit("B1", source="CRECB-digital", edition="bound", volume=vol, day=date(year, 2, 28),
                pages=("1", "2"))


def daily(vol: int, d: date):
    return unit("D1", source="CREC", edition="daily", volume=vol, day=d)


def test_bound_citation_single_and_span():
    assert cite(bound(vol=151, year=2005), "1234", "1234") == "151 Cong. Rec. 1234 (2005)"
    assert cite(bound(vol=151, year=2005), "1234", "1236") == "151 Cong. Rec. 1234-1236 (2005)"


def test_daily_citation_uses_prefix_and_bluebook_month():
    u = daily(vol=171, d=date(2025, 9, 3))
    assert cite(u, "S7609", "S7610") == "171 Cong. Rec. S7609-S7610 (daily ed. Sept. 3, 2025)"


def test_daily_citation_single_page():
    u = daily(vol=171, d=date(2025, 9, 10))
    assert cite(u, "S6512", "S6512") == "171 Cong. Rec. S6512 (daily ed. Sept. 10, 2025)"


@pytest.mark.parametrize("month, abbr", [
    (1, "Jan."), (2, "Feb."), (3, "Mar."), (4, "Apr."), (5, "May"), (6, "June"),
    (7, "July"), (8, "Aug."), (9, "Sept."), (10, "Oct."), (11, "Nov."), (12, "Dec.")])
def test_bluebook_month_abbreviations(month, abbr):
    u = daily(vol=164, d=date(2018, month, 1))
    assert cite(u, "H1", "H1") == f"164 Cong. Rec. H1 (daily ed. {abbr} 1, 2018)"


def test_empty_page_refused():
    with pytest.raises(ValueError):
        cite(daily(vol=171, d=date(2025, 9, 3)), "", "S1")


def test_bound_citation_year_is_the_volume_year():
    # a debate of Jan 2, 2013 printed in volume 158 (2012) is cited with the volume's year
    u = unit("B2", source="CRECB-digital", edition="bound", volume=158, day=date(2013, 1, 2),
             volume_year=2012)
    assert u.year == 2012
    assert cite(u, "1234", "1234") == "158 Cong. Rec. 1234 (2012)"
    assert daily(vol=171, d=date(2025, 9, 3)).year == 2025  # no volume year: the date's
