"""Congress and session of a day, 1789-1887, for sources without that metadata (the Globe).

Session dates are the House historian's (history.house.gov/Institution/Session-Dates, read
2026-12-20). A day between sessions after March 4 of an odd year, when a new Congress began,
is the Senate's special session of that Congress (session 0): the Senate met alone then to
confirm the new President's nominations, and the Globe printed those days.
"""
from __future__ import annotations

from datetime import date

_M = {"Jan": 1, "Feb": 2, "Mar": 3, "Apr": 4, "May": 5, "Jun": 6, "Jul": 7, "Aug": 8,
      "Sep": 9, "Oct": 10, "Nov": 11, "Dec": 12}

# congress: [(begin, adjourn), ...] by session, as "Mon D YYYY"
_TABLE = {
    1: ["Mar 4 1789|Sep 29 1789", "Jan 4 1790|Aug 12 1790", "Dec 6 1790|Mar 3 1791"],
    2: ["Oct 24 1791|May 8 1792", "Nov 5 1792|Mar 2 1793"],
    3: ["Dec 2 1793|Jun 9 1794", "Nov 3 1794|Mar 3 1795"],
    4: ["Dec 7 1795|Jun 1 1796", "Dec 5 1796|Mar 3 1797"],
    5: ["May 15 1797|Jul 10 1797", "Nov 13 1797|Jul 16 1798", "Dec 3 1798|Mar 3 1799"],
    6: ["Dec 2 1799|May 13 1800", "Nov 17 1800|Mar 3 1801"],
    7: ["Dec 7 1801|May 3 1802", "Dec 6 1802|Mar 3 1803"],
    8: ["Oct 17 1803|Mar 27 1804", "Nov 5 1804|Mar 3 1805"],
    9: ["Dec 2 1805|Apr 21 1806", "Dec 1 1806|Mar 3 1807"],
    10: ["Oct 26 1807|Apr 25 1808", "Nov 7 1808|Mar 3 1809"],
    11: ["May 22 1809|Jun 28 1809", "Nov 27 1809|May 1 1810", "Dec 3 1810|Mar 3 1811"],
    12: ["Nov 4 1811|Jul 6 1812", "Nov 2 1812|Mar 3 1813"],
    13: ["May 24 1813|Aug 2 1813", "Dec 6 1813|Apr 18 1814", "Sep 19 1814|Mar 3 1815"],
    14: ["Dec 4 1815|Apr 30 1816", "Dec 2 1816|Mar 3 1817"],
    15: ["Dec 1 1817|Apr 20 1818", "Nov 16 1818|Mar 3 1819"],
    16: ["Dec 6 1819|May 15 1820", "Nov 13 1820|Mar 3 1821"],
    17: ["Dec 3 1821|May 8 1822", "Dec 2 1822|Mar 3 1823"],
    18: ["Dec 1 1823|May 27 1824", "Dec 6 1824|Mar 3 1825"],
    19: ["Dec 5 1825|May 22 1826", "Dec 4 1826|Mar 3 1827"],
    20: ["Dec 3 1827|May 26 1828", "Dec 1 1828|Mar 3 1829"],
    21: ["Dec 7 1829|May 31 1830", "Dec 6 1830|Mar 3 1831"],
    22: ["Dec 5 1831|Jul 16 1832", "Dec 3 1832|Mar 2 1833"],
    23: ["Dec 2 1833|Jun 30 1834", "Dec 1 1834|Mar 4 1835"],
    24: ["Dec 7 1835|Jul 4 1836", "Dec 5 1836|Mar 3 1837"],
    25: ["Sep 4 1837|Oct 16 1837", "Dec 4 1837|Jul 9 1838", "Dec 3 1838|Mar 3 1839"],
    26: ["Dec 2 1839|Jul 21 1840", "Dec 7 1840|Mar 3 1841"],
    27: ["May 31 1841|Sep 13 1841", "Dec 6 1841|Aug 31 1842", "Dec 5 1842|Mar 3 1843"],
    28: ["Dec 4 1843|Jun 17 1844", "Dec 2 1844|Mar 3 1845"],
    29: ["Dec 1 1845|Aug 10 1846", "Dec 7 1846|Mar 3 1847"],
    30: ["Dec 6 1847|Aug 14 1848", "Dec 4 1848|Mar 4 1849"],
    31: ["Dec 3 1849|Sep 30 1850", "Dec 2 1850|Mar 3 1851"],
    32: ["Dec 1 1851|Aug 31 1852", "Dec 6 1852|Mar 3 1853"],
    33: ["Dec 5 1853|Aug 7 1854", "Dec 4 1854|Mar 3 1855"],
    34: ["Dec 3 1855|Aug 18 1856", "Aug 21 1856|Aug 30 1856", "Dec 1 1856|Mar 3 1857"],
    35: ["Dec 7 1857|Jun 14 1858", "Dec 6 1858|Mar 3 1859"],
    36: ["Dec 5 1859|Jun 25 1860", "Dec 3 1860|Mar 2 1861"],
    37: ["Jul 4 1861|Aug 6 1861", "Dec 2 1861|Jul 17 1862", "Dec 1 1862|Mar 4 1863"],
    38: ["Dec 7 1863|Jul 4 1864", "Dec 5 1864|Mar 4 1865"],
    39: ["Dec 4 1865|Jul 28 1866", "Dec 3 1866|Mar 3 1867"],
    40: ["Mar 4 1867|Dec 1 1867", "Dec 2 1867|Nov 10 1868", "Dec 7 1868|Mar 3 1869"],
    41: ["Mar 4 1869|Apr 10 1869", "Dec 6 1869|Jul 15 1870", "Dec 5 1870|Mar 3 1871"],
    42: ["Mar 4 1871|Apr 20 1871", "Dec 4 1871|Jun 10 1872", "Dec 2 1872|Mar 3 1873"],
    43: ["Dec 1 1873|Jun 23 1874", "Dec 7 1874|Mar 3 1875"],
    44: ["Dec 6 1875|Aug 15 1876", "Dec 4 1876|Mar 4 1877"],
    45: ["Oct 15 1877|Dec 3 1877", "Dec 3 1877|Jun 20 1878", "Dec 2 1878|Mar 4 1879"],
    46: ["Mar 18 1879|Jul 1 1879", "Dec 1 1879|Jun 16 1880", "Dec 6 1880|Mar 4 1881"],
    47: ["Dec 5 1881|Aug 8 1882", "Dec 5 1882|Mar 4 1883"],
    48: ["Dec 3 1883|Jul 7 1884", "Dec 1 1884|Mar 4 1885"],
    49: ["Dec 7 1885|Aug 5 1886", "Dec 6 1886|Mar 3 1887"],
}


def _day(text: str) -> date:
    mon, d, y = text.split()
    return date(int(y), _M[mon], int(d))


# the Senate's special sessions printed in the Globe, in order (Congressional Directory, "Sessions
# of Congress"): some sat between two sessions or after the first, so `session_of` can't name them
_SPECIAL = {
    25: ["Mar 4 1837|Mar 10 1837"], 27: ["Mar 4 1841|Mar 15 1841"], 29: ["Mar 4 1845|Mar 20 1845"],
    31: ["Mar 5 1849|Mar 23 1849"], 32: ["Mar 4 1851|Mar 13 1851"], 33: ["Mar 4 1853|Apr 11 1853"],
    35: ["Mar 4 1857|Mar 14 1857", "Jun 15 1858|Jun 16 1858"],
    36: ["Mar 4 1859|Mar 10 1859", "Jun 26 1860|Jun 28 1860"],
    37: ["Mar 4 1861|Mar 28 1861"], 38: ["Mar 4 1863|Mar 14 1863"], 39: ["Mar 4 1865|Mar 11 1865"],
    40: ["Apr 1 1867|Apr 20 1867"], 41: ["Apr 12 1869|Apr 22 1869"], 42: ["May 10 1871|May 27 1871"],
}


def special_session(congress: int, number: int = 1) -> tuple[date, date] | None:
    """First and last day of a Congress's `number`th special session of the Senate, 1837-1871."""
    spans = _SPECIAL.get(congress, [])
    if not 1 <= number <= len(spans):
        return None
    first, last = spans[number - 1].split("|")
    return _day(first), _day(last)


SESSIONS: list[tuple[int, int, date, date]] = [
    (c, s, _day(span.split("|")[0]), _day(span.split("|")[1]))
    for c, spans in _TABLE.items() for s, span in enumerate(spans, 1)]
FIRST, LAST = SESSIONS[0][2], SESSIONS[-1][3]


def congress_began(congress: int) -> date:
    """March 4 of the odd year the Congress's term began."""
    return date(1789 + 2 * (congress - 1), 3, 4)


def session_of(day: date) -> tuple[int, int] | None:
    """(congress, session) sitting on `day`; session 0 is the Senate's special session of a new
    Congress (a day after its March 4 start, before its first session); None in a recess.
    Where a session ended the day the next began, the day goes to the later one."""
    if not FIRST <= day <= LAST:
        raise ValueError(f"no session table for {day}")
    found = None
    for c, s, begin, end in SESSIONS:
        if begin <= day <= end:
            found = (c, s)  # later sessions come later in the list: the last match wins
    if found:
        return found
    for c in sorted(_TABLE, reverse=True):
        began = congress_began(c)
        first = next(b for cc, s, b, _ in SESSIONS if cc == c and s == 1)
        if began <= day < first:
            return (c, 0)
    return None


def ordinal(n: int) -> str:
    """Bluebook ordinals: 1st, 2d, 3d, 4th, 11th, 22d."""
    if 10 <= n % 100 <= 20:
        return f"{n}th"
    return f"{n}" + {1: "st", 2: "d", 3: "d"}.get(n % 10, "th")


def session_label(congress: int, session: int) -> str:
    """`39th Cong., 1st Sess.`; session 0: `33d Cong., Spec. Sess.`"""
    sess = "Spec. Sess." if session == 0 else f"{ordinal(session)} Sess."
    return f"{ordinal(congress)} Cong., {sess}"
