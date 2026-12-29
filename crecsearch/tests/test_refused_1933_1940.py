"""The 42 bound-Record sections of 1933-1940 refused at parse in the first Mac build, for their
running headers' page numbers (fixtures/CRECB-1933-1940-refused/refused42.tar.gz: the raw text
as the indexer saved it, gzipped, plus refused.tsv with the refusal reasons).

The misreads found there: a leading digit lost (`205` for 7205, `50` for 4550), a leading digit
read as another (`1336` for 4336), a digit added at either end (`17806` for 7806, `54271` for
5427), the last digit lost (`383` for 3837), and up to five misread headers in a stretch of six
pages. Each `(unit, PDF page, printed page)` below was checked by hand against the pages around it.
"""
from __future__ import annotations

import csv
import gzip
import io
import tarfile
from pathlib import Path

import pytest

from crecsearch import ocr

TARBALL = Path(__file__).parent / "fixtures" / "CRECB-1933-1940-refused" / "refused42.tar.gz"
NO_NUMBER = "GPO-CRECB-1935-pt7-v79-1-1"  # one page, the part's masthead: no printed number


def _members() -> dict[str, bytes]:
    with tarfile.open(TARBALL, "r:gz") as tar:
        return {m.name.lstrip("./"): tar.extractfile(m).read() for m in tar.getmembers() if m.isfile()}


_FILES = _members()
UNITS = {Path(name).name.split(".")[0]: data for name, data in _FILES.items() if name.endswith(".gz")}
REASONS = {r["unit_id"]: r["reason"] for r in csv.DictReader(
    io.StringIO(_FILES["refused.tsv"].decode()), delimiter="\t")}


def text(unit: str) -> str:
    return gzip.decompress(UNITS[unit]).decode("utf-8")


def year(unit: str) -> int:
    return int(unit.split("-")[2])


EXPECT = [
    ("1940-pt4-v86-12-1", 15, 4336), ("1940-pt4-v86-12-1", 16, 4337),
    ("1939-pt4-v84-11-2", 17, 4178), ("1939-pt4-v84-12-1", 1, 4178),
    ("1939-pt7-v84-11-1", 10, 7769), ("1939-pt7-v84-11-1", 11, 7770),
    ("1939-pt7-v84-12-1", 13, 7846), ("1939-pt7-v84-12-1", 14, 7847),
    ("1939-pt7-v84-4-1", 42, 7199), ("1939-pt7-v84-4-1", 43, 7200),
    ("1939-pt7-v84-9-2", 13, 7653), ("1939-pt7-v84-9-2", 14, 7654),
    ("1938-pt2-v83-8-2", 5, 1647), ("1938-pt2-v83-8-2", 6, 1648),
    ("1938-pt7-v83-2-2", 25, 7297), ("1938-pt7-v83-1-1", 25, 7205),
    ("1937-pt4-v81-6-2", 22, 3837), ("1937-pt4-v81-7-1", 1, 3837),
    ("1937-pt7-v81-10-1", 6, 7648), ("1937-pt7-v81-10-1", 11, 7653),
    ("1937-pt7-v81-11-1", 41, 7753), ("1937-pt7-v81-11-2", 1, 7753),
    ("1937-pt7-v81-13-1", 10, 7869), ("1937-pt7-v81-4-1", 32, 7235),
    ("1937-pt7-v81-8-2", 16, 7519), ("1937-pt7-v81-12-1", 34, 7808),
    ("1937-pt7-v81-12-2", 13, 7828),
    ("1936-pt4-v80-13-2", 48, 4550), ("1936-pt4-v80-14-1", 1, 4550),
    ("1935-pt1-v79-6-1", 64, 307), ("1935-pt2-v79-4-1", 17, 1428), ("1935-pt2-v79-4-2", 1, 1428),
    ("1935-pt3-v79-9-1", 34, 2957), ("1935-pt7-v79-13-1", 8, 7969),
    ("1935-pt7-v79-5-2", 26, 7343), ("1935-pt7-v79-6-2", 40, 7431),
    ("1935-pt7-v79-8-2", 3, 7599), ("1935-pt7-v79-4-1", 6, 7200),
    ("1934-pt7-v78-12-1", 64, 7792), ("1934-pt7-v78-12-2", 1, 7806),
    ("1934-pt8-v78-10-1", 38, 8768), ("1934-pt8-v78-10-2", 1, 8768),
    ("1934-pt8-v78-8-1", 46, 8605), ("1934-pt8-v78-8-2", 1, 8605),
    ("1933-pt3-v76-5-1", 8, 2732),
    ("1933-pt3-v77-2-1", 44, 2412), ("1933-pt3-v77-2-2", 1, 2412),
    ("1933-pt6-v77-2-1", 83, 5427),
]


def test_fixture_holds_the_42_refused_units():
    assert len(UNITS) == 42 and set(UNITS) == set(REASONS)
    assert {f"GPO-CRECB-{u}" for u, _, _ in EXPECT} | {NO_NUMBER} == set(UNITS)


@pytest.mark.parametrize("unit,pdf_page,printed", EXPECT)
def test_refused_unit_reads_the_right_page(unit, pdf_page, printed):
    g = f"GPO-CRECB-{unit}"
    m = ocr.page_map(text(g), year(g))
    assert m.reason is None, m.reason
    numbers = [int(n) for n in m.numbers]
    assert numbers[pdf_page - 1] == printed
    # none of these units has a plate or a skipped page: one offset throughout
    assert numbers == list(range(numbers[0], numbers[0] + len(numbers)))
    assert any(f"PDF page {pdf_page}'s" in n for n in m.notes)  # the override is logged


def test_single_masthead_page_with_no_number_still_refuses():
    m = ocr.page_map(text(NO_NUMBER), year(NO_NUMBER))
    assert m.reason and "no printed page number" in m.reason


@pytest.mark.parametrize("reading,implied", [
    (205, 7205), (50, 4550), (1336, 4336), (17806, 7806), (12412, 2412), (54271, 5427),
    (383, 3837), (1691, 7697), (4697, 7697), (769, 7697),
])
def test_digit_misreads(reading, implied):
    assert ocr._digit_misread(reading, implied)


@pytest.mark.parametrize("reading,implied", [
    (121, 120), (126, 125),     # a plausible skip, one or two pages
    (130, 120), (7787, 7697),   # a jump of ten or ninety, not by confusable digits: maybe pages missing
    (7697, 7697), (5, 7697),    # the page itself; one digit left of four
])
def test_not_digit_misreads(reading, implied):
    assert not ocr._digit_misread(reading, implied)
