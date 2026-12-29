"""Record the Statutes at Large test fixtures: small, real slices of GovInfo's USLM volumes.

Run once with the full volume files downloaded from GovInfo's bulk data
(https://www.govinfo.gov/bulkdata/STATUTE/{v}/STATUTE-{v}.xml) in one folder:

    python crecsearch/scripts/record_statute_fixtures.py ~/stat/dl

Each fixture keeps the volume's own XML for a few chosen statutes (whole, or for the two huge
ones, a few of their sections) and drops every other statute, the front matter and the indexes.
Nothing is rewritten inside the kept statutes, so the fixtures carry GovInfo's real quirks
(wrong-volume citations, missing citations, written-out dates, margin notes inside sentences).
Output: crecsearch/tests/fixtures/statutes/STATUTE-{v}.xml.gz
"""
from __future__ import annotations

import gzip
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

NS = "{http://schemas.gpo.gov/xml/uslm}"
for prefix, uri in (("", "http://schemas.gpo.gov/xml/uslm"), ("dc", "http://purl.org/dc/elements/1.1/"),
                    ("xsi", "http://www.w3.org/2001/XMLSchema-instance"),
                    ("dcterms", "http://purl.org/dc/terms/")):
    ET.register_namespace(prefix, uri)
OUT = Path(__file__).resolve().parents[1] / "tests" / "fixtures" / "statutes"
STATUTE_TAGS = {"pLaw", "resolution", "presidentialDoc", "document"}
BIG_PARTS = {"title", "subtitle", "chapter", "subchapter", "part", "level", "section", "division", "article"}


def _ln(tag) -> str:
    return tag.split("}")[-1] if isinstance(tag, str) else ""


def _meta(el) -> dict[str, list[str]]:
    m = el.find(NS + "meta")
    out: dict[str, list[str]] = {}
    if m is not None:
        for x in m:
            out.setdefault(_ln(x.tag), []).append("".join(x.itertext()).strip())
    return out


def _statutes(root):
    for comp in root.iter(NS + "component"):
        for ch in comp:
            if _ln(ch.tag) in STATUTE_TAGS and ch.find(NS + "meta") is not None:
                yield comp, ch


def _first(meta: dict, key: str) -> str:
    return (meta.get(key) or [""])[0]


# per volume: predicates choosing statutes (meta, component role, statute tag, ordinal)
SPECS = {
    1: lambda m, role, tag, i: role == "constitution" or i < 8,
    18: lambda m, role, tag, i: i < 6 or "revise and consolidate the statutes of the United States, In force" in _first(m, "title"),
    36: lambda m, role, tag, i: (_first(m, "citableAs") in ("39 Stat. 814", "39 Stat. 819", "36 Stat. 1351", "36 Stat. 1702")
                                 or _first(m, "title").startswith(("S. Con. Res. No. 8:", "H. Con. Res. No. 5:"))
                                 or (tag == "presidentialDoc" and _first(m, "type") in ("Convention", "A Proclamation")
                                     and _first(m, "citableAs") in ("36 Stat. 2148", "36 Stat. 2742"))),
    44: lambda m, role, tag, i: role == "usCode" or _first(m, "citableAs") in ("44 Stat. 3", "44 Stat. 4"),
    64: lambda m, role, tag, i: _first(m, "citableAs") in ("64 Stat. 3", "64 Stat. A73")
                                 or (tag == "presidentialDoc" and _first(m, "docNumber") == "2859"),
    125: lambda m, role, tag, i: i < 3,
    134: lambda m, role, tag, i: _first(m, "title").startswith("Public Law 116–260:") or i == 0,
    136: lambda m, role, tag, i: (_first(m, "title").startswith(("Public Law 117–82:", "Private Law 117–1:", "S.Con.Res. 25:"))),
}


def _trim_big(statute) -> None:
    """Keep only a few sections of a huge statute: the omnibus act's Div. BB, Title I (four
    sections) and section 1; any other's (the Revised Statutes, the 1926 Code) first part."""
    title = _first(_meta(statute), "title")
    parents = {c: p for p in statute.iter() for c in p}
    if title.startswith("Public Law 116–260"):
        for div in list(statute.iter(NS + "division")):
            num = div.find(NS + "num")
            if num is None or num.get("value") != "BB":
                parents[div].remove(div)
            else:
                titles = div.findall(NS + "title")
                for t in titles[1:]:
                    div.remove(t)
                for s in titles[0].findall(NS + "section")[4:]:
                    titles[0].remove(s)
        main = statute.find(NS + "main")
        for s in main.findall(NS + "section")[1:] if main is not None else []:
            main.remove(s)
    else:  # the Revised Statutes, the 1926 Code: about their first 4,000 words
        left = [4000]

        def keep_some(el) -> None:
            for child in list(el):
                if left[0] <= 0 and _ln(child.tag) in BIG_PARTS:
                    el.remove(child)
                    continue
                left[0] -= len((child.text or "").split()) + len((child.tail or "").split())
                keep_some(child)

        keep_some(statute)

def record(src_dir: Path, volume: int) -> Path:
    data = (src_dir / f"STATUTE-{volume}.xml").read_bytes()
    root = ET.fromstring(data)
    keep = set()
    for i, (comp, st) in enumerate(_statutes(root)):
        if SPECS[volume](_meta(st), comp.get("role"), _ln(st.tag), i):
            keep.add(st)
    if not keep:
        raise SystemExit(f"volume {volume}: no statute chosen")
    for st in keep:
        if len(" ".join(st.itertext()).split()) > 50000:
            _trim_big(st)

    def holds(el) -> bool:
        return el in keep or any(holds(c) for c in el)

    def prune(el) -> None:
        for child in list(el):
            if _ln(child.tag) in ("preface", "backMatter") or (
                    _ln(child.tag) == "component" and not holds(child)) or (
                    _ln(child.tag) in STATUTE_TAGS and child.find(NS + "meta") is not None
                    and child not in keep):
                el.remove(child)
            elif child not in keep:
                prune(child)

    for child in list(root):
        if _ln(child.tag) in ("preface", "backMatter"):
            root.remove(child)
    prune(root)
    OUT.mkdir(parents=True, exist_ok=True)
    out = OUT / f"STATUTE-{volume}.xml.gz"
    body = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    out.write_bytes(gzip.compress(body, mtime=0))
    print(f"{out.name}: {len(keep)} statutes, {len(body) // 1024} KB")
    return out


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit(__doc__)
    for v in SPECS:
        record(Path(sys.argv[1]).expanduser(), v)
