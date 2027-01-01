"""Neighboring passages scored together, tried on the real index, read-only: how long each search
takes and how its best results differ from today's.

    python webapp/scripts/neighbors_check.py --index ~/CRECSearch --out ~/neighbors.json

Prints one line a search; the file holds the best results of each, with the text of the best passage.
"""
from __future__ import annotations

import argparse
import json
import sys
import time
from dataclasses import replace
from pathlib import Path

QUERIES = (
    "whether Congress may charter a national bank under the necessary and proper clause",
    "protecting workers from convict labor competition",
    "the right of a member to refuse to disclose the source of confidential information",
    "federal power to regulate child labor in factories through interstate commerce",
    "whether treaties with Indian tribes may be changed by an act of Congress",
    "reasons for giving the Interstate Commerce Commission power to set railroad rates",
)
LENGTHS = (1, 2, 3, 5)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--index", default="~/CRECSearch", help="the index folder; it is only read")
    parser.add_argument("--out", required=True, help="where to write the results (JSON)")
    parser.add_argument("--top", type=int, default=10)
    args = parser.parse_args(argv)

    from crecsearch.embed import Embedder
    from crecsearch.groups import RECORD_GROUP, search_groups
    from crecsearch.index import Index
    from crecsearch.search import Filters, SearchSettings, open_page, rank
    from crecsearch.sources import DEFAULT_REGISTRY

    out = []
    with Index(Path(args.index).expanduser(), readonly=True) as ix:
        revision = ix.setting("model_revision")
        embedder = Embedder(ix.setting("model"), int(ix.setting("dims")), **({"revision": revision} if revision else {}))
        group = next(g for g in search_groups(DEFAULT_REGISTRY, ix.coverage(), private=False, no_index_pages=True)
                     if g.title == RECORD_GROUP)
        flt = Filters(None, None, group.chambers, group.sources)
        base = SearchSettings()
        rank(ix, embedder, "warm up", filters=flt, settings=base, keep=1)
        for query in QUERIES:
            qvec, today = embedder.query(query), None
            for length in LENGTHS:
                t = time.perf_counter()
                got = rank(ix, None, query, filters=flt, settings=replace(base, run_length=length), keep=50, qvec=qvec)
                took = time.perf_counter() - t
                ids = [d.debate_id for d in got.debates[:args.top]]
                today = today or ids
                hits, _ms = open_page(ix, got, 0, args.top)
                out.append({"query": query, "together": length, "seconds": round(took, 2),
                            "meaning_ms": round(got.timings.scan), "same_as_today": len(set(ids) & set(today)),
                            "results": [{"debate": h.debate.debate_id, "heading": h.debate.heading,
                                         "date": h.unit.date.isoformat(), "matched": h.matched, "total": h.total,
                                         "citation": h.passages[0].passage.citation,
                                         "text": h.passages[0].passage.text[:700]} for h in hits]})
                print(f"{query[:50]}  together {length}  {took:.1f} s (meaning {got.timings.scan / 1000:.1f} s)  "
                      f"{len(set(ids) & set(today))} of the top {args.top} as today", flush=True)
    Path(args.out).expanduser().write_text(json.dumps(out, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
