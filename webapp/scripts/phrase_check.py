"""Quoted phrases tried on the real index, read-only: how long each search takes and whether every
passage shown has the phrase.

    python webapp/scripts/phrase_check.py --index ~/CRECSearch

Prints one line a search. The check on each passage compares the words as written, so a passage
counted as "other form" has the phrase with another ending (tariffs for tariff).
"""
from __future__ import annotations

import argparse
import re
import sys
import time
from pathlib import Path

QUERIES = (
    "free silver coinage",                                    # no quotes: what a search costs today
    '"free silver" coinage',
    '"habeas corpus" suspended during the war',
    '"interstate commerce" "child labor" regulation of factories',
    '"life, liberty, or property" due process',
    '"United States" tariff on wool',                         # a phrase in a large share of the index
    '"purple elephant treaty" tariff',                        # nowhere
)


def plain(text: str) -> str:
    return " ".join(re.findall(r"\w+", text.lower()))


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--index", default="~/CRECSearch", help="the index folder; it is only read")
    args = parser.parse_args(argv)

    from crecsearch.embed import Embedder
    from crecsearch.index import Index
    from crecsearch.search import Filters, SearchSettings, query_phrases, search

    wrong = 0
    with Index(Path(args.index).expanduser(), readonly=True) as ix:
        revision = ix.setting("model_revision")
        embedder = Embedder(ix.setting("model"), int(ix.setting("dims")), **({"revision": revision} if revision else {}))
        search(ix, embedder, "warm up", filters=Filters(), settings=SearchSettings())
        for query in QUERIES:
            t = time.perf_counter()
            rows = len(ix.phrase_rows(query_phrases(query)))
            finding = time.perf_counter() - t
            for meaning in (70, 0):
                got = search(ix, embedder, query, filters=Filters(), settings=SearchSettings(meaning_pct=meaning))
                shown = [p for d in got.debates for p in d.passages]
                without = [p for p in shown if len(query_phrases(query)) and not p.phrases]
                other = sum(any(plain(ph) not in plain(p.passage.text) for ph in query_phrases(query)) for p in shown)
                wrong += len(without)
                print(f"{query}  [meaning {meaning}]  {got.elapsed_ms / 1000:.1f} s  {rows:,} passages have it "
                      f"(found in {finding:.1f} s)  {len(got.debates)} debates, {len(shown)} passages shown, "
                      f"{len(without)} without it, {other} in another form", flush=True)
    print("OK" if not wrong else f"WRONG: {wrong} passages shown without the phrase")
    return 1 if wrong else 0


if __name__ == "__main__":
    sys.exit(main())
