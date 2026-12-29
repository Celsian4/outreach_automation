"""The ranked lists the site keeps in memory, so "Show the next 25" does not search again."""
import threading

from webapp.rankings import KeptRankings


def test_put_then_get():
    kept = KeptRankings(lambda: 3)
    lists = {"debates": object()}
    kept.put(("a", 1), lists)
    assert kept.get(("a", 1)) is lists and kept.get(("b", 1)) is None


def test_the_least_recently_used_list_is_forgotten_beyond_the_limit():
    kept = KeptRankings(lambda: 2)
    kept.put("a", {"n": 1})
    kept.put("b", {"n": 2})
    assert kept.get("a") == {"n": 1}  # a get counts as use, so "b" is now the oldest
    kept.put("c", {"n": 3})
    assert kept.get("b") is None and kept.get("a") == {"n": 1} and kept.get("c") == {"n": 3}


def test_putting_a_key_again_replaces_it_and_counts_as_use():
    kept = KeptRankings(lambda: 2)
    kept.put("a", {"n": 1})
    kept.put("b", {"n": 2})
    kept.put("a", {"n": 10})
    kept.put("c", {"n": 3})
    assert kept.get("a") == {"n": 10} and kept.get("b") is None


def test_the_limit_is_read_at_each_put():
    limit = [3]
    kept = KeptRankings(lambda: limit[0])
    for key in "abc":
        kept.put(key, {})
    limit[0] = 1
    kept.put("d", {})
    assert [kept.get(k) is not None for k in "abcd"] == [False, False, False, True]
    limit[0] = 0  # never fewer than one: the search just made must be pageable
    kept.put("e", {})
    assert kept.get("e") == {}


def test_safe_across_threads():
    kept = KeptRankings(lambda: 5)

    def work(n):
        for i in range(300):
            kept.put((n, i % 7), {"n": n})
            kept.get((n, (i + 3) % 7))

    threads = [threading.Thread(target=work, args=(n,)) for n in range(8)]
    [t.start() for t in threads]
    [t.join() for t in threads]
    assert len(kept) == 5
