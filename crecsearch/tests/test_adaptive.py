"""Adaptive download concurrency: the controller driven through a real GovInfo client whose
fake transport has a controllable per-connection bandwidth and link capacity."""
from __future__ import annotations

import logging

import pytest

from crecsearch.adaptive import Concurrency
from crecsearch.govinfo import GovInfo, Response
from crecsearch.testing.fakes import FakeClock

URL = "https://api.govinfo.gov/content/x.htm"
CHECK = 120.0


class Link:
    """Aggregate bandwidth for n connections: `per_conn` bytes/s each up to the link's
    `capacity`; past the knee each extra connection costs `overload` of the capacity."""

    def __init__(self, per_conn: float, capacity: float, overload: float = 0.0):
        self.per_conn, self.capacity, self.overload = per_conn, capacity, overload

    def rate(self, n: int) -> float:
        knee = self.capacity / self.per_conn
        return min(n * self.per_conn, self.capacity) * max(0.1, 1 - self.overload * max(0.0, n - knee))


class Sim:
    """Downloads through GovInfo for `seconds` of virtual time at the controller's count,
    one request per virtual second carrying what the link delivers in that second; network
    errors are injected on request."""

    def __init__(self, link: Link, **settings):
        self.link = link
        self.clock = FakeClock()
        self.errors = 0
        self.client = GovInfo("k", transport=self._transport, clock=self.clock,
                              sleep=self.clock.sleep, rate_share=1.0)
        kw = dict(start=4, low=2, high=16, adaptive=True, check_seconds=CHECK, gain_pct=10,
                  error_threshold=2, hold_checks=5, ceiling=None)
        kw.update(settings)
        self.c = Concurrency(traffic=self.client.traffic, clock=self.clock, **kw)
        self.counts: list[int] = []  # the count at the end of every check interval

    def _transport(self, url, params, headers=None):
        if self.errors:
            self.errors -= 1
            raise ConnectionError("timed out")
        return Response(200, {}, b"x" * int(self.link.rate(self.c.count)))

    def run(self, checks: int, *, errors_per_check: int = 0, starved: bool = False) -> None:
        for _ in range(checks):
            for second in range(int(CHECK)):
                if second == 1:
                    self.errors = errors_per_check
                try:
                    self.client.content(URL)
                except Exception:
                    pass
                self.clock.now += 1.0
                self.c.tick(starved=starved)
            self.counts.append(self.c.count)


def test_ramps_up_while_throughput_grows_and_stops_at_the_knee():
    s = Sim(Link(per_conn=100_000, capacity=700_000))  # the knee at 7 connections
    s.run(60)
    assert s.counts[:4] == [5, 6, 7, 8]  # one more per check while each step paid
    assert max(s.counts) == 8            # 8 gave nothing: never further
    steady = s.counts[4:]
    assert steady.count(7) >= len(steady) * 5 // 6  # back to 7 and held there
    # the re-probe comes only after a hold of `hold_checks` checks, not every check
    assert all(a != b for a, b in zip(steady, steady[1:]) if a == 8)
    assert sum(1 for x in steady if x == 8) <= len(steady) // 6 + 1


def test_stops_at_the_knee_when_more_connections_slow_the_link():
    s = Sim(Link(per_conn=100_000, capacity=500_000, overload=0.2))
    s.run(40)
    assert max(s.counts) == 6 and s.counts[-12:].count(5) >= 10


def test_a_small_gain_is_not_a_reason_to_add_a_connection():
    s = Sim(Link(per_conn=100_000, capacity=420_000), gain_pct=10)  # 4 -> 5 gains 5%
    s.run(3)
    assert s.counts == [5, 4, 4]


def test_halves_on_timeouts_never_below_the_minimum():
    s = Sim(Link(per_conn=100_000, capacity=10_000_000), start=16, high=16)
    s.run(1, errors_per_check=3)
    assert s.c.count == 8
    s.run(1, errors_per_check=3)
    assert s.c.count == 4
    s.run(2, errors_per_check=3)
    assert s.c.count == 2   # download_min
    s.run(1, errors_per_check=2)  # at the threshold, not above it: no cut
    assert s.c.count == 2


def test_after_halving_it_holds_before_probing_again():
    s = Sim(Link(per_conn=100_000, capacity=10_000_000), start=8)
    s.run(1, errors_per_check=5)
    assert s.c.count == 4
    s.run(6)
    assert s.counts[1:] == [4, 4, 4, 4, 4, 5]


def test_slow_down_reply_sets_a_ceiling_the_count_never_reaches_again():
    s = Sim(Link(per_conn=100_000, capacity=10_000_000), start=6)
    s.c.slowdown(6)
    assert s.c.ceiling == 5.5 and s.c.count == 5
    s.c.slowdown(6)  # another reply from a download handed out at 6: the same ceiling
    assert s.c.ceiling == 5.5 and s.c.count == 5
    s.run(30)  # throughput would reward more connections
    assert max(s.counts) == 5
    s.c.slowdown(None)  # (a listing's reply: at the count in effect)
    assert s.c.ceiling == 4.5 and s.c.count == 4
    s.c.slowdown(9)  # ceilings only go down
    assert s.c.ceiling == 4.5 and s.c.count == 4


def test_a_ceiling_wins_over_the_minimum_but_one_connection_always_stays():
    s = Sim(Link(100, 100), start=2, low=2)
    s.c.slowdown(2)
    assert s.c.ceiling == 1.5 and s.c.count == 1
    s.c.slowdown(1)
    assert s.c.ceiling == 0.5 and s.c.count == 1
    s.run(10, errors_per_check=5)
    assert set(s.counts) == {1}


def test_a_ceiling_from_an_earlier_run_caps_the_start():
    s = Sim(Link(100_000, 10_000_000), start=8, ceiling=3.5)
    assert s.c.count == 3 and s.c.ceiling == 3.5
    s.run(10)
    assert max(s.counts) == 3


@pytest.mark.parametrize("start, low, high, want", [(4, 2, 16, 4), (1, 2, 16, 2), (20, 2, 16, 16),
                                                     (4, 6, 8, 6), (12, 2, 8, 8)])
def test_starts_at_download_workers_clamped(start, low, high, want):
    assert Sim(Link(1, 1), start=start, low=low, high=high).c.count == want


def test_adaptive_off_keeps_the_workers_fixed_but_still_measures():
    s = Sim(Link(per_conn=100_000, capacity=10_000_000), adaptive=False, start=3, low=5)
    s.run(2, errors_per_check=10)
    s.c.slowdown(3)
    s.run(5)
    assert set(s.counts) == {3} and s.c.count == 3 and s.c.ceiling is None
    assert s.c.mbps == pytest.approx(0.3, rel=0.02)


def test_intervals_without_enough_work_are_not_judged():
    s = Sim(Link(per_conn=100_000, capacity=10_000_000))
    s.run(4, starved=True)  # the end of a year: workers idle, throughput says nothing
    assert set(s.counts) == {4}
    s.run(1)
    assert s.c.count == 5


def test_begin_discards_a_stale_interval():
    s = Sim(Link(per_conn=100_000, capacity=10_000_000))
    s.run(1)
    assert s.c.count == 5
    s.clock.now += 3600  # an hour of listing, or an outage, with nothing downloaded
    s.c.begin()
    s.run(1)  # judged on its own interval at 5 (a gain over 4), not diluted by the hour
    assert s.c.count == 6


def test_changes_are_logged_with_the_reason_and_rate(caplog):
    caplog.set_level(logging.INFO, logger="crecsearch.downloads")
    s = Sim(Link(per_conn=100_000, capacity=10_000_000), start=6)
    s.run(1)
    s.c.slowdown(7)
    s.run(1, errors_per_check=4)
    text = [r.getMessage() for r in caplog.records if r.levelno == logging.INFO]
    assert any("6 -> 7" in m and "MB/s" in m for m in text)
    assert any("7 -> 6" in m and "slow down" in m and "6.5" in m for m in text)
    assert any("6 -> 3" in m and "4 network errors" in m and "MB/s" in m for m in text)


def test_updates_are_reported_for_status():
    seen = []
    s = Sim(Link(per_conn=100_000, capacity=10_000_000))
    s.c.on_update = lambda c: seen.append((c.count, c.ceiling, round(c.mbps or 0, 2)))
    s.run(1)
    s.c.slowdown(5)
    assert seen[0] == (5, None, 0.4) and seen[-1] == (4, 4.5, 0.4)
