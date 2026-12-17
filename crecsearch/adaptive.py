"""Adaptive download concurrency: how many units the indexer downloads at once.

Additive increase, multiplicative decrease, judged on throughput (no network code here: the
GovInfo client counts the bytes and errors, `traffic()`, and notes govinfo's slow-down replies).

- Every `check_seconds` the bytes received per second over the interval are measured. When
  not probing, that rate is the baseline and one more download is allowed (a probe). At the
  next check, a rate more than `gain_pct` above the baseline keeps the step and probes again;
  otherwise the count steps back and holds for `hold_checks` checks before probing again.
- More than `error_threshold` network errors (timeouts, connection errors) in an interval
  halve the count (never below the minimum), then hold.
- A slow-down reply (429, or 503 with Retry-After) from a download handed out at count N sets
  a ceiling of N - 0.5 for the run (and later runs: the indexer keeps it in progress.db): the
  count never again reaches N. Ceilings only go down; the count drops to at most the ceiling.
  A ceiling wins over the minimum, but one download always stays.
- An interval in which workers ran out of units to download (`tick(starved=True)`), or that
  `begin()` cut short (a listing, an outage wait), is not judged.
- With `adaptive` off the count stays `start` (download_workers); throughput is still measured
  for status.

Only the indexer's download thread calls this, between hand-outs: a change never cancels a
download in flight, it only changes how many are handed out from then on.
"""
from __future__ import annotations

import logging
import math
from typing import Callable

log = logging.getLogger("crecsearch.downloads")


class Concurrency:
    def __init__(self, *, start: int, low: int, high: int, adaptive: bool, check_seconds: float,
                 gain_pct: float, error_threshold: int, hold_checks: int,
                 ceiling: float | None, traffic: Callable[[], tuple[int, int]],
                 clock: Callable[[], float],
                 on_update: Callable[["Concurrency"], None] | None = None):
        self.adaptive = adaptive
        self.low, self.high = low, high
        self.check_seconds = float(check_seconds)
        self.gain = gain_pct / 100.0
        self.error_threshold = error_threshold
        self.hold_checks = hold_checks
        self.ceiling = ceiling if adaptive else None
        self.traffic, self.clock = traffic, clock
        self.on_update = on_update
        self.mbps: float | None = None  # bytes per second over the last check, in MB/s
        self.count = start if not adaptive else min(max(start, self.floor), self.cap)
        self.base: float | None = None  # bytes/s at the count before the probe
        self.probing = False
        self.hold = 0
        self.begin()

    # ---- limits ------------------------------------------------------------------------
    @property
    def cap(self) -> int:
        """The most downloads at once now: download_max, under the ceiling (at least 1)."""
        if self.ceiling is None:
            return max(1, self.high)
        return max(1, min(self.high, math.floor(self.ceiling)))

    @property
    def floor(self) -> int:
        return max(1, min(self.low, self.cap))

    # ---- measuring ---------------------------------------------------------------------
    def begin(self) -> None:
        """Start a fresh interval (the time since the last check is not judged)."""
        self.started = self.clock()
        self.bytes0, self.errors0 = self.traffic()
        self.starved = False

    def tick(self, starved: bool = False) -> None:
        """Called between hand-outs; at the end of an interval, judge it."""
        if starved:
            self.starved = True
        now = self.clock()
        elapsed = now - self.started
        if elapsed < self.check_seconds:
            return
        total, errors = self.traffic()
        rate = (total - self.bytes0) / elapsed if elapsed > 0 else 0.0
        errors -= self.errors0
        starved = self.starved
        self.mbps = rate / 1e6
        self.begin()
        if self.adaptive:
            self._judge(rate, errors, starved)
        self._update()

    def _judge(self, rate: float, errors: int, starved: bool) -> None:
        if errors > self.error_threshold:
            self.probing, self.base, self.hold = False, None, self.hold_checks
            new = max(self.floor, self.count // 2)
            if new != self.count:
                self._change(new, f"{errors} network errors in {self.check_seconds:.0f} s "
                                  f"at {self.mbps:.2f} MB/s")
            return
        if starved:
            return  # workers were idle for want of units: the rate says nothing
        if self.probing:
            if rate > self.base * (1 + self.gain):
                self.base = rate
                if self.count < self.cap:
                    self._change(self.count + 1, f"throughput rose to {self.mbps:.2f} MB/s")
                else:
                    self.probing = False
            else:
                self.probing, self.base, self.hold = False, None, self.hold_checks
                self._change(max(self.floor, self.count - 1),
                             f"no gain from the last step ({self.mbps:.2f} MB/s); holding")
            return
        if self.hold > 0:
            self.hold -= 1
            return
        if self.count < self.cap:
            self.base, self.probing = rate, True
            self._change(self.count + 1, f"probing for more throughput (now {self.mbps:.2f} MB/s)")

    def slowdown(self, at: int | None) -> None:
        """govinfo asked to slow down a download handed out at `at` at once (None: the count
        in effect now)."""
        if not self.adaptive:
            return
        at = self.count if at is None else at
        ceiling = at - 0.5
        if self.ceiling is not None and ceiling >= self.ceiling:
            return  # (ceilings only go down)
        self.ceiling = ceiling
        self.probing, self.base, self.hold = False, None, self.hold_checks
        if self.count > self.cap:
            rate = f"{self.mbps:.2f} MB/s" if self.mbps is not None else "no MB/s measured yet"
            self._change(self.cap, f"govinfo asked to slow down at {at} at once: ceiling "
                                   f"{ceiling:g} ({rate})")
        else:
            log.info("downloads at once: %d (govinfo asked to slow down at %d at once: ceiling %g)",
                     self.count, at, ceiling)
            self._update()

    def _change(self, new: int, reason: str) -> None:
        old, self.count = self.count, new
        log.info("downloads at once: %d -> %d (%s)", old, new, reason)
        self._update()

    def _update(self) -> None:
        if self.on_update is not None:
            self.on_update(self)

    def state(self) -> dict:
        return {"workers": self.count, "ceiling": self.ceiling,
                "mbps": None if self.mbps is None else round(self.mbps, 3),
                "adaptive": self.adaptive}
