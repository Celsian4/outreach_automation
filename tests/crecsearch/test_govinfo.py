from __future__ import annotations

from datetime import date

import pytest

from crecsearch.govinfo import GovInfo, GovInfoError, Response
from tests.crecsearch.fakes import FakeClock, FakeTransport, ok, page


def test_published_follows_offsetmark_pages():
    t = FakeTransport({"/published/1873-01-01/1873-12-31": [page(["CRECB-1873-pt1"], next="AAA"), page(["CRECB-1873-pt2"])]})
    ids = [p["packageId"] for p in GovInfo("k", transport=t).published("CRECB", date(1873, 1, 1), date(1873, 12, 31))]
    assert ids == ["CRECB-1873-pt1", "CRECB-1873-pt2"]
    assert t.calls[0][1]["offsetMark"] == "*" and t.calls[1][1]["offsetMark"] == "AAA"
    assert t.calls[0][1]["pageSize"] == 1000 and t.calls[0][1]["collection"] == "CRECB"


def test_granules_follow_offsetmark_pages():
    t = FakeTransport({"/packages/P/granules": [page(["g1"], next="B", key="granules"), page(["g2"], key="granules")]})
    ids = [g["granuleId"] for g in GovInfo("k", transport=t).granules("P")]
    assert ids == ["g1", "g2"]
    assert t.calls[1][1]["offsetMark"] == "B" and t.calls[0][1]["pageSize"] == 1000


def test_key_sent_as_header_not_in_url():
    t = FakeTransport({"/packages/X/summary": ok({"a": 1})})
    GovInfo("secret", transport=t).summary("X")
    url, params, headers = t.calls[0]
    assert headers["X-Api-Key"] == "secret"
    assert "secret" not in url and "api_key" not in params and "secret" not in params.values()


def test_summary_of_granule_and_content():
    t = FakeTransport({"/packages/P/granules/G/summary": ok({"g": 1}),
                       "/content/x.htm": Response(200, {}, b"<html>")})
    g = GovInfo("k", transport=t)
    assert g.summary("P", "G") == {"g": 1}
    assert g.content("https://api.govinfo.gov/content/x.htm") == b"<html>"


def test_429_waits_retry_after_then_succeeds():
    sleeps = []
    t = FakeTransport({"/packages/X/summary": [Response(429, {"Retry-After": "7"}, b""), ok({"a": 1})]})
    assert GovInfo("k", transport=t, sleep=sleeps.append).summary("X") == {"a": 1}
    assert 7 in sleeps


def test_503_zip_pending_retries_and_gives_up_after_5():
    sleeps = []
    t = FakeTransport({"/packages/X/summary": [Response(503, {}, b"")] * 6})
    with pytest.raises(GovInfoError) as e:
        GovInfo("k", transport=t, sleep=sleeps.append).summary("X")
    assert e.value.status == 503
    assert len(t.calls) == 6
    assert [s for s in sleeps if s >= 1][:5] == [1, 2, 4, 8, 16]


def test_network_error_retried_then_succeeds():
    calls = {"n": 0}

    def flaky(url, params, headers=None):
        calls["n"] += 1
        if calls["n"] == 1:
            raise ConnectionError("boom")
        return ok({"a": 1})

    assert GovInfo("k", transport=flaky, sleep=lambda s: None).summary("X") == {"a": 1}


def test_client_error_not_retried():
    t = FakeTransport({})
    with pytest.raises(GovInfoError) as e:
        GovInfo("k", transport=t, sleep=lambda s: None).summary("X")
    assert e.value.status == 404 and len(t.calls) == 1


def test_rate_share_caps_requests_per_second():
    # 80% of 40/s = 32: the 33rd request inside one second sleeps until the window frees
    c = FakeClock()
    t = FakeTransport({"/packages/X/summary": ok({})})
    g = GovInfo("k", transport=t, clock=c, sleep=c.sleep)
    for _ in range(32):
        g.summary("X")
    assert c.sleeps == []
    g.summary("X")
    assert c.sleeps and 0 < sum(c.sleeps) <= 1.0 + 1e-6


def test_rate_share_caps_requests_per_minute():
    # 80% of 1,200/min = 960
    c = FakeClock()
    t = FakeTransport({"/packages/X/summary": ok({})})
    g = GovInfo("k", transport=t, clock=c, sleep=c.sleep)
    for _ in range(961):
        g.summary("X")
    assert c.now - 1000.0 >= 60 * (1 - 1e-6) - 30  # spread out, not all in one second
    assert max(c.sleeps) > 0
