from __future__ import annotations

from datetime import date

import pytest

from crecsearch.govinfo import RETRY_AFTER_MAX, GovInfo, GovInfoError, Response, Stopped
from crecsearch.testing.fakes import FakeClock, FakeTransport, ok, page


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


def _fire(n):
    c = FakeClock()
    t = FakeTransport({"/packages/X/summary": ok({})})
    g = GovInfo("k", transport=t, clock=c, sleep=c.sleep)
    start = c.now
    for _ in range(n):
        g.summary("X")
    return c.now - start


def test_rate_share_caps_requests_per_minute():
    # 80% of 1,200/min = 960; the per-second window alone would finish 961 requests in ~30 s
    assert _fire(960) < 60
    assert _fire(961) >= 60 - 1e-6


def test_rate_share_caps_requests_per_hour():
    # 80% of 36,000/h = 28,800; the minute window alone would finish 28,801 requests in ~30 min
    assert _fire(28800) < 3600
    assert _fire(28801) >= 3600 - 1e-6


def test_next_page_without_offsetmark_raises():
    bad = ok({"packages": [{"packageId": "P"}], "nextPage": "https://api.govinfo.gov/x?pageSize=1000"})
    t = FakeTransport({"/published/2000-01-01/2000-12-31": [bad]})
    with pytest.raises(GovInfoError):
        list(GovInfo("k", transport=t).published("CRECB", date(2000, 1, 1), date(2000, 12, 31)))


def test_retry_after_is_capped_at_300_seconds():
    sleeps = []
    t = FakeTransport({"/packages/X/summary": [Response(429, {"Retry-After": "86400"}, b""), ok({"a": 1})]})
    assert GovInfo("k", transport=t, sleep=sleeps.append).summary("X") == {"a": 1}
    assert RETRY_AFTER_MAX == 300 and max(sleeps) == 300


def test_failure_after_retries_is_transient_client_error_is_not():
    t = FakeTransport({"/packages/X/summary": [Response(500, {}, b"")] * 6})
    with pytest.raises(GovInfoError) as e:
        GovInfo("k", transport=t, sleep=lambda s: None).summary("X")
    assert e.value.transient and e.value.status == 500

    def down(url, params, headers=None):
        raise ConnectionError("no route")
    with pytest.raises(GovInfoError) as e:
        GovInfo("k", transport=down, sleep=lambda s: None).summary("X")
    assert e.value.transient and e.value.status == 0
    with pytest.raises(GovInfoError) as e:
        GovInfo("k", transport=FakeTransport({}), sleep=lambda s: None).summary("X")
    assert not e.value.transient and e.value.status == 404


def test_should_stop_interrupts_a_retry_wait():
    c = FakeClock()
    t = FakeTransport({"/packages/X/summary": [Response(503, {"Retry-After": "300"}, b"")] * 6})
    g = GovInfo("k", transport=t, clock=c, sleep=c.sleep, should_stop=lambda: len(c.sleeps) >= 3)
    with pytest.raises(Stopped):
        g.summary("X")
    assert len(t.calls) == 1            # stopped inside the first wait, not after it
    assert sum(c.sleeps) <= 3           # the wait is taken in short steps, checked between


def test_should_stop_interrupts_a_rate_limit_wait():
    c = FakeClock()
    t = FakeTransport({"/packages/X/summary": ok({})})
    flag = [False]
    g = GovInfo("k", transport=t, clock=c, sleep=c.sleep, should_stop=lambda: flag[0])
    for _ in range(32):
        g.summary("X")
    flag[0] = True
    with pytest.raises(Stopped):
        g.summary("X")
    assert len(t.calls) == 32 and c.sleeps == []


def test_stopped_is_not_a_govinfo_error():
    assert not issubclass(Stopped, GovInfoError)


def test_load_key_prefers_env_then_file_then_none(tmp_path):
    from crecsearch.govinfo import load_key
    f = tmp_path / "key"
    f.write_text("filekey\nsecond\n")
    assert load_key({"GOVINFO_API_KEY": " abc "}, f) == "abc"
    assert load_key({}, f) == "filekey"
    assert load_key({}, tmp_path / "none") is None
    f.write_text("")
    assert load_key({}, f) is None


def test_repeated_offsetmark_raises_instead_of_looping():
    # M3: govinfo answering the same nextPage again would page forever
    t = FakeTransport({"/published/2000-01-01/2000-12-31": [page(["A"], next="M"), page(["B"], next="M")]})
    with pytest.raises(GovInfoError, match="repeated"):
        list(GovInfo("k", transport=t).published("CRECB", date(2000, 1, 1), date(2000, 12, 31)))
    assert len(t.calls) == 2


class _Hosts:
    """A transport answering by full URL (host included)."""

    def __init__(self, routes):
        self.routes = routes
        self.calls = []

    def __call__(self, url, params, headers=None):
        self.calls.append((url, dict(headers or {})))
        return self.routes.get(url, Response(404, {}, b""))


def test_key_sent_only_to_api_govinfo_gov():
    # M4: a content link on another host never gets the key, nor does a redirect off api.govinfo.gov
    t = _Hosts({
        "https://www.govinfo.gov/content/pkg/P/pdf/G.pdf": Response(200, {}, b"pdf"),
        "https://api.govinfo.gov/packages/P/granules/G/pdf":
            Response(302, {"Location": "https://cdn.example.net/G.pdf?sig=1"}, b""),
        "https://cdn.example.net/G.pdf?sig=1": Response(200, {}, b"cdn pdf"),
        "https://api.govinfo.gov/packages/P/htm":
            Response(301, {"location": "/packages/P/htm2"}, b""),
        "https://api.govinfo.gov/packages/P/htm2": Response(200, {}, b"htm"),
        "http://api.govinfo.gov/plain": Response(200, {}, b"x"),
    })
    g = GovInfo("secret", transport=t)
    assert g.content("https://www.govinfo.gov/content/pkg/P/pdf/G.pdf") == b"pdf"
    assert g.content("https://api.govinfo.gov/packages/P/granules/G/pdf") == b"cdn pdf"
    assert g.content("https://api.govinfo.gov/packages/P/htm") == b"htm"
    assert g.content("http://api.govinfo.gov/plain") == b"x"  # never over plain http
    keyed = {url for url, headers in t.calls if "X-Api-Key" in headers}
    assert keyed == {"https://api.govinfo.gov/packages/P/granules/G/pdf",
                     "https://api.govinfo.gov/packages/P/htm", "https://api.govinfo.gov/packages/P/htm2"}


def test_redirect_loop_is_an_error():
    t = _Hosts({"https://api.govinfo.gov/a": Response(302, {"Location": "https://api.govinfo.gov/a"}, b"")})
    with pytest.raises(GovInfoError, match="redirect"):
        GovInfo("k", transport=t).content("https://api.govinfo.gov/a")


def test_non_json_answer_is_a_govinfo_error():
    # M15: a 200 that isn't JSON (an HTML error page) is a GovInfoError, not a JSONDecodeError
    t = FakeTransport({"/packages/X/summary": Response(200, {}, b"<html>busy</html>")})
    with pytest.raises(GovInfoError, match="not JSON"):
        GovInfo("k", transport=t).summary("X")


def test_rate_limit_holds_across_threads(monkeypatch):
    """Several download workers share one client: its sliding windows are never overrun."""
    import threading
    import time

    from crecsearch import govinfo
    monkeypatch.setattr(govinfo, "LIMITS", ((0.3, 5),))  # 80%: 4 requests per 0.3 s
    stamps = []
    lock = threading.Lock()

    def transport(url, params, headers=None):
        with lock:
            stamps.append(time.monotonic())
        return ok({})

    from collections import deque

    class SlowDeque(deque):  # a thread switch between reading a window and recording a request
        def __len__(self):
            n = super().__len__()
            time.sleep(0.002)
            return n
    g = GovInfo("k", transport=transport)
    g._windows = [(w, cap, SlowDeque()) for w, cap, _ in g._windows]
    threads = [threading.Thread(target=lambda: [g.summary("X") for _ in range(4)])
               for _ in range(4)]
    for t in threads:
        t.start()
    for t in threads:
        t.join(20)
    assert len(stamps) == 16
    stamps.sort()
    assert all(stamps[i + 4] - stamps[i] >= 0.3 - 0.01 for i in range(len(stamps) - 4)), stamps


# ---- traffic, for adaptive download concurrency ------------------------------------------------
def test_traffic_counts_bytes_received_and_network_errors():
    calls = [0]

    def t(url, params, headers=None):
        calls[0] += 1
        if calls[0] in (1, 2):
            raise ConnectionError("reset")
        if calls[0] == 3:
            return Response(500, {}, b"oops")
        return Response(200, {}, b"0123456789")
    g = GovInfo("k", transport=t, sleep=lambda s: None)
    assert g.traffic() == (0, 0)
    assert g.content("https://api.govinfo.gov/content/x.htm") == b"0123456789"
    # every answer's bytes count (the 500's too); network errors (status 0) are counted apart
    assert g.traffic() == (14, 2)


def test_traffic_counter_is_thread_safe():
    import threading
    g = GovInfo("k", transport=lambda url, params, headers=None: Response(200, {}, b"x" * 7),
                rate_share=1.0)
    g._windows = [(1.0, 10 ** 9, g._windows[0][2])]  # no rate-limit waits in this test

    def work():
        for _ in range(200):
            g.content("https://api.govinfo.gov/content/x.htm")
    threads = [threading.Thread(target=work) for _ in range(8)]
    for th in threads:
        th.start()
    for th in threads:
        th.join()
    assert g.traffic() == (8 * 200 * 7, 0)


@pytest.mark.parametrize("reply, slow", [
    (Response(429, {}, b""), True),
    (Response(429, {"Retry-After": "2"}, b""), True),
    (Response(503, {"Retry-After": "2"}, b""), True),
    (Response(503, {}, b""), False),
    (Response(500, {"Retry-After": "2"}, b""), False),
    (Response(502, {}, b""), False),
])
def test_slow_down_replies_are_reported_with_the_requesting_threads_label(reply, slow):
    t = FakeTransport({"/packages/X/summary": [reply, ok({"a": 1})]})
    g = GovInfo("k", transport=t, sleep=lambda s: None)
    g.label(5)
    assert g.summary("X") == {"a": 1}
    assert g.take_slowdowns() == ([5] if slow else [])
    assert g.take_slowdowns() == []  # taken once


def test_slow_down_label_is_per_thread():
    import threading
    t = FakeTransport({"/packages/X/summary": [Response(429, {}, b""), ok({}),
                                               Response(429, {}, b""), ok({})]})
    g = GovInfo("k", transport=t, sleep=lambda s: None)
    g.label(7)
    other = threading.Thread(target=lambda: g.summary("X"))  # no label on that thread
    other.start()
    other.join()
    g.summary("X")
    assert sorted(g.take_slowdowns(), key=str) == [7, None]


def test_httpx_transport_counts_bytes_as_they_arrive(monkeypatch):
    import httpx

    from crecsearch import govinfo
    seen = []

    class Streamed:
        status_code = 200
        headers = {"content-type": "text/html"}

        def iter_bytes(self):
            for chunk in (b"abc", b"defg", b"h"):
                seen.append(("chunk", len(chunk)))
                yield chunk

        def __enter__(self):
            return self

        def __exit__(self, *exc):
            return False
    monkeypatch.setattr(httpx, "stream", lambda *a, **k: Streamed())
    counted = []
    r = govinfo._httpx_transport("https://api.govinfo.gov/content/x.htm", {}, {},
                                 on_bytes=lambda n: (counted.append(n), seen.append(("count", n))))
    assert r.body == b"abcdefgh" and r.status == 200
    assert counted == [3, 4, 1]
    assert seen == [("chunk", 3), ("count", 3), ("chunk", 4), ("count", 4), ("chunk", 1), ("count", 1)]


def test_default_transport_bytes_reach_the_traffic_counter(monkeypatch):
    from crecsearch import govinfo

    def fake(url, params, headers=None, *, on_bytes=None):
        on_bytes(5)
        on_bytes(6)
        return Response(200, {}, b"x" * 11)
    monkeypatch.setattr(govinfo, "_httpx_transport", fake)
    g = GovInfo("k")
    g.content("https://api.govinfo.gov/content/x.htm")
    assert g.traffic() == (11, 0)  # counted as they arrived, not twice


def test_tls_verify_uses_the_system_trust_store_when_available(monkeypatch):
    import ssl
    import sys
    import types

    from crecsearch import govinfo

    made = []

    class Ctx:
        def __init__(self, proto):
            made.append(proto)

    monkeypatch.setattr(govinfo, "_VERIFY", None)
    monkeypatch.setitem(sys.modules, "truststore", types.SimpleNamespace(SSLContext=Ctx))
    assert isinstance(govinfo.tls_verify(), Ctx) and made == [ssl.PROTOCOL_TLS_CLIENT]
    monkeypatch.setattr(govinfo, "_VERIFY", None)
    monkeypatch.setitem(sys.modules, "truststore", None)  # import fails
    assert govinfo.tls_verify() is True


def test_httpx_transport_keeps_a_query_already_in_the_url(monkeypatch):
    # httpx replaces a URL's own query with `params`, even an empty dict (archive.org listings)
    import httpx

    from crecsearch import govinfo
    sent = []

    class Streamed:
        status_code = 200
        headers = {}

        def iter_bytes(self):
            yield b"{}"

        def __enter__(self):
            return self

        def __exit__(self, *exc):
            return False

    def stream(method, url, **kw):
        sent.append(str(httpx.Request(method, url, params=kw.get("params")).url))
        return Streamed()
    monkeypatch.setattr(httpx, "stream", stream)
    govinfo._httpx_transport("https://archive.org/advancedsearch.php?q=collection%3Ax&output=json", {}, {})
    govinfo._httpx_transport("https://api.govinfo.gov/collections/CREC?a=1", {"offsetMark": "*"}, {})
    govinfo._httpx_transport("https://api.govinfo.gov/packages", {"pageSize": "100"}, {})
    assert sent[0] == "https://archive.org/advancedsearch.php?q=collection%3Ax&output=json"
    assert "a=1" in sent[1] and "offsetMark=%2A" in sent[1]
    assert sent[2] == "https://api.govinfo.gov/packages?pageSize=100"
