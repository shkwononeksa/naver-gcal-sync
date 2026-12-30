"""재시도와 누락 방지 테스트 (네트워크 없이 실행):  python -m unittest discover -s tests"""
import datetime as dt
import sys
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import naver2gcal as n2g  # noqa: E402

A = dt.datetime(2026, 1, 1, tzinfo=dt.timezone.utc)
ICS = "BEGIN:VCALENDAR\nVERSION:2.0\nBEGIN:VEVENT\nUID:%s\nEND:VEVENT\nEND:VCALENDAR\n"


class FakeCal:
    """목록 n건을 주고, 본문 요청에서 drop 은 빼고 gone 은 404 로 답한다."""
    url = "https://example.com/cal/"

    def __init__(self, n, drop=(), gone=(), status=207):
        self.n, self.drop, self.gone, self.status, self.calls = n, drop, gone, status, 0
        self.client = self

    def report(self, url, body, depth):
        self.calls += 1
        root = etree.fromstring(body.encode())
        hrefs = [h.text for h in root.iter("{DAV:}href")]
        listing = not hrefs
        hrefs = hrefs or [f"/cal/{i}&.ics" for i in range(self.n)]
        ms = etree.Element("{DAV:}multistatus")
        for h in hrefs:
            if not listing and h in self.drop:
                continue
            r = etree.SubElement(ms, "{DAV:}response")
            etree.SubElement(r, "{DAV:}href").text = h
            if not listing and h in self.gone:
                etree.SubElement(r, "{DAV:}status").text = "HTTP/1.1 404 Not Found"
            elif not listing:
                etree.SubElement(r, "{urn:ietf:params:xml:ns:caldav}calendar-data").text = ICS % h
        return SimpleNamespace(status=self.status, tree=ms)


class FetchTest(unittest.TestCase):
    def fetch(self, cal):
        return n2g.fetch_naver_raw(cal, A, A + dt.timedelta(days=9), "range")

    def test_batches(self):
        cal = FakeCal(120)
        self.assertEqual(len(self.fetch(cal)), 120)
        self.assertEqual(cal.calls, 4)

    def test_empty(self):
        self.assertEqual(self.fetch(FakeCal(0)), [])

    def test_missing_item_is_an_error(self):
        with self.assertRaises(n2g.FetchIncomplete):
            self.fetch(FakeCal(5, drop=["/cal/2&.ics"]))

    def test_deleted_meanwhile_is_ok(self):
        self.assertEqual(len(self.fetch(FakeCal(5, gone=["/cal/2&.ics"]))), 4)

    def test_bad_status(self):
        with self.assertRaises(n2g.FetchIncomplete):
            self.fetch(FakeCal(5, status=500))


@mock.patch.object(n2g.time, "sleep")
class RetryTest(unittest.TestCase):
    def test_recovers(self, sleep):
        fn = mock.Mock(side_effect=[ConnectionError(), SystemExit("연결 실패"), "ok"])
        self.assertEqual(n2g.with_retry(fn, "t"), "ok")
        self.assertEqual(sleep.call_count, 2)

    def test_gives_up(self, sleep):
        fn = mock.Mock(side_effect=ConnectionError())
        with self.assertRaises(ConnectionError):
            n2g.with_retry(fn, "t")
        self.assertEqual(fn.call_count, 3)

    def test_auth_error_not_retried(self, sleep):
        fn = mock.Mock(side_effect=SystemExit("인증 실패(401). ..."))
        with self.assertRaises(SystemExit):
            n2g.with_retry(fn, "t")
        self.assertEqual(fn.call_count, 1)


class ErrorKindTest(unittest.TestCase):
    def test_kinds(self):
        try:
            raise SystemExit("연결 실패") from ConnectionError("x")
        except SystemExit as e:
            self.assertEqual(n2g._error_kind(e), "ConnectionError")
        self.assertEqual(n2g._error_kind(n2g.FetchIncomplete("x", 503)), "FetchIncomplete/503")
        self.assertEqual(n2g._error_kind(n2g.FetchIncomplete("x")), "FetchIncomplete")


if __name__ == "__main__":
    unittest.main()
