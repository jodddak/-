"""2026-12-21: 금·토 소재 실적이 빠진 채 월요일엔 '어제'만 다시 받아, 소재별 성과 메타 광고비가 절반으로 나왔다.
최근 8일 중 모자란 날을 찾아 그날부터 다시 받는지 본다."""
import os
import sys
import unittest
from datetime import date, timedelta
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import pandas as pd  # noqa: E402
import app  # noqa: E402


def _rows(days_costs, channel="메타"):
    return pd.DataFrame([{"report_date": d.isoformat(), "channel": channel, "cost_incl_vat": c}
                         for d, c in days_costs])


class ShortDays(unittest.TestCase):
    def test_weekend_gap_found(self):
        days = [date(2026, 12, 20) - timedelta(days=i) for i in range(8)]
        spend = _rows([(date(2026, 12, d), 270_000) for d in (17, 18, 19, 20)])
        cre = _rows([(date(2026, 12, d), 270_000) for d in (17, 20)])
        self.assertEqual(app._creative_short_days(cre, spend, "메타", days),
                         [date(2026, 12, 18), date(2026, 12, 19)])

    def test_small_spend_and_full_days_ignored(self):
        days = [date(2026, 12, 20) - timedelta(days=i) for i in range(8)]
        spend = _rows([(date(2026, 12, 19), 5_000), (date(2026, 12, 20), 100_000)])
        cre = _rows([(date(2026, 12, 20), 99_000)])                 # 1% 모자람 → 괜찮음
        self.assertEqual(app._creative_short_days(cre, spend, "메타", days), [])

    def test_auto_resync_starts_from_first_gap(self):
        spend = _rows([(date(2026, 12, d), 270_000) for d in (17, 18, 19, 20)])
        cre = _rows([(date(2026, 12, d), 270_000) for d in (17, 20)])
        started = {}

        def fake_bg(key, fn, tables, min_gap=1800):
            started["fn"] = fn
            return True

        def fake_sync(existing, only=None, start=None, end=None, **k):
            started["args"] = (tuple(only), start, end)
            return 0, {}, {}
        with mock.patch.object(app, "_bg_start", fake_bg), \
                mock.patch.object(app, "sync_ad_creative", fake_sync), \
                mock.patch.object(app, "kst_today", lambda: date(2026, 12, 21)), \
                mock.patch.object(app.st, "session_state", {}):
            app._auto_resync_creative_media(cre, spend)
            started["fn"]()
        self.assertEqual(started["args"], (("메타",), date(2026, 12, 18), date(2026, 12, 20)))


if __name__ == "__main__":
    unittest.main()


class MetaPerAccountStart(unittest.TestCase):
    def test_stale_account_does_not_drag_main_account(self):
        calls = []

        def fake_meta(s, e, channels=None):
            calls.append((tuple(channels), s, e))
            return pd.DataFrame()
        ex = pd.DataFrame([
            {"channel": "메타", "report_date": "2026-12-20"},
            {"channel": app.META_EXT_CHANNEL, "report_date": "2026-10-08"},
            {"channel": app.META_ZERO_CHANNEL, "report_date": "2026-12-20"},
        ])
        with mock.patch.object(app, "fetch_meta_creative", fake_meta), \
                mock.patch.object(app, "AD_CREATIVE_FETCHERS", [("메타", fake_meta)]), \
                mock.patch.object(app, "kst_today", lambda: date(2026, 12, 21)):
            app.sync_ad_creative(ex, unlimited=True)
        starts = {c[0][0]: c[1] for c in calls}
        self.assertEqual(starts["메타"], date(2026, 12, 13))          # 자사몰은 자기 날짜 − 7일
        self.assertEqual(starts[app.META_EXT_CHANNEL], date(2026, 10, 1))
        self.assertEqual(starts[app.META_ZERO_CHANNEL], date(2026, 12, 13))

    def test_explicit_start_keeps_single_call(self):
        calls = []

        def fake_meta(s, e, channels=None):
            calls.append((channels, s, e))
            return pd.DataFrame()
        with mock.patch.object(app, "AD_CREATIVE_FETCHERS", [("메타", fake_meta)]):
            app.sync_ad_creative(pd.DataFrame(), unlimited=True,
                                 start=date(2026, 12, 18), end=date(2026, 12, 20))
        self.assertEqual(calls, [(None, date(2026, 12, 18), date(2026, 12, 20))])
