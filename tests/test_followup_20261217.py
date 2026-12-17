"""후속 배치(2026-12-17) 테스트 — ROAS 계산 불가 표시, sign_up 이중 발화 경고, 아침 메일 부분 데이터.
실행: python -m unittest discover -s tests -v
"""
import os
import sys
import unittest
from datetime import date, timedelta
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
import app  # noqa: E402
import daily_report  # noqa: E402

NA = app.ROAS_NA_TEXT


class _Patch:
    def __init__(self, obj, **kv):
        self.obj, self.kv, self.old = obj, kv, {}

    def __enter__(self):
        for k, v in self.kv.items():
            self.old[k] = getattr(self.obj, k)
            setattr(self.obj, k, v)
        return self

    def __exit__(self, *e):
        for k, v in self.old.items():
            setattr(self.obj, k, v)


# ── ① ROAS: 광고비 0·매출>0 → NaN(화면 —) ───────────────────────────────
class RoasUndefined(unittest.TestCase):
    def _df(self):
        return pd.DataFrame([
            {"channel": "카카오톡 플친", "impressions": 100, "clicks": 10, "cost_incl_vat": 0.0,
             "cost_excl_vat": 0.0, "conversions": 5, "revenue": 1234000.0, "ga_revenue": 980000.0},
            {"channel": "메타", "impressions": 1000, "clicks": 50, "cost_incl_vat": 1100000.0,
             "cost_excl_vat": 1000000.0, "conversions": 20, "revenue": 4400000.0, "ga_revenue": 3300000.0},
            {"channel": "미집행", "impressions": 0, "clicks": 0, "cost_incl_vat": 0.0,
             "cost_excl_vat": 0.0, "conversions": 0, "revenue": 0.0, "ga_revenue": 0.0}])

    def test_internal_value_and_display(self):
        k = app.add_kpis(self._df())
        self.assertTrue(pd.isna(k.loc[0, "roas"]) and pd.isna(k.loc[0, "ga_roas"]))   # 문자열이 아니라 NaN
        self.assertAlmostEqual(k.loc[1, "roas"], 400.0)
        self.assertAlmostEqual(k.loc[1, "ga_roas"], 300.0)
        self.assertEqual(float(k.loc[2, "roas"]), 0.0)                               # 둘 다 0이면 0%
        show = app.format_display(k[["roas", "ga_roas"]])
        self.assertEqual(list(show["roas"]), [NA, "400%", "0%"])
        self.assertEqual(list(show["ga_roas"]), [NA, "300%", "0%"])

    def test_no_nan_text_leaks(self):
        k = app.add_kpis(self._df())
        self.assertEqual(list(k["roas"].map(app.roas_txt)), [NA, "400%", "0%"])      # 차트 라벨
        self.assertEqual(app._ops_fmt_pp(float("nan")), NA)
        self.assertNotIn("nan", app._ops_kpi_status(float("nan")).lower())
        tot = app.build_total_row(self._df().iloc[[0]], ["roas", "ga_roas"], "channel")
        self.assertEqual((tot["roas"], tot["ga_roas"]), (NA, NA))                    # TOTAL 행
        tot2 = app.build_total_row(self._df(), ["roas"], "channel")
        self.assertEqual(tot2["roas"], "512%")                                       # 평균은 총매출÷총광고비 그대로
        d = pd.DataFrame([{"k": "a", "roas": 300.0}, {"k": "b", "roas": float("nan")}])
        row = app.pct_change_row(d, 1, ["roas"], "k")
        self.assertEqual(row["roas"], "-")                                           # 증감 행에 nan% 없음
        shown = []
        with _Patch(app.st, columns=lambda n: [type("C", (), {"metric": lambda self, *a, **kw: shown.append(a)})()
                                               for _ in range(n)]):
            app.kpi_cards(self._df().iloc[[0]])
        self.assertEqual(shown[3][1], NA)                                            # KPI 카드

    def test_scalar_helper(self):
        self.assertTrue(np.isnan(app.roas_pct(100, 0)))
        self.assertEqual(app.roas_pct(0, 0), 0.0)
        self.assertAlmostEqual(app.roas_pct(300, 100), 300.0)
        self.assertEqual(app.roas_txt(None), NA)
        self.assertEqual(app.roas_txt(123.4, ",.1f"), "123.4%")


# ── ② sign_up 이중 발화 경고 ──────────────────────────────────────────
class SignupDoubleFire(unittest.TestCase):
    def tearDown(self):
        app._ga4_signup_event_counts.clear()

    def _run(self, counts, events="회원가입_신규,sign_up", fail=False):
        def _cnt(s, e):
            if fail:
                raise RuntimeError("quota")
            return counts
        with _Patch(app, _ga4_signup_events=lambda: [x for x in events.split(",") if x],
                    _ga4_signup_event_counts=_cnt):
            return app.ga_signup_double_fire(date(2026, 12, 1), date(2026, 12, 16))

    def test_only_one_event_fires(self):
        self.assertEqual(self._run({"회원가입_신규": 1896.0}), [])                     # 지금 상황 — 경고 없음

    def test_both_fire_warns(self):
        got = self._run({"회원가입_신규": 1896.0, "sign_up": 120.0})
        self.assertEqual(got, [("회원가입_신규", 1896.0), ("sign_up", 120.0)])
        msg = app.ga_signup_double_notice(got)
        self.assertIn("확인 필요", msg)
        self.assertIn("확정은 아닙니다", msg)                                         # 이중 계상 단정 금지
        self.assertIn("1,896건", msg)

    def test_single_configured_event_or_failure(self):
        self.assertEqual(self._run({"회원가입_신규": 5.0, "sign_up": 5.0}, events="회원가입_신규"), [])
        self.assertEqual(self._run({}, fail=True), [])                               # 조회 실패는 조용히 건너뜀


# ── ③ 아침 메일 부분 데이터 ───────────────────────────────────────────
class _Q:
    def __init__(self, db):
        self.db, self.lo, self.hi, self.cnt = db, 0, 0, None

    def select(self, *a, count=None):
        self.cnt = count
        return self

    def gte(self, *a):
        return self

    def order(self, *a):
        return self

    def range(self, lo, hi):
        self.lo, self.hi = lo, hi
        return self

    def execute(self):
        if self.db.fail_lo is not None and self.lo == self.db.fail_lo:
            raise RuntimeError("timeout (테스트)")

        class R:
            pass
        r = R()
        r.data = [dict(x) for x in self.db.rows[self.lo:self.hi + 1]]
        r.count = len(self.db.rows) if self.cnt else None
        return r


class _DB:
    def __init__(self, n, fail_lo=None):
        base = date(2026, 12, 1)
        self.rows = [{"report_date": str(base + timedelta(days=i // 100)), "channel": f"c{i % 100}",
                      "source": "api", "cost_incl_vat": 1.0} for i in range(n)]
        self.fail_lo = fail_lo

    def table(self, name):
        return _Q(self)


class MailPartial(unittest.TestCase):
    def setUp(self):
        daily_report.PARTIAL_LOADS.clear()

    tearDown = setUp

    def test_complete_load(self):
        with mock.patch("time.sleep", lambda *_: None):
            df = daily_report.load_table(_DB(2500), "ad_spend_daily", None, ["report_date", "channel", "source"])
        self.assertEqual(len(df), 2500)
        self.assertEqual(daily_report.partial_note(), "")

    def test_page_failure_is_partial(self):
        with mock.patch("time.sleep", lambda *_: None):
            df = daily_report.load_table(_DB(2500, fail_lo=1000), "ad_spend_daily", None,
                                         ["report_date", "channel", "source"])
        self.assertEqual(len(df), 1000)                                               # 받은 만큼은 돌려준다
        self.assertEqual(daily_report.PARTIAL_LOADS["ad_spend_daily"]["total"], 2500)
        note = daily_report.partial_note()
        self.assertIn("부분 데이터", note)
        self.assertIn("ad_spend_daily 1,000/2,500행", note)

    def test_two_stage_and_hold(self):
        self.assertTrue(daily_report.wait_for_next_try(True, False, 9))                # 예약·마감 전 → 보류
        self.assertFalse(daily_report.wait_for_next_try(True, False, 13))              # 마감 후 → 표기해 발송
        self.assertFalse(daily_report.wait_for_next_try(False, False, 9))              # 손으로 돌림 → 발송
        items = [{"tag": "증액 검토", "cls": "up", "media": "메타", "text": "ROAS 400%"},
                 {"tag": "감액·점검", "cls": "down", "media": "구글", "text": "ROAS 50%"},
                 {"tag": "판단 제외", "cls": "skip", "media": "외부몰", "text": "x"}]
        head, out = daily_report.hold_actions_for_partial("메타를 늘리세요.", items)
        self.assertIn("판단 보류", head)
        self.assertEqual([i["cls"] for i in out], ["hold", "hold", "skip"])
        self.assertTrue(all("판단 보류" in i["tag"] for i in out[:2]))
