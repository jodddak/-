"""P2 2배치 테스트 — #10 회원가입 수집 실패 표시.

GA4 회원가입 질의(eventName 필터)만 실패하는 상황을 가짜 GA 클라이언트로 흉내 내고,
① 수집 결과에 실패가 실려 나오는지 ② 저장 뒤 실패 날짜가 기록되는지 ③ 화면 줄이 0이 아니라
'수집 실패'를 보이는지 ④ 다시 받아 성공하면 기록이 지워지는지를 본다.
실행: python -m unittest discover -s tests -v   (google-analytics-data 필요 — requirements.txt)
"""
import os
import sys
import unittest
from datetime import date, timedelta

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import pandas as pd  # noqa: E402
import app  # noqa: E402

try:
    import google.analytics.data_v1beta.types  # noqa: F401
    HAS_GA = True
except Exception:  # pragma: no cover
    HAS_GA = False

FAIL = app.GA_SIGNUP_FAIL_LABEL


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


class _V:
    def __init__(self, v):
        self.value = v


class _Row:
    def __init__(self, dims, mets):
        self.dimension_values = [_V(x) for x in dims]
        self.metric_values = [_V(x) for x in mets]


class _Resp:
    def __init__(self, rows):
        self.rows = rows
        self.row_count = len(rows)


class _FakeGA:
    """회원가입 질의(dimension_filter에 eventName)만 실패시킬 수 있는 가짜 GA4 클라이언트."""

    def __init__(self, day: date, fail_signup: bool, creative: bool = False):
        self.day, self.fail, self.creative = day, fail_signup, creative

    def run_report(self, req):
        is_signup = "eventName" in str(getattr(req, "dimension_filter", "") or "")
        d = self.day.strftime("%Y%m%d")
        if is_signup:
            if self.fail:
                raise RuntimeError("429 Exhausted property tokens (테스트)")
            dims = ([d, "meta / cpc", "c", "x", "(not set)", "new"] if self.creative
                    else [d, "meta / cpc", "new"])
            return _Resp([_Row(dims, ["7"])])
        if self.creative:
            return _Resp([_Row([d, "meta / cpc", "c", "x", "(not set)", "new"], ["10", "1", "50000"])])
        return _Resp([_Row([d, "meta / cpc", "new"], ["9", "10", "1", "50000"])])


def _reset_fail_box():
    box = app._ga_signup_fail_box()
    with box["lock"]:
        box["mem"].clear()
        box["dirty"].clear()
        box["live"].clear()
    app._ga_signup_fail_cached.clear()


@unittest.skipUnless(HAS_GA, "google-analytics-data 미설치")
class P10FetchMarksFailure(unittest.TestCase):
    def setUp(self):
        self.day = app.kst_today() - timedelta(days=1)

    def _fetch(self, fail, creative=False):
        f = app.fetch_ga4_creative_daily if creative else app.fetch_ga4_channel_daily
        with _Patch(app, get_ga4_client=lambda: (_FakeGA(self.day, fail, creative), None),
                    _ga4_property_id=lambda: "123"):
            return f(self.day, self.day, {})

    def test_channel_signup_failure_is_reported(self):
        out = self._fetch(True)
        self.assertFalse(out.empty)                                  # 방문·구매·매출은 살아 있음
        self.assertEqual(float(out["sessions"].sum()), 10.0)
        self.assertIn("429", out.attrs.get("signup_error") or "")   # 실패 사실이 같이 나옴

    def test_channel_signup_success(self):
        out = self._fetch(False)
        self.assertIsNone(out.attrs.get("signup_error"))
        self.assertEqual(float(out["signups"].sum()), 7.0)

    def test_creative_signup_failure_is_reported(self):
        out = self._fetch(True, creative=True)
        self.assertFalse(out.empty)
        self.assertTrue(out.attrs.get("signup_error"))
        ok = self._fetch(False, creative=True)
        self.assertIsNone(ok.attrs.get("signup_error"))
        self.assertEqual(float(ok["signups"].sum()), 7.0)


class P10RecordAndDisplay(unittest.TestCase):
    """저장 뒤 기록 → 기간 조회 → 화면 줄. (Supabase 없이 메모리 기록으로 돈다)"""

    def setUp(self):
        self._raw = app._supabase_raw_client
        app._supabase_raw_client = lambda: None
        _reset_fail_box()
        self.d1 = date(2026, 12, 3)
        self.d2 = date(2026, 12, 4)

    def tearDown(self):
        app._supabase_raw_client = self._raw
        _reset_fail_box()

    def _df(self, err):
        df = pd.DataFrame([{"report_date": self.d1, "signups": 0}])
        df.attrs["signup_error"] = err
        return df

    def test_failure_recorded_then_cleared(self):
        msg = app._ga_signup_record("channel", self._df("quota"), self.d1, self.d2)
        self.assertIn(FAIL, msg or "")
        self.assertEqual(app.ga_signup_fail_in("channel", date(2026, 12, 1), date(2026, 12, 16)),
                         [self.d1, self.d2])
        self.assertEqual(app.ga_signup_fail_in("channel", date(2026, 12, 5), date(2026, 12, 16)), [])
        self.assertEqual(app.ga_signup_fail_in("creative", date(2026, 12, 1), date(2026, 12, 16)), [])
        # 같은 구간을 다시 받아 성공하면 기록에서 빠진다
        self.assertIsNone(app._ga_signup_record("channel", self._df(None), self.d1, self.d1))
        self.assertEqual(app.ga_signup_fail_in("channel", date(2026, 12, 1), date(2026, 12, 16)),
                         [self.d2])

    def test_ranges_roundtrip(self):
        s = app._ga_signup_ranges_str({"2026-12-01", "2026-12-02", "2026-12-05"})
        self.assertEqual(s, "2026-12-01~2026-12-02,2026-12-05")
        self.assertEqual(app._ga_signup_ranges_parse(s), {"2026-12-01", "2026-12-02", "2026-12-05"})
        self.assertEqual(app.ga_signup_fail_text([date(2026, 12, 1), date(2026, 12, 2), date(2026, 12, 5)]),
                         "12/01~12/02, 12/05")

    def test_sync_channel_reports_and_skips_deep_mark(self):
        y = app.kst_today() - timedelta(days=1)
        df = pd.DataFrame([{"report_date": y, "source_medium": "meta / cpc", "user_type": "신규",
                            "users": 1, "sessions": 1, "conversions": 0, "revenue": 0, "signups": 0}])
        df.attrs["signup_error"] = "429"
        marks = []
        app._local_store()["ga_channel_daily"] = pd.DataFrame()
        with _Patch(app, get_ga4_client=lambda: (object(), None), _ga4_deep_due=lambda k: True,
                    _ga4_deep_mark=lambda k: marks.append(k),
                    fetch_ga4_channel_daily=lambda s, e, m: df):
            n, s, e, err = app.sync_ga4_channel_daily(pd.DataFrame([{"report_date": y}]), {})
        self.assertEqual(n, 1)                                    # 방문 등은 저장됨
        self.assertIn("회원가입 이벤트 수집 실패", err or "")      # sync_log에 성공으로 안 남음
        self.assertEqual(marks, [])                               # 다음 동기화가 다시 받게
        self.assertIn(y, app.ga_signup_fail_in("channel", y - timedelta(days=40), y))

    def test_funnel_row_shows_failure_not_zero(self):
        r = {"users": 100, "new": 60, "signup": 0, "new_conv": 2, "new_rev": 100000}
        ok = app._v4_row_new("메타", r, 50000.0)
        bad = app._v4_row_new("메타", r, 50000.0, su_fail=True)
        self.assertNotIn(FAIL, ok)
        self.assertIn(FAIL, bad)
        self.assertNotIn('data-v="0">0</td>', bad)
        self.assertEqual(bad.count("<td"), ok.count("<td"))        # 칸 수 그대로

    def test_funnel_stage_none_is_failure(self):
        html = app._v4_funnel_html([("노출", 1000), ("클릭", 50), ("신규 방문", 40),
                                    ("회원가입", None), ("첫구매", 2)], app.FUNNEL_BENCHMARK_NEW)
        self.assertIn(FAIL, html)
        self.assertEqual(html.count("\u2014"), 2)                   # 가입 전·후 전환율은 —

    def test_channel_sub_rows_failure(self):
        sub = {"매체": "PC", "노출": 10.0, "클릭": 1.0, "비용": 1000.0, "회원가입": 0.0,
               "GA구매": 0.0, "GA매출": 0.0, "GA ROAS": None}
        self.assertIn(FAIL, app._cp_sub_rows_html("카카오모먼트", [sub], su_fail=True))
        self.assertNotIn(FAIL, app._cp_sub_rows_html("카카오모먼트", [sub]))
        self.assertIn(FAIL, app._cp_sub_rows_html("카카오모먼트", [dict(sub, _su_fail=True)]))

    def test_creative_row_and_excel(self):
        r = pd.Series({"key": "x", "sessions": 10.0, "signup": 0.0, "conv": 1.0, "rev": 50000.0,
                       "channel": "메타", "cre_title": "x", "cre_label": "x", "creative": "x",
                       "campaign": "c", "target": "t", "cre_date": "", "n_camp": 1, "camp_list": ""})
        media = {"impressions": 100.0, "clicks": 5.0, "cost": 10000.0}
        bad = app._gc_row_html(r, media, su_fail=True)
        self.assertIn(FAIL, bad)
        self.assertIn('data-fail="1"', bad)
        self.assertNotIn(FAIL, app._gc_row_html(r, media))
        rec = app._gc_row_record(r, media, su_fail=True)
        self.assertEqual(rec["회원가입"], FAIL)
        self.assertIsNone(rec["가입당비용"])
        self.assertEqual(app._gc_row_record(r, media)["회원가입"], 0)

    def test_live_today_failure(self):
        t = app.kst_today()
        app._ga_signup_live_mark("channel", t, True)
        self.assertEqual(app.ga_signup_fail_in("channel", t, t), [t])
        app._ga_signup_live_mark("channel", t, False)
        self.assertEqual(app.ga_signup_fail_in("channel", t, t), [])

    def test_device_split_failure(self):
        g = pd.DataFrame([{"source_medium": "kakao / cpc", "device": "desktop", "conversions": 1.0,
                           "revenue": 1000.0, "signups": 0.0, "_su_fail": True}])
        parent = {"매체": "카카오모먼트", "노출": 100.0, "클릭": 10.0, "비용": 1000.0,
                  "GA구매": 1.0, "GA매출": 1000.0, "회원가입": 3.0}
        with _Patch(app, fetch_ga4_device_by_source=lambda s, e: g,
                    _cp_media_matcher=lambda m: (lambda sm: "카카오모먼트")):
            out = app._cp_kakao_device_split(pd.DataFrame(), parent, date(2026, 12, 1), date(2026, 12, 2),
                                             dev={"PC": {"imp": 1, "clk": 1, "cost": 1}})
        self.assertTrue(out and all(o.get("_su_fail") and o["회원가입"] is None for o in out))


if __name__ == "__main__":
    unittest.main()
