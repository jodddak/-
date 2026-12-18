"""2026-12-18 아침 점검에서 나온 3건.
① 카카오모먼트 PC/MO 탭에서 기기 표시 없는 캠페인 매출이 두 탭 모두에서 빠짐
② 마케팅팀 GFA(Naver / GFA_MKT) GA 매출이 채널 성과 GFA_자사몰에 섞임
③ '화면 바꾸는 중' 표시가 페이지를 옮기면 안 사라짐
"""
import os
import sys
import unittest
from datetime import date
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import pandas as pd  # noqa: E402
import app  # noqa: E402

D = date(2026, 12, 10)


class KakaoDeviceSplit(unittest.TestCase):
    def _split(self, dev, gdev):
        ga = pd.DataFrame({
            "report_date": [D] * 4, "source_medium": ["kakaomoment / display"] * 4,
            "campaign": ["데일리", "블랙프라이데이", "데일리_PC", "데일리_MO"],
            "creative": ["a", "b", "c", "d"], "sessions": [10.0] * 4,
            "conversions": [1.0, 2.0, 1.0, 3.0], "revenue": [168900.0, 212212.0, 30441.0, 36900.0],
            "signups": [0.0] * 4})
        ad = pd.DataFrame({
            "report_date": [D] * 3, "channel": ["카카오모먼트"] * 3, "creative": ["a", "c", "d"],
            "campaign": ["데일리", "데일리_PC", "데일리_MO"], "adset": ["g"] * 3,
            "impressions": [100.0, 10.0, 20.0], "clicks": [10.0, 1.0, 2.0],
            "cost_incl_vat": [1000.0, 300.0, 500.0]})
        with mock.patch.object(app, "fetch_ga4_creative_device", lambda *a, **k: gdev), \
                mock.patch.object(app, "fetch_kakao_moment_creative_device", lambda *a, **k: {}), \
                mock.patch.object(app, "fetch_kakao_moment_device", lambda *a, **k: {
                    x: {"imp": w, "clk": w, "cost": w} for x, w in (("PC", 1.0), ("MO", 3.0))}):
            return app._gc_kakao_device_scale(ad, ga, D, D, dev)

    def test_pc_plus_mo_equals_total(self):
        gdev = {("데일리", "a"): {"PC": [4, 0, 0, 0], "MO": [6, 1, 168900, 0]},
                ("블랙프라이데이", "b"): {"PC": [5, 1, 100000, 0], "MO": [5, 1, 112212, 0]}}
        (ap, gp, _), (am, gm, _) = self._split("PC", gdev), self._split("MO", gdev)
        self.assertAlmostEqual(gp["revenue"].sum() + gm["revenue"].sum(), 448453.0)
        self.assertAlmostEqual(gp["conversions"].sum() + gm["conversions"].sum(), 7.0)
        self.assertAlmostEqual(ap["cost_incl_vat"].sum() + am["cost_incl_vat"].sum(), 1800.0)
        self.assertAlmostEqual(ap["cost_incl_vat"].sum(), 1000 * 0.25 + 300)
        # 이름에 기기가 있으면 통째로 그 기기
        self.assertEqual(gp["revenue"].tolist()[2:], [30441.0, 0.0])
        self.assertEqual(gp["revenue"].tolist()[:2], [0.0, 100000.0])

    def test_no_device_report(self):
        (_, gp, _), (_, gm, _) = self._split("PC", {}), self._split("MO", {})
        self.assertAlmostEqual(gp["revenue"].sum() + gm["revenue"].sum(), 448453.0)


class MarketingTeamGfa(unittest.TestCase):
    MST = pd.DataFrame({"media": ["GFA_자사몰", "GFA_애드부스트"], "sort_order": [1, 2],
                        "utm_match": ["naver/gfa", "naver/gfa_애드부스트"]})

    def test_rule(self):
        for sm in ("Naver / GFA_MKT", "naver/gfa_mkt", "meta / cpc"):
            self.assertTrue(app._ga_sm_excluded(sm), sm)
        for sm in ("Naver / GFA", "Naver / GFA_애드부스트", "Facebook / Facebook_Feed", None):
            self.assertFalse(app._ga_sm_excluded(sm), sm)

    def test_matcher(self):
        m = app._cp_media_matcher(self.MST)
        self.assertIsNone(m("Naver / GFA_MKT"))
        self.assertEqual(m("Naver / GFA"), "GFA_자사몰")
        self.assertEqual(m("Naver / GFA_애드부스트"), "GFA_애드부스트")

    def test_load_table_then_media_total(self):
        raw = pd.DataFrame({"report_date": ["2026-12-10"] * 2, "user_type": ["신규"] * 2,
                            "source_medium": ["Naver / GFA", "Naver / GFA_MKT"],
                            "conversions": [556, 16], "revenue": [38066926.0, 1241405.0], "signups": [0, 0]})
        app._lt_memo_reset()
        with mock.patch.object(app, "_load_table_raw", lambda *a, **k: raw.copy()):
            ga = app.load_table("ga_channel_daily")
        app._lt_memo_reset()
        r = app._cp_ga_by_media(ga, self.MST, D, D)["GFA_자사몰"]
        self.assertEqual((r["conv"], r["rev"]), (556.0, 38066926.0))

    def test_today_rows_are_filtered_too(self):
        td = pd.DataFrame({"report_date": [app.kst_today()] * 2,
                           "source_medium": ["Naver / GFA", "Naver / GFA_MKT"], "revenue": [1.0, 2.0]})
        with mock.patch.object(app, "_ga4_today", lambda *a, **k: td):
            out = app._with_ga4_today(pd.DataFrame(), "channel", {}, app.kst_today())
        self.assertEqual(out["source_medium"].tolist(), ["Naver / GFA"])


class BusyPill(unittest.TestCase):
    def test_timer_runs_in_parent_page(self):
        self.assertIn("window.parent.document", app._BUSY_PILL_BOOT)
        self.assertIn("createElement('script')", app._BUSY_PILL_BOOT)
        self.assertNotIn("window.parent", app._BUSY_PILL_JS)
        self.assertNotIn("</script", app._BUSY_PILL_BOOT.lower())


if __name__ == "__main__":
    unittest.main()
