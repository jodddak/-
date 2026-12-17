import os
import sys, types, unittest
from datetime import date, timedelta
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import pandas as pd, numpy as np
import app


class T1Auth(unittest.TestCase):
    def test_gate_mode(self):
        self.assertEqual(app._auth_gate_mode(True, False), "login")
        self.assertEqual(app._auth_gate_mode(True, True), "login")
        self.assertEqual(app._auth_gate_mode(False, False), "closed")   # fail-closed
        self.assertEqual(app._auth_gate_mode(False, True), "open")      # 명시 플래그일 때만


class T2Escape(unittest.TestCase):
    def test_esc(self):
        self.assertEqual(app._esc('<script>alert(1)</script>'), '&lt;script&gt;alert(1)&lt;/script&gt;')
        self.assertEqual(app._esc('a"b'), 'a&quot;b')
        self.assertEqual(app._esc('A&amp;B'), 'A&amp;B')              # 이중 이스케이프 없음
    def test_img(self):
        self.assertEqual(app._safe_img_src('javascript:alert(1)'), '')
        self.assertEqual(app._safe_img_src('https://x.com/a.png" onerror="x'),
                         'https://x.com/a.png&quot; onerror=&quot;x')
        self.assertTrue(app._safe_img_src('data:image/png;base64,AAA').startswith('data:image/'))
    def test_key(self):
        k = '260903_셔츠<img src=x onerror=1><span class="gc-sub">메타 · <b>t</b></span>'
        h = app._gc_safe_key_html(k)
        self.assertIn('<span class="gc-sub">', h)
        self.assertNotIn('<img', h); self.assertNotIn('<b>', h)
        self.assertIn('&lt;img', h)
    def test_comment_escape(self):
        # 예외를 삼키지 않는다 — 함수가 깨지면 빈 문자열로 '통과'하던 문제(2026-12-17 재검수)
        rows = pd.DataFrame({"_cost": [200000.0, 200000.0, 150000.0], "_roas": [500.0, 50.0, 300.0],
                             "conv": [5, 0, 3], "_name": ["<img src=x onerror=1>", "b<script>", "c"],
                             "clicks": [100, 100, 90]})
        h = app._gc_comment(rows, "메타", 200.0)
        self.assertTrue(h)
        self.assertNotIn("<img", h); self.assertNotIn("<script>", h)
        self.assertIn("&lt;img src=x onerror=1&gt;", h); self.assertIn("b&lt;script&gt;", h)
    def test_row_html(self):
        r = {"key": 'x<script>1</script><span class="gc-sub">a</span>', "sessions": 0, "conv": 0, "rev": 0}
        m = {"impressions": 10, "clicks": 1, "cost": 1000, "_onoff": ("OFF", False, 'why"><script>')}
        h = app._gc_row_html(r, m, img_url='javascript:alert(1)', show_img=True)
        self.assertNotIn('<script>', h)
        self.assertNotIn('javascript:', h)
        self.assertIn('title="why&quot;&gt;&lt;script&gt;"', h)
        h2 = app._gc_row_html(r, m, img_url='https://cdn.x/a.jpg', show_img=True)
        self.assertIn('<img src="https://cdn.x/a.jpg"', h2)


class T3Viewer(unittest.TestCase):
    def test_bg_start_blocked_for_viewer(self):
        import streamlit.runtime.scriptrunner as sr
        orig_ctx, orig_role = sr.get_script_run_ctx, app._au_role
        try:
            sr.get_script_run_ctx = lambda *a, **k: object()
            app._au_role = lambda: "viewer"
            self.assertFalse(app._bg_start("t_viewer_job", lambda: None, ["x"]))
            self.assertNotIn("t_viewer_job", app._bg_box()["jobs"])
        finally:
            sr.get_script_run_ctx, app._au_role = orig_ctx, orig_role

    def test_no_ctx_not_blocked(self):
        # 백그라운드 스레드(ScriptRunContext 없음)는 막지 않는다
        self.assertFalse(app._au_write_blocked())
    def test_viewer_blocked(self):
        import streamlit.runtime.scriptrunner as sr
        orig_ctx, orig_role = sr.get_script_run_ctx, app._au_role
        try:
            sr.get_script_run_ctx = lambda *a, **k: object()
            app._au_role = lambda: "viewer"
            self.assertTrue(app._au_write_blocked())
            app._au_role = lambda: "master"
            self.assertFalse(app._au_write_blocked())
        finally:
            sr.get_script_run_ctx, app._au_role = orig_ctx, orig_role
    def test_ro_client(self):
        class Q:
            def select(self, *a): return "SEL"
            def upsert(self, *a, **k): return "UP"
            def delete(self): return "DEL"
        class C:
            def table(self, n): return Q()
        ro = app._RoClient(C())
        self.assertEqual(ro.table("x").select("*"), "SEL")
        with self.assertRaises(app.AuthWriteBlocked):
            ro.table("x").upsert([])
        with self.assertRaises(app.AuthWriteBlocked):
            ro.table("x").delete()
        self.assertEqual(ro.table(app.AUTH_TABLE).upsert([]), "UP")   # 내 비밀번호 변경 등은 허용


class T5SaveThenPrune(unittest.TestCase):
    def setUp(self):
        self._raw = app._supabase_raw_client
        app._supabase_raw_client = lambda: None
        app._local_store()["ga_channel_daily"] = pd.DataFrame([
            {"report_date": "2026-12-01", "source_medium": "a", "user_type": "신규", "sessions": 1,
             "uploaded_at": "2026-01-01T00:00:00"},
            {"report_date": "2026-12-02", "source_medium": "old", "user_type": "신규", "sessions": 9,
             "uploaded_at": "2026-01-01T00:00:00"},
            {"report_date": "2026-11-30", "source_medium": "keep", "user_type": "신규", "sessions": 5,
             "uploaded_at": "2026-01-01T00:00:00"}])
    def tearDown(self):
        app._supabase_raw_client = self._raw
    def test_prune_after_save(self):
        new = pd.DataFrame([{"report_date": "2026-12-01", "source_medium": "a", "user_type": "신규", "sessions": 2}])
        n, err = app.save_then_prune("ga_channel_daily", new, "report_date,source_medium,user_type", "t",
                                     gte={"report_date": "2026-12-01"}, lte={"report_date": "2026-12-02"})
        self.assertEqual((n, err), (1, None))
        st_ = app._local_store()["ga_channel_daily"]
        self.assertEqual(sorted(st_["source_medium"]), ["a", "keep"])        # 범위 밖은 유지, old는 정리
        self.assertEqual(float(st_[st_["source_medium"] == "a"]["sessions"].iloc[0]), 2)
    def test_no_delete_on_fail(self):
        orig = app.save_table
        app.save_table = lambda *a, **k: 0
        try:
            n, err = app.save_then_prune("ga_channel_daily", pd.DataFrame([{"report_date": "2026-12-01",
                                         "source_medium": "z", "user_type": "신규"}]),
                                         "report_date,source_medium,user_type", "t",
                                         gte={"report_date": "2026-12-01"}, lte={"report_date": "2026-12-02"})
        finally:
            app.save_table = orig
        self.assertEqual(n, 0); self.assertTrue(err)
        self.assertEqual(len(app._local_store()["ga_channel_daily"]), 3)    # 아무것도 안 지움
    def test_no_prune_when_null_keys(self):
        new = pd.DataFrame([{"report_date": "2026-12-01", "source_medium": "a", "user_type": "신규", "sessions": 2},
                            {"report_date": "2026-12-02", "source_medium": None, "user_type": "신규", "sessions": 3}])
        n, err = app.save_then_prune("ga_channel_daily", new, "report_date,source_medium,user_type", "t",
                                     gte={"report_date": "2026-12-01"}, lte={"report_date": "2026-12-02"})
        self.assertEqual(n, 1); self.assertIn("키가 빈 행 1개", err)
        self.assertIn("old", list(app._local_store()["ga_channel_daily"]["source_medium"]))   # 옛 행 유지
    def test_empty_new(self):
        n, err = app.save_then_prune("ga_channel_daily", pd.DataFrame(), "report_date", "t")
        self.assertEqual(n, 0); self.assertTrue(err)
        self.assertEqual(len(app._local_store()["ga_channel_daily"]), 3)


class T6Spend(unittest.TestCase):
    R = staticmethod(app._resolve_spend_rows)
    def test_api_zero_wins(self):
        r = self.R([{"source": "budget_prorate", "impressions": 0, "clicks": 0, "cost_incl_vat": 50000},
                    {"source": "meta_api", "impressions": 0, "clicks": 0, "cost_incl_vat": 0}], "메타")
        self.assertEqual((r["cost_incl_vat"], r["cost_source"]), (0.0, "meta_api"))
    def test_negative_kept(self):
        r = self.R([{"source": "manual", "impressions": 0, "clicks": 0, "cost_incl_vat": 3000},
                    {"source": "naver_api", "impressions": 5, "clicks": 1, "cost_incl_vat": -1200}], "네이버 검색광고")
        self.assertEqual(r["cost_incl_vat"], -1200.0)
    def test_row_level(self):
        r = self.R([{"source": "agency_weekly", "impressions": 999, "clicks": 99, "cost_incl_vat": 1},
                    {"source": "kakao_api", "impressions": 10, "clicks": 0, "cost_incl_vat": 500}], "카카오모먼트")
        self.assertEqual((r["impressions"], r["clicks"], r["cost_incl_vat"]), (10.0, 0.0, 500.0))
    def test_brand_search_exception(self):
        r = self.R([{"source": "naver_api", "impressions": 400, "clicks": 200, "cost_incl_vat": 0},
                    {"source": "contract", "impressions": 0, "clicks": 0, "cost_incl_vat": 27500}],
                   "네이버 브랜드검색광고")
        self.assertEqual((r["impressions"], r["clicks"], r["cost_incl_vat"], r["cost_source"]),
                         (400.0, 200.0, 27500.0, "contract"))
    def test_kakao_complementary(self):
        r = self.R([{"source": "kakao_msg", "impressions": 5000, "clicks": 300, "cost_incl_vat": 0},
                    {"source": "kakao_cash", "impressions": 0, "clicks": 0, "cost_incl_vat": 110000}], "카카오")
        self.assertEqual((r["impressions"], r["clicks"], r["cost_incl_vat"], r["cost_source"]),
                         (5000.0, 300.0, 110000.0, "kakao_cash"))
        r2 = self.R([{"source": "kakao_msg", "impressions": 5000, "clicks": 300, "cost_incl_vat": 0}], "카카오")
        self.assertEqual((r2["impressions"], r2["cost_incl_vat"], r2["cost_source"]), (5000.0, 0.0, ""))
    def test_contract_keeps_report_delivery(self):
        # 맨즈탭: 정액 계약(광고비) + 매체 리포트(manual, 노출·클릭, 광고비 0으로 지움)
        r = self.R([{"source": "contract", "impressions": 0, "clicks": 0, "cost_incl_vat": 333333},
                    {"source": "manual", "impressions": 90000, "clicks": 800, "cost_incl_vat": 0}], "네이버 맨즈탭_자사몰")
        self.assertEqual((r["impressions"], r["clicks"], r["cost_incl_vat"], r["cost_source"]),
                         (90000.0, 800.0, 333333.0, "contract"))
        # 트렌드픽: 계약 + 리포트(광고비도 있음) → 광고비는 계약, 노출·클릭은 리포트
        r = self.R([{"source": "contract", "impressions": 0, "clicks": 0, "cost_incl_vat": 50000},
                    {"source": "manual", "impressions": 1000, "clicks": 20, "cost_incl_vat": 48000}], "네이버 트렌드픽")
        self.assertEqual((r["impressions"], r["clicks"], r["cost_incl_vat"]), (1000.0, 20.0, 50000.0))
        # 맨즈탭 계약이 없는 날: 리포트 0원은 '모름' — 광고비 0, 출처 없음
        r = self.R([{"source": "manual", "impressions": 5, "clicks": 1, "cost_incl_vat": 0}], "네이버 맨즈탭")
        self.assertEqual((r["impressions"], r["cost_source"]), (5.0, ""))
    def test_api_zero_delivery_authoritative(self):
        r = self.R([{"source": "meta_api", "impressions": 0, "clicks": 0, "cost_incl_vat": 0},
                    {"source": "agency_weekly", "impressions": 500, "clicks": 5, "cost_incl_vat": 1000}], "메타")
        self.assertEqual((r["impressions"], r["cost_incl_vat"]), (0.0, 0.0))
    def test_tie_deterministic(self):
        rows = [{"source": "naver_gfa_api", "impressions": 1, "clicks": 1, "cost_incl_vat": 7},
                {"source": "kakao_api", "impressions": 2, "clicks": 2, "cost_incl_vat": 9}]
        self.assertEqual(self.R(rows, "X")["cost_source"], "kakao_api")
        self.assertEqual(self.R(rows[::-1], "X")["cost_source"], "kakao_api")
    def test_daily_resolved(self):
        a = pd.DataFrame([
            {"report_date": "2026-12-01", "channel": "메타", "source": "meta_api", "impressions": 0, "clicks": 0, "cost_incl_vat": 0},
            {"report_date": "2026-12-01", "channel": "메타", "source": "budget_prorate", "impressions": 0, "clicks": 0, "cost_incl_vat": 100},
            {"report_date": "2026-12-02", "channel": "메타", "source": "budget_prorate", "impressions": 0, "clicks": 0, "cost_incl_vat": 100}])
        out = app._spend_daily_resolved.__wrapped__(a, date(2026, 12, 1), date(2026, 12, 2)) \
            if hasattr(app._spend_daily_resolved, "__wrapped__") else app._spend_daily_resolved(a, date(2026,12,1), date(2026,12,2))
        self.assertEqual(list(out["cost_incl_vat"]), [0.0, 100.0])


class T7Coverage(unittest.TestCase):
    def test_gap(self):
        end = date(2026, 12, 15)
        days = [end - timedelta(days=i) for i in range(0, 30) if i not in (20, 21)]
        ex = pd.DataFrame({"report_date": days, "source": "naver_api", "channel": "x"})
        self.assertEqual(app._spend_coverage_gap_start(ex, "naver_api", end), end - timedelta(days=21))
    def test_no_gap_and_new_source(self):
        end = date(2026, 12, 15)
        ex = pd.DataFrame({"report_date": [end - timedelta(days=i) for i in range(3)], "source": "kakao_api"})
        self.assertIsNone(app._spend_coverage_gap_start(ex, "kakao_api", end))      # 처음 들어온 날 이전은 구멍 아님
        self.assertIsNone(app._spend_coverage_gap_start(ex, "meta_api", end))


class T8Partial(unittest.TestCase):
    def test_problems(self):
        df = pd.DataFrame([{"report_date": date(2026, 12, 1), "channel": "메타", "cost_incl_vat": 1}])
        df.attrs["failed_channels"] = ["메타_외부몰"]
        self.assertTrue(any("일부 계정 실패" in p for p in app._spend_fetch_problems(df, 1)))
        df2 = pd.DataFrame([{"report_date": date(2026, 12, 1), "channel": "a", "cost_incl_vat": 1}])
        self.assertTrue(any("저장 실패" in p for p in app._spend_fetch_problems(df2, 0)))
        self.assertEqual(app._spend_fetch_problems(df2, 1), [])
    def test_zero_fill_bounded(self):
        df = pd.DataFrame([{"report_date": date(2026, 12, 1), "channel": "네이버 검색광고", "source": "naver_api",
                            "cost_incl_vat": 5.0, "impressions": 1.0, "clicks": 0.0}])
        df.attrs["partial_error"] = "500"; df.attrs["fetched_until"] = "2026-12-02"
        out = app._spend_zero_fill(df, "네이버 검색광고", date(2026, 12, 1), date(2026, 12, 5), set())
        self.assertEqual(sorted(pd.to_datetime(out["report_date"]).dt.day), [1, 2])   # 3~5일은 0원으로 안 채움


class T9Dedupe(unittest.TestCase):
    def test_additive_and_ratio(self):
        df = pd.DataFrame([
            {"as_of_date": "d", "channel": "메타", "creative": "c", "impressions": 100, "clicks": 10, "ctr": 10.0,
             "cost_incl_vat": 1000, "revenue": 3000, "roas": 300.0, "conversions": 1, "cpa": 1000.0},
            {"as_of_date": "d", "channel": "메타", "creative": "c", "impressions": 300, "clicks": 10, "ctr": 3.3333,
             "cost_incl_vat": 1000, "revenue": 0, "roas": 0.0, "conversions": 0, "cpa": 0.0}])
        out, info = app._dedupe_for_upsert(df, ["as_of_date", "channel", "creative"])
        r = out.iloc[0]
        self.assertEqual((r["impressions"], r["clicks"], r["cost_incl_vat"], r["revenue"]), (400, 20, 2000, 3000))
        self.assertAlmostEqual(r["ctr"], 5.0)        # 합산(13.33) 아님, 다시 계산
        self.assertAlmostEqual(r["roas"], 150.0)
        self.assertAlmostEqual(r["cpa"], 2000.0)
        self.assertEqual(info["merged"], 1)
    def test_null_keys(self):
        df = pd.DataFrame([{"report_date": "2026-12-01", "channel": None, "cost_incl_vat": 1},
                           {"report_date": "2026-12-01", "channel": "a", "cost_incl_vat": 2},
                           {"report_date": "2026-12-01", "channel": "", "cost_incl_vat": 3}])
        out, info = app._dedupe_for_upsert(df, ["report_date", "channel"])
        self.assertEqual(info["null_key_rows"], 1)
        self.assertEqual(sorted(out["channel"]), ["", "a"])   # 빈 문자열은 정상 키


class T10TopupPlan(unittest.TestCase):
    def test_creates_dec_from_nov(self):
        bt = pd.DataFrame(app.BT_SEED, columns=app.BT_COLS)
        saved = {}
        orig = app.save_table
        app.save_table = lambda name, df, *a, **k: saved.setdefault(name, df) is not None and len(df)
        app._bt_plan_box().clear()
        try:
            self.assertTrue(app._bt_apply_month_plan(bt))
        finally:
            app.save_table = orig
        d = saved["budget_topup"].set_index("label")
        self.assertEqual(set(d["month"]), {12})
        self.assertEqual(d.loc["네이버 GFA", "budget"], 13_200_000)
        self.assertEqual(d.loc["네이버 GFA", "base"], 13_200_000)
        self.assertTrue(pd.isna(d.loc["메타", "base"]))                  # 모르는 잔액 기준은 비움
        self.assertEqual(d.loc["직입점 (네이버 GFA)", "spend_channel"], "네이버 GFA_외부몰")
        self.assertEqual(float(d[d["scope"] == "자사몰"]["budget"].sum()), 52_690_000)
    def test_skip_when_exists(self):
        bt = pd.DataFrame(app.BT_SEED, columns=app.BT_COLS)
        bt2 = bt.copy(); bt2["month"] = 12
        app._bt_plan_box().clear()
        orig = app.save_table
        app.save_table = lambda *a, **k: self.fail("저장하면 안 됨")
        try:
            self.assertFalse(app._bt_apply_month_plan(pd.concat([bt, bt2])))
        finally:
            app.save_table = orig

    def test_gfa_not_configured_info_only(self):
        e = pd.DataFrame(); e.attrs["not_configured"] = "x"
        self.assertEqual(app._spend_fetch_problems(e), [])
        self.assertEqual(app._spend_fetch_problems(e, include_info=True), ["x"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
