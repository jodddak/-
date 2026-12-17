"""2026-12-17 재검수 반영분 테스트 — 이스케이프 잔존 경로, 뷰어 스로틀, prune 우회, 예산 부분합, 브랜드검색.

악성 이름은 `<script>`와 큰따옴표(")를 함께 넣어, 태그로도 속성 탈출로도 해석되지 않고
글자로만 나가는지(&lt;script&gt;, &quot;) 본다. 실행: python -m unittest discover -s tests -v
"""
import os
import sys
import unittest
from datetime import date, timedelta

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import pandas as pd  # noqa: E402
import app  # noqa: E402

BAD = 'X<script>alert(1)</script>"q'          # 악성 소재명/매체명
BAD_ESC = "X&lt;script&gt;alert(1)&lt;/script&gt;"


def _assert_safe(tc, html):
    tc.assertTrue(html, "출력이 비었습니다 — 경로를 실제로 탔는지 확인")
    tc.assertNotIn("<script>", html)
    tc.assertNotIn('"q', html.replace("&quot;q", ""))   # 속성 탈출용 따옴표가 그대로 남으면 안 됨
    tc.assertIn(BAD_ESC, html)


class _Capture:
    """st.markdown 등 호출을 가로채 HTML 문자열을 모은다."""

    def __init__(self, names=("markdown", "caption", "info", "write")):
        self.names, self.out, self.orig = names, [], {}

    def __enter__(self):
        for n in self.names:
            self.orig[n] = getattr(app.st, n)
            setattr(app.st, n, lambda *a, _n=n, **k: self.out.append(str(a[0]) if a else ""))
        return self

    def __exit__(self, *e):
        for n, f in self.orig.items():
            setattr(app.st, n, f)

    @property
    def text(self):
        return "\n".join(self.out)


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


# ── 1. 이스케이프 잔존 경로 ─────────────────────────────────────────
class E1CreativeComment(unittest.TestCase):
    """_render_creative_table — 원래 지적된 소재 코멘트(매체명·우수/부진·단일 소재명)."""

    def _fc(self, names, costs, revs):
        return pd.DataFrame([{"as_of_date": date(2026, 12, 1), "channel": BAD, "creative": n,
                              "impressions": 1000, "clicks": 10, "cost_excl_vat": c / 1.1,
                              "cost_incl_vat": c, "conversions": 1, "revenue": r}
                             for n, c, r in zip(names, costs, revs)])

    def test_best_worst(self):
        fc = self._fc([BAD + "1", BAD + "2"], [100000, 100000], [500000, 50000])
        with _Capture() as cap, _Patch(app, render_html_table=lambda *a, **k: None):
            app._render_creative_table(fc, channel_name=BAD)
        html = "\n".join(x for x in cap.out if "소재" in x and "우수" in x)
        _assert_safe(self, html)
        self.assertIn("<b>", html)                       # 의도적 강조 태그는 유지

    def test_single(self):
        fc = self._fc([BAD], [100000], [300000])
        with _Capture() as cap, _Patch(app, render_html_table=lambda *a, **k: None):
            app._render_creative_table(fc, channel_name=BAD)
        html = "\n".join(x for x in cap.out if "1개뿐" in x)
        _assert_safe(self, html)


class E2ChannelTable(unittest.TestCase):
    """채널 성과 표 — 하위 줄·본 줄·토글·집행 없는 매체."""

    def test_sub_rows(self):
        subs = [{"매체": BAD, "노출": 10, "클릭": 1, "비용": 1000, "GA ROAS": 100.0,
                 "GA구매": 1, "GA매출": 1000, "회원가입": 0}]
        _assert_safe(self, app._cp_sub_rows_html(BAD, subs, "dev", None))
        _assert_safe(self, app._cp_sub_rows_html(BAD, [], "dev", None))     # 나눌 근거 없음 줄
        self.assertIn('data-parent="X&lt;script&gt;', app._cp_sub_rows_html(BAD, subs))

    def test_row_head(self):
        h = app._cp_row_head_html(BAD, BAD, BAD, ' class="cp-has-sub"', "cp-own", '<span class="cp-src">x</span>')
        _assert_safe(self, h)
        self.assertIn('<span class="cp-src">x</span>', h)                   # 이미 만든 출처·토글 HTML 유지
        self.assertIn('data-name="X&lt;script&gt;alert(1)&lt;/script&gt;&quot;q"', h)

    def test_toggle_and_idle(self):
        _assert_safe(self, app._cp_toggle_html("dev", BAD, False, True))
        _assert_safe(self, app._cp_idle_note_html([BAD, "메타_외부몰"]))

    def test_normal_names_unchanged(self):
        # 평범한 이름은 예전과 똑같은 HTML
        self.assertEqual(app._cp_toggle_html("dev", "PC/MO", False, False),
                         '<span class="cp-tog" data-kind="dev" data-lbl="PC/MO" data-loaded="0">▸ PC/MO 보기</span>')


class E3NextBestAction(unittest.TestCase):
    def test_channel_recommendations(self):
        df = pd.DataFrame([
            {"매체": BAD + "up", "비용": 500000, "GA ROAS": 500.0, "GA매출": 2500000, "구분": "자사몰"},
            {"매체": BAD + "down", "비용": 500000, "GA ROAS": 50.0, "GA매출": 250000, "구분": "자사몰"},
            {"매체": BAD + "hold", "비용": 5000, "GA ROAS": 100.0, "GA매출": 5000, "구분": "자사몰"},
            {"매체": BAD + "skip", "비용": 0, "GA ROAS": None, "GA매출": 9000, "구분": "자사몰"}])
        subs = {BAD + "up": [{"매체": BAD + "PC", "비용": 200000, "GA매출": 1500000},
                             {"매체": BAD + "MO", "비용": 300000, "GA매출": 300000}]}
        h = app._cp_recommendations(df, date(2026, 12, 1), date(2026, 12, 15), dev_subs=subs, seg_subs={})
        _assert_safe(self, h)
        for tag in ("up", "down", "hold", "skip", "PC", "MO"):     # 헤드라인·목록·기기 비교 모두
            self.assertIn(app._esc(BAD + tag), h)

    def test_funnel_actions(self):
        media = pd.DataFrame([
            {"key": BAD + "a", "new_rev": 2500000, "new_conv": 5, "new": 100},
            {"key": BAD + "b", "new_rev": 50000, "new_conv": 1, "new": 100},
            {"key": BAD + "c", "new_rev": 1000, "new_conv": 1, "new": 10},
            {"key": BAD + "d", "new_rev": 9000, "new_conv": 1, "new": 10}])
        spend = {BAD + "a": {"cost_incl_vat": 500000}, BAD + "b": {"cost_incl_vat": 500000},
                 BAD + "c": {"cost_incl_vat": 5000}}
        h = app._v4_actions_html(media, spend, True, date(2026, 12, 1), date(2026, 12, 15))
        _assert_safe(self, h)
        for tag in ("a", "b", "c", "d"):                          # 증액·감액·보류·제외
            self.assertIn(app._esc(BAD + tag), h)


class E4OpsComments(unittest.TestCase):
    def _two_periods(self):
        return pd.DataFrame([
            {"k": BAD, "p": "prev", "cost_incl_vat": 100000, "revenue": 100000, "conversions": 1, "clicks": 100},
            {"k": BAD, "p": "cur", "cost_incl_vat": 900000, "revenue": 50000, "conversions": 5, "clicks": 100},
            {"k": BAD + "2", "p": "prev", "cost_incl_vat": 100000, "revenue": 900000, "conversions": 1, "clicks": 100},
            {"k": BAD + "2", "p": "cur", "cost_incl_vat": 100000, "revenue": 50000, "conversions": 1, "clicks": 100}])

    def test_top_mover(self):
        s = app._ops_top_mover_sentence(self._two_periods(), "k", "p", "cur", "prev")
        _assert_safe(self, s)

    def test_efficiency_driver(self):
        s = app._ops_channel_efficiency_driver_sentence(self._two_periods(), "k", "p", "cur", "prev")
        _assert_safe(self, s)

    def test_held_channels(self):
        df = pd.DataFrame([{"channel": BAD, "cost_incl_vat": 5000, "ga_roas": 100.0},
                           {"channel": BAD + "big", "cost_incl_vat": 500000, "ga_roas": 400.0}])
        lines = "\n".join(app._ops_channel_bucket_lines(df, "ga_roas"))
        _assert_safe(self, lines)
        self.assertIn("판단 보류", lines)

    def test_gc_comment_label_and_names(self):
        rows = pd.DataFrame({"_cost": [200000.0, 200000.0, 150000.0], "_roas": [500.0, 50.0, 300.0],
                             "conv": [5, 0, 3], "_name": [BAD + "1", BAD + "2", "c"],
                             "clicks": [100, 100, 90]})
        h = app._gc_comment(rows, BAD, 200.0)        # 예외가 나면 테스트 실패(빈 문자열로 넘어가지 않음)
        _assert_safe(self, h)
        self.assertTrue(h.startswith(BAD_ESC))       # label도 이스케이프


class E5IntentionalHtmlKept(unittest.TestCase):
    def test_thumbnail_and_sub_span(self):
        self.assertEqual(app._safe_img_src("https://cdn.x/a.jpg"), "https://cdn.x/a.jpg")
        self.assertEqual(app._safe_img_src("javascript:alert(1)"), "")
        k = app._gc_safe_key_html('a<span class="gc-sub">메타 · b</span>')
        self.assertEqual(k, 'a<span class="gc-sub">메타 · b</span>')


# ── 2. 뷰어 스로틀 ───────────────────────────────────────────────
class V1ViewerTopupThrottle(unittest.TestCase):
    def test_viewer_does_not_consume_box(self):
        import streamlit.runtime.scriptrunner as sr
        box = app._ga_topup_box()
        box["at"] = 0.0
        with _Patch(sr, get_script_run_ctx=lambda *a, **k: object()), _Patch(app, _au_role=lambda: "viewer"):
            self.assertEqual(app._auto_topup_ga_creative(), "")
        self.assertEqual(box["at"], 0.0)                     # 마스터 보충이 30분 밀리지 않음
        self.assertNotIn("ga_creative_topup", app._bg_box()["jobs"])


# ── 3. prune 우회 경로 ──────────────────────────────────────────
class P1PruneBypass(unittest.TestCase):
    KEY = "report_date,source_medium,campaign,creative,user_type"

    def setUp(self):
        self._raw = app._supabase_raw_client
        app._supabase_raw_client = lambda: None
        y = app.kst_today() - timedelta(days=1)
        self.y = y
        app._local_store()["ga_creative_daily"] = pd.DataFrame([
            {"report_date": str(y), "source_medium": "old", "campaign": "c", "creative": "x",
             "user_type": "신규", "conversions": 1, "uploaded_at": "2026-01-01T00:00:00"}])

    def tearDown(self):
        app._supabase_raw_client = self._raw

    def test_ga_creative_sync_skips_prune_on_null_keys(self):
        new = pd.DataFrame([
            {"report_date": str(self.y), "source_medium": "a", "campaign": "c", "creative": "x",
             "user_type": "신규", "conversions": 2},
            {"report_date": str(self.y), "source_medium": "b", "campaign": "c", "creative": None,
             "user_type": "신규", "conversions": 3}])
        existing = app._local_store()["ga_creative_daily"].copy()
        with _Patch(app, get_ga4_client=lambda: (object(), None), _ga4_deep_due=lambda k: False,
                    fetch_ga4_creative_daily=lambda s, e, m: new):
            n, s, e, err = app.sync_ga4_creative_daily(existing, {})
        self.assertEqual(n, 1)
        self.assertIn("키가 빈 행 1개", err or "")            # 성공(None)으로 돌아오지 않음
        self.assertIn("old", list(app._local_store()["ga_creative_daily"]["source_medium"]))

    def test_ga_creative_sync_prunes_when_clean(self):
        new = pd.DataFrame([{"report_date": str(self.y), "source_medium": "a", "campaign": "c",
                             "creative": "x", "user_type": "신규", "conversions": 2}])
        existing = app._local_store()["ga_creative_daily"].copy()
        with _Patch(app, get_ga4_client=lambda: (object(), None), _ga4_deep_due=lambda k: False,
                    fetch_ga4_creative_daily=lambda s, e, m: new):
            n, s, e, err = app.sync_ga4_creative_daily(existing, {})
        self.assertEqual((n, err), (1, None))
        self.assertNotIn("old", list(app._local_store()["ga_creative_daily"]["source_medium"]))

    def test_save_ad_creative_skips_purge_on_null_keys(self):
        calls = []
        df = pd.DataFrame([
            {"report_date": "2026-12-01", "channel": "메타", "creative": "a", "source": "meta_api",
             "adset": "s", "cost_incl_vat": 1.0},
            {"report_date": "2026-12-01", "channel": "메타", "creative": None, "source": "meta_api",
             "adset": "s", "cost_incl_vat": 2.0}])
        with _Patch(app, _purge_stale_creative=lambda *a, **k: calls.append(1)):
            n = app.save_ad_creative(df, "test")
        self.assertEqual(n, 1)
        self.assertEqual(calls, [])                                  # 옛 행 정리 안 함
        self.assertIn("키가 빈 행 1개", app._SAVE_WARNINGS.get("ad_creative_daily", ""))
        with _Patch(app, _purge_stale_creative=lambda *a, **k: calls.append(1)):
            app.save_ad_creative(df.dropna(), "test")
        self.assertEqual(calls, [1])                                 # 깨끗하면 예전처럼 정리
        self.assertIsNone(app._SAVE_WARNINGS.get("ad_creative_daily"))

    def test_save_ad_creative_legacy_path_skips_purge_on_null_keys(self):
        # 옛 저장 방식(DB에 adset 열이 없을 때): 합치기 전에 키 빈 행을 세어야 한다(v2 검수 재현 케이스)
        calls = []
        legacy_cols = pd.DataFrame(columns=["report_date", "channel", "creative", "source",
                                            "impressions", "clicks", "cost_incl_vat"])
        df = pd.DataFrame([
            {"report_date": "2026-12-01", "channel": "메타", "creative": "a", "source": "meta_api",
             "adset": "", "impressions": 10, "clicks": 1, "cost_incl_vat": 1.0},
            {"report_date": "2026-12-01", "channel": "메타", "creative": None, "source": "meta_api",
             "adset": "", "impressions": 20, "clicks": 2, "cost_incl_vat": 2.0}])
        app.st.session_state.pop("ad_creative_no_adset", None)
        try:
            with _Patch(app, load_table=lambda n: legacy_cols if n == "ad_creative_daily" else pd.DataFrame(),
                        _purge_stale_creative=lambda *a, **k: calls.append(1)):
                n = app.save_ad_creative(df, "test")
                self.assertEqual(n, 1)                                   # 키 있는 줄만 저장
                self.assertEqual(calls, [])                              # 옛 행 정리 안 함
                self.assertIn("키가 빈 행 1개", app._SAVE_WARNINGS.get("ad_creative_daily", ""))
                n2 = app.save_ad_creative(df.dropna(), "test")           # 깨끗하면 예전처럼 정리
            self.assertEqual((n2, calls), (1, [1]))
            self.assertIsNone(app._SAVE_WARNINGS.get("ad_creative_daily"))
        finally:
            app.st.session_state.pop("ad_creative_no_adset", None)

    def test_topup_partial_is_failure(self):
        y = self.y
        ch = pd.DataFrame([{"report_date": str(y), "source_medium": "m / cpc", "conversions": 5}])
        cr = pd.DataFrame([{"report_date": str(y), "source_medium": "m / cpc", "conversions": 1}])
        new = pd.DataFrame([{"report_date": str(y), "source_medium": "m / cpc", "campaign": "c",
                             "creative": "x", "user_type": "신규", "conversions": 5}])
        tables = {"ga_channel_daily": ch, "ga_creative_daily": cr, "utm_channel_map": pd.DataFrame()}
        with _Patch(app, load_table=lambda n: tables.get(n, pd.DataFrame()),
                    fetch_ga4_creative_daily=lambda s, e, m: new,
                    save_then_prune=lambda *a, **k: (1, "키가 빈 행 1개가 빠져 옛 행은 지우지 않았습니다")):
            out = app._auto_topup_ga_creative_work({"at": 0, "tries": {}}, 2)
        self.assertIn("실패", out)                 # _bg_start가 실패로 기록(sync_log ok=False)


# ── 4. 예산 표 ───────────────────────────────────────────────────
class B1BudgetTopup(unittest.TestCase):
    def test_dec_plan_scope_budget(self):
        bt = pd.DataFrame(app.BT_SEED, columns=app.BT_COLS)
        saved = {}
        app._bt_plan_box().clear()
        with _Patch(app, save_table=lambda name, df, *a, **k: saved.setdefault(name, df) is not None and len(df)):
            app._bt_apply_month_plan(bt)
        d = saved["budget_topup"]
        pick = lambda sc: float(d[(d["scope"] == sc) & (d["label"] == "법인카드정산")]["budget"].iloc[0])
        self.assertEqual((pick("자사몰"), pick("직입점")), (100_000.0, 0.0))

    def _dec(self, corp_ext):
        bt = pd.DataFrame(app.BT_SEED, columns=app.BT_COLS)
        dec = bt.copy()
        dec["month"] = 12
        dec.loc[(dec["scope"] == "직입점") & (dec["label"] == "법인카드정산"), "budget"] = corp_ext
        return pd.concat([bt, dec], ignore_index=True)

    def test_fix_existing_dec_row(self):
        saved = {}
        app._bt_plan_box().clear()
        with _Patch(app, save_table=lambda name, df, *a, **k: saved.setdefault(name, df) is not None and len(df)):
            self.assertTrue(app._bt_apply_month_plan(self._dec(100_000)))
        r = saved["budget_topup"]
        self.assertEqual((r["scope"].iloc[0], r["label"].iloc[0], float(r["budget"].iloc[0])),
                         ("직입점", "법인카드정산", 0.0))

    def test_fix_leaves_hand_edits(self):
        app._bt_plan_box().clear()
        with _Patch(app, save_table=lambda *a, **k: self.fail("손으로 고친 값은 건드리면 안 됨")):
            self.assertFalse(app._bt_apply_month_plan(self._dec(50_000)))

    def test_partial_sum_marked(self):
        bt = pd.DataFrame(app.BT_SEED, columns=app.BT_COLS)
        bt["month"] = 12
        spend = pd.DataFrame([{"report_date": "2026-12-02", "channel": "네이버 브랜드검색광고",
                               "source": "contract", "impressions": 0, "clicks": 0, "cost_incl_vat": 27500}])
        with _Capture() as cap, _Patch(app, _bt_frame=lambda: (bt.copy(), True),
                                       _br_own_ratio_block=lambda *a, **k: None):
            try:
                app._br_topup_section(spend, date(2026, 12, 1), date(2026, 12, 15), 16,
                                      scope_sel="자사몰")
            except Exception:
                pass                                   # 표 아래 입력 화면(bare mode)은 이 테스트 대상 아님
        tbl = next((x for x in cap.out if "cp-tbl" in x), "")
        self.assertIn("부분합", tbl)
        self.assertIn("잔액 기준 미입력", tbl)
        missing = tbl.split("빠진 매체:")[1].split("</td>")[0]
        self.assertIn("네이버 브검", missing)          # 소진은 있는데 잔액 기준이 없는 줄
        self.assertIn("법인카드정산", missing)         # 예산은 있는데 잔액 기준이 없는 줄
        self.assertNotIn("네이버 GFA", missing)        # 잔액 기준이 있는 줄은 합계에 들어감


# ── 5. 브랜드검색 API 없는 날 ───────────────────────────────────────
class S1BrandSearchNoApi(unittest.TestCase):
    def test_manual_plus_contract(self):
        r = app._resolve_spend_rows([
            {"source": "manual", "impressions": 700, "clicks": 300, "cost_incl_vat": 0},
            {"source": "contract", "impressions": 0, "clicks": 0, "cost_incl_vat": 27500}],
            "네이버 브랜드검색광고")
        self.assertEqual((r["impressions"], r["clicks"], r["cost_incl_vat"], r["cost_source"]),
                         (700.0, 300.0, 27500.0, "contract"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
