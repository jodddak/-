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


# ── #12 적재 정렬·검증·부분 데이터 배지 ─────────────────────────────────
import re  # noqa: E402
from unittest import mock  # noqa: E402


class _FakeQuery:
    def __init__(self, db, name):
        self.db, self.name, self.orders, self.count = db, name, [], None

    def select(self, *a, count=None, **k):
        self.count = count
        return self

    def gte(self, *a):
        return self

    def order(self, col):
        self.orders.append(col)
        self.db.order_log.setdefault(self.name, []).append(col)
        return self

    def range(self, lo, hi):
        self.lo, self.hi = lo, hi
        return self

    def execute(self):
        data = self.db.page(self.name, self.lo, self.hi)

        class R:
            pass
        r = R()
        r.data = data
        r.count = self.db.total(self.name) if self.count else None
        return r


class _FakeDB:
    """rows: 표 내용. fail_lo: 이 오프셋 페이지는 늘 실패. shift_lo: 이 오프셋부터 한 줄 밀려 옴(겹침)."""

    def __init__(self, rows, fail_lo=None, shift_lo=None):
        self.rows, self.fail_lo, self.shift_lo, self.order_log = rows, fail_lo, shift_lo, {}

    def total(self, name):
        return len(self.rows)

    def page(self, name, lo, hi):
        if self.fail_lo is not None and lo == self.fail_lo:
            raise RuntimeError("timeout (테스트)")
        if self.shift_lo is not None and lo >= self.shift_lo:
            lo, hi = lo - 1, hi - 1          # 받는 사이 앞에 한 줄이 끼어 경계가 밀린 상황
        return [dict(r) for r in self.rows[lo:hi + 1]]

    def table(self, name):
        return _FakeQuery(self, name)


def _ga_rows(n):
    base = date(2026, 1, 1)
    return [{"report_date": str(base + timedelta(days=i // 10)), "source_medium": f"s{i % 10}",
             "user_type": "신규", "sessions": 1} for i in range(n)]


class P12LoadOrderAndVerify(unittest.TestCase):
    def setUp(self):
        app._load_table_raw.clear()
        app._load_partial_state().clear()

    def tearDown(self):
        app._load_table_raw.clear()
        app._load_partial_state().clear()

    def _load(self, db, name="ga_channel_daily"):
        with _Patch(app, get_supabase_client=lambda: db), mock.patch("time.sleep", lambda *_: None):
            app._load_table_raw.clear()
            return app._load_table_uncached(name)

    def test_every_table_has_primary_key_order(self):
        missing = [t for t in app.TABLES if not app.LOAD_ORDER.get(t)]
        self.assertEqual(missing, [])                                  # 정렬 없는 표 0개

    def test_order_matches_saved_conflict_keys(self):
        src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "app.py"),
                   encoding="utf-8").read()
        calls = {}
        for m in re.finditer(r'save_(?:table|then_prune)\(\s*"([a-z_]+)",', src):
            # 호출 뒤 400자 안의 문자열 상수들 — 그중 하나가 on_conflict 키
            calls.setdefault(m.group(1), set()).update(re.findall(r'"([a-z_,]+)"', src[m.end():m.end() + 400]))
        calls.setdefault("ad_creative_daily", set()).add(app.AD_CREATIVE_KEY_ADSET)
        checked = 0
        for t, lits in calls.items():
            if t not in app.LOAD_ORDER:
                continue
            self.assertIn(",".join(app.LOAD_ORDER[t]), lits, t)          # 저장 키 = 정렬 키
            checked += 1
        self.assertGreaterEqual(checked, 20)

    def test_normal_load_unchanged(self):
        rows = _ga_rows(2500)
        db = _FakeDB(rows)
        df = self._load(db)
        self.assertEqual(len(df), 2500)
        self.assertEqual(float(df["sessions"].sum()), 2500.0)          # 숫자 그대로
        self.assertEqual(app.load_partial_badge_html(), "")             # 배지 없음
        self.assertTrue(set(db.order_log["ga_channel_daily"])
                        >= {"report_date", "source_medium", "user_type"})

    def test_page_failure_turns_on_badge(self):
        db = _FakeDB(_ga_rows(2500), fail_lo=1000)
        df = self._load(db)
        self.assertLess(len(df), 2500)
        self.assertIn("ga_channel_daily", app._load_partial_state())
        self.assertIn(app.LOAD_PARTIAL_LABEL, app.load_partial_badge_html())

    def test_overlap_is_deduped_without_badge(self):
        # 받는 사이 앞쪽에 행이 끼어 경계가 뒤로 밀림 → 같은 행이 두 번 온다. 하나만 남기면 다 받은 것.
        db = _FakeDB(_ga_rows(2500), shift_lo=1000)
        df = self._load(db)
        key = ["report_date", "source_medium", "user_type"]
        self.assertEqual(int(df.duplicated(subset=key).sum()), 0)      # 겹친 행은 한 번만
        self.assertEqual(len(df), 2500)
        self.assertEqual(app.load_partial_badge_html(), "")

    def test_skipped_rows_turn_on_badge(self):
        # 받는 사이 앞쪽 행이 지워져 경계가 앞으로 밀림 → 한 행을 못 받는다 → 부분 데이터
        db = _FakeDB(_ga_rows(2500))
        db.page = (lambda name, lo, hi, _r=db.rows:
                   [dict(r) for r in _r[(lo + 1 if lo >= 1000 else lo):(hi + 2 if lo >= 1000 else hi + 1)]])
        df = self._load(db)
        self.assertEqual(len(df), 2499)
        self.assertEqual(app._load_partial_state()["ga_channel_daily"]["got"], 2499)
        self.assertIn(app.LOAD_PARTIAL_LABEL, app.load_partial_badge_html())

    def test_verify_keeps_rows_with_null_keys(self):
        rows = [{"report_date": "2026-01-01", "channel": "a", "creative": "x", "source": "s", "adset": None},
                {"report_date": "2026-01-01", "channel": "a", "creative": "x", "source": "s", "adset": None}]
        df = app._load_verify("ad_creative_daily", "ad_creative_daily", rows, 2)
        self.assertEqual(len(df), 2)                                    # 키가 빈 행은 중복으로 안 봄


# ── #13 KPI VAT 표기(계산은 그대로) ─────────────────────────────────────
class P13VatLabels(unittest.TestCase):
    def _df(self):
        return pd.DataFrame([{"channel": "메타", "impressions": 1000, "clicks": 50, "cost_incl_vat": 110000.0,
                              "cost_excl_vat": 100000.0, "conversions": 4, "revenue": 440000.0}])

    def test_values_unchanged_and_labels(self):
        k = app.add_kpis(self._df()).iloc[0]
        self.assertAlmostEqual(k["cpc"], 2200.0)          # VAT 포함 ÷ 클릭 (그대로)
        self.assertAlmostEqual(k["cpa"], 25000.0)         # VAT 제외 ÷ 전환 (그대로 — 팀 합의 전 변경 금지)
        self.assertAlmostEqual(k["roas"], 400.0)          # 매출 ÷ VAT 포함
        cols = list(app.korify(app.add_kpis(self._df())).columns)
        for lbl in ("CPC(VAT+)", "CPA(VAT제외)", "ROAS(%·VAT+)"):
            self.assertIn(lbl, cols)
        self.assertNotIn("CPA", cols)

    def test_tooltips(self):
        self.assertIn("VAT 제외", app._kpi_th_title("CPA(VAT제외)"))
        self.assertIn("VAT 포함", app._kpi_th_title("ROAS(%·VAT+)"))
        self.assertIn("VAT 포함", app._kpi_th_title("가입당비용"))
        self.assertEqual(app._kpi_th_title("노출수"), "")
        got = []
        with _Patch(app.components, html=lambda h, **k: got.append(h)), \
                _Patch(app.st, markdown=lambda h, **k: got.append(str(h))):
            app.render_html_table(app.korify(app.add_kpis(self._df())))          # 정렬 없는 표(st.markdown)
            k = app.add_kpis(self._df())
            app.render_html_table(app.korify(k), raw=k)                          # 정렬 표(iframe)
        self.assertEqual(len([h for h in got if 'title="광고비(VAT 제외)' in h]), 2)

    def test_creative_sort_keys_follow_labels(self):
        self.assertIn(app.KOR_COLS["cpc"], app.CREATIVE_SORT_COLS)
        self.assertIn(app.KOR_COLS["roas"], app.CREATIVE_SORT_COLS)
        self.assertNotIn("ROAS(%)", app.CREATIVE_SORT_COLS)


# ── v3 검수 잔여 3건 ────────────────────────────────────────────────
class _DelFail:
    """delete()…execute()에서 실패하는 가짜 Supabase 클라이언트."""

    def table(self, name):
        return self

    def delete(self):
        return self

    def __getattr__(self, k):
        if k == "execute":
            def _x():
                raise RuntimeError("delete timeout (테스트)")
            return _x
        return lambda *a, **kw: self


class V3Residues(unittest.TestCase):
    def setUp(self):
        app._SAVE_WARNINGS.pop("ad_creative_daily", None)
        app.st.session_state.pop("ad_creative_no_adset", None)
        app.st.session_state.pop("ad_creative_no_campaign", None)

    def tearDown(self):
        self.setUp()

    def test_legacy_campaignless_retry_keeps_null_key_warning(self):
        legacy_cols = pd.DataFrame(columns=["report_date", "channel", "creative", "source",
                                            "impressions", "clicks", "cost_incl_vat"])
        df = pd.DataFrame([
            {"report_date": "2026-12-01", "channel": "메타", "creative": "a", "source": "meta_api",
             "campaign": "c", "adset": "", "impressions": 10, "clicks": 1, "cost_incl_vat": 1.0},
            {"report_date": "2026-12-01", "channel": "메타", "creative": None, "source": "meta_api",
             "campaign": "c", "adset": "", "impressions": 20, "clicks": 2, "cost_incl_vat": 2.0}])
        calls, purge = [], []

        def _save(name, d, key, src):
            calls.append("campaign" in d.columns)
            return 0 if "campaign" in d.columns else len(d)      # campaign 열이 없는 옛 표
        with _Patch(app, load_table=lambda n: legacy_cols if n == "ad_creative_daily" else pd.DataFrame(),
                    save_table=_save, _purge_stale_creative=lambda *a, **k: purge.append(1)):
            n = app.save_ad_creative(df, "test")
        self.assertEqual(calls, [True, False])                          # campaign 빼고 다시 저장
        self.assertEqual(n, 1)
        self.assertIn("키가 빈 행 1개", app._SAVE_WARNINGS.get("ad_creative_daily", ""))
        self.assertEqual(purge, [])

    def test_purge_failure_is_reported(self):
        df = pd.DataFrame([{"report_date": "2026-12-01", "channel": "메타", "creative": "a",
                            "source": "meta_api", "adset": "s", "cost_incl_vat": 1.0}])
        with _Patch(app, load_table=lambda n: pd.DataFrame(),
                    save_table=lambda name, d, key, src: len(d), get_supabase_client=lambda: _DelFail()):
            n = app.save_ad_creative(df, "test")
        self.assertEqual(n, 1)
        self.assertIn("옛 행 정리에 실패", app._SAVE_WARNINGS.get("ad_creative_daily", ""))  # sync_log에 성공으로 안 남음

    def test_sync_marks_purge_failure_as_error(self):
        df = pd.DataFrame([{"report_date": "2026-12-01", "channel": "메타", "creative": "a",
                            "source": "meta_api", "adset": "s", "cost_incl_vat": 1.0}])

        def _save_ac(d, src):
            app._SAVE_WARNINGS["ad_creative_daily"] = "소재 실적은 저장했지만 옛 행 정리에 실패했습니다"
            return len(d)
        fetchers = [("메타", lambda s, e: df)]
        with _Patch(app, save_ad_creative=_save_ac, AD_CREATIVE_FETCHERS=fetchers):
            total, saved, errors = app.sync_ad_creative(pd.DataFrame(), unlimited=True)
        self.assertEqual(total, 1)
        self.assertIn("옛 행 정리", errors.get("메타", ""))         # _bg_start가 '일부 실패'로 기록

    def test_upload_warnings_survive_rerun(self):
        shown = []

        class _SB:
            def __getattr__(self, k):
                return lambda m, *a, **kw: shown.append((k, m))
        app.st.session_state.pop("_flash_notes", None)
        with _Patch(app, _in_st_run=lambda: True), _Patch(app.st, rerun=lambda: None, sidebar=_SB()):
            app._notes_reset()
            app._sidebar_note("키가 빈 행 1개 경고")
            app._rerun_keeping_notes("저장 완료! 1행")
            self.assertEqual(app.st.session_state.get("_flash_notes"),
                             [("success", "저장 완료! 1행"), ("warning", "키가 빈 행 1개 경고")])
            shown.clear()
            app._flash_render()                                          # 다음 실행(rerun 뒤)
        self.assertEqual(shown, [("success", "저장 완료! 1행"), ("warning", "키가 빈 행 1개 경고")])
        self.assertIsNone(app.st.session_state.get("_flash_notes"))      # 한 번만 보인다


# ── v4 검수 수정 3건 + 권장 3건 ───────────────────────────────────────
class _FakeMailLog:
    """mail_log 한 줄 저장소. read_fail/write_fail로 읽기·쓰기 실패를 흉내 낸다."""

    def __init__(self, subject=None):
        self.subject, self.read_fail, self.write_fail, self.writes = subject, False, 0, []

    def table(self, name):
        return _MLQ(self)


class _MLQ:
    def __init__(self, db):
        self.db, self.op, self.row = db, None, None

    def select(self, *a, **k):
        self.op = "select"
        return self

    def eq(self, *a):
        return self

    def limit(self, *a):
        return self

    def upsert(self, row, on_conflict=None):
        self.op, self.row = "upsert", row
        return self

    def execute(self):
        class R:
            pass
        r = R()
        if self.op == "select":
            if self.db.read_fail:
                raise RuntimeError("read timeout (테스트)")
            r.data = [{"subject": self.db.subject}] if self.db.subject is not None else []
            return r
        self.db.writes.append(self.row["subject"])
        if self.db.write_fail > 0:
            self.db.write_fail -= 1
            raise RuntimeError("write timeout (테스트)")
        self.db.subject = self.row["subject"]
        r.data = [self.row]
        return r


class V4Fixes(unittest.TestCase):
    def setUp(self):
        _reset_fail_box()
        box = app._ga_signup_fail_box()
        box["pending"].clear()
        app._load_table_raw.clear()
        app._load_partial_state().clear()

    tearDown = setUp

    def _df(self, err):
        df = pd.DataFrame([{"signups": 0}])
        df.attrs["signup_error"] = err
        return df

    def _rec(self, db, err, d0, d1):
        with _Patch(app, get_supabase_client=lambda: db):
            return app._ga_signup_record("channel", self._df(err), d0, d1)

    def _fail_in(self, db, a, b):
        app._ga_signup_fail_cached.clear()
        with _Patch(app, get_supabase_client=lambda: db):
            return app.ga_signup_fail_in("channel", a, b)

    # 1) 쓰기가 한 번 실패해도 다음 기록 때 같은 결과면 다시 쓴다
    def test_write_failure_is_retried(self):
        db = _FakeMailLog()
        db.write_fail = 1
        d = date(2026, 12, 3)
        self._rec(db, "quota", d, d)
        self.assertIsNone(db.subject)                                   # 첫 쓰기 실패
        self.assertTrue(app._ga_signup_fail_box()["dirty"]["channel"])
        self.assertEqual(self._fail_in(db, d, d), [d])                  # 화면은 그동안도 실패로 보임
        self._rec(db, "quota", d, d)                                    # 같은 결과로 다시 기록
        self.assertEqual(db.subject, "2026-12-03")                      # 이번엔 표에 남음
        self.assertFalse(app._ga_signup_fail_box()["dirty"]["channel"])
        _reset_fail_box()                                               # '재시작' — 메모리 비움
        app._ga_signup_fail_box()["pending"].clear()
        self.assertEqual(self._fail_in(db, d, d), [d])                  # 표 기록으로 계속 실패 표시

    # 2) 표를 못 읽으면 쓰지 않는다(옛 실패 날짜 보존), 읽히면 그때 합쳐 쓴다
    def test_read_failure_does_not_overwrite(self):
        db = _FakeMailLog(subject="2026-11-01~2026-11-02")
        db.read_fail = True
        self._rec(db, None, date(2026, 12, 3), date(2026, 12, 3))       # 성공 기록(지울 것)
        self._rec(db, "quota", date(2026, 12, 5), date(2026, 12, 5))    # 실패 기록(더할 것)
        self.assertEqual(db.writes, [])                                 # 못 읽는 동안엔 한 번도 안 씀
        self.assertEqual(db.subject, "2026-11-01~2026-11-02")           # 옛 날짜 그대로
        self.assertTrue(app._ga_signup_fail_box()["dirty"]["channel"])
        db.read_fail = False
        self._rec(db, None, date(2026, 12, 7), date(2026, 12, 7))
        self.assertEqual(db.subject, "2026-11-01~2026-11-02,2026-12-05")  # 옛 날짜 + 밀린 변경분

    # 3) 첫 페이지가 짧아도 전체 행 수와 맞춰본다
    def test_short_first_page_is_verified(self):
        db = _FakeDB(_ga_rows(900))
        db.total = lambda name: 950                                     # count는 950인데 900행만 옴
        with _Patch(app, get_supabase_client=lambda: db), mock.patch("time.sleep", lambda *_: None):
            app._load_table_raw.clear()
            df = app._load_table_uncached("ga_channel_daily")
        self.assertEqual(len(df), 900)
        self.assertEqual(app._load_partial_state()["ga_channel_daily"]["total"], 950)
        self.assertIn(app.LOAD_PARTIAL_LABEL, app.load_partial_badge_html())
        ok = _FakeDB(_ga_rows(900))                                     # 정상(짧은 표)은 그대로
        app._load_partial_state().clear()
        with _Patch(app, get_supabase_client=lambda: ok):
            app._load_table_raw.clear()
            self.assertEqual(len(app._load_table_uncached("ga_channel_daily")), 900)
        self.assertEqual(app.load_partial_badge_html(), "")

    # 권장 a) 정렬 실패 폴백은 경고를 남긴다
    def test_order_fallback_warns(self):
        db = _FakeDB(_ga_rows(10))
        orig = db.table

        def _table(name):
            q = orig(name)
            _o = q.order

            def _order(col):
                raise RuntimeError("column does not exist (테스트)")
            q.order = _order
            return q
        db.table = _table
        with _Patch(app, get_supabase_client=lambda: db), self.assertLogs("stco", level="WARNING") as cm:
            app._load_table_raw.clear()
            df = app._load_table_uncached("ga_channel_daily")
        self.assertEqual(len(df), 10)
        self.assertTrue(any("정렬 없이" in m for m in cm.output))

    # 권장 b) 퍼널 판정 근거의 가입 문구
    def test_funnel_reason_signup(self):
        self.assertEqual(app._v4_signup_reason(4, 100000.0), " · 가입 4명 (가입 CAC 25,000원)")
        self.assertEqual(app._v4_signup_reason(0, 100000.0), "")
        r = app._v4_signup_reason(0, 100000.0, su_fail=True)
        self.assertIn(FAIL, r)
        self.assertNotIn("0명", r)

    # 권장 c) 부분 적재는 90초 동안 다시 통째로 받지 않는다(배지는 그대로), 캐시 비우면 바로 다시
    def test_partial_negative_cache(self):
        calls = []
        db = _FakeDB(_ga_rows(2500), fail_lo=1000)
        _page = db.page

        def _counting(name, lo, hi):
            calls.append(lo)
            return _page(name, lo, hi)
        db.page = _counting
        with _Patch(app, get_supabase_client=lambda: db), mock.patch("time.sleep", lambda *_: None):
            app._load_table_raw.clear()
            a = app._load_table_uncached("ga_channel_daily")
            n1 = len(calls)
            app._load_partial_state().clear()
            b = app._load_table_uncached("ga_channel_daily")          # 다음 화면
            self.assertEqual(len(calls), n1)                           # 저장소를 다시 안 부름
            self.assertEqual(len(a), len(b))
            self.assertIn(app.LOAD_PARTIAL_LABEL, app.load_partial_badge_html())
            app._load_table_raw.clear("ga_channel_daily")              # 동기화 끝·새로고침
            app._load_table_uncached("ga_channel_daily")
            self.assertGreater(len(calls), n1)                         # 바로 다시 받음
