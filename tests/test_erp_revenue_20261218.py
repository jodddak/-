"""2026-12-18 ERP 일매출 → 자사몰 광고비 비율.
① 붙여넣기 파서: ERP 표 복사(탭)에서 주말 빈칸을 전년동일매출로 잘못 읽지 않는다
② 손으로 쓴 줄('12/2 2,238,251')도 읽는다
③ 엑셀 파서: 날짜 칸 바로 다음 칸이 일매출
④ 저장 → 다시 읽기 왕복, '__ERP매출__' 줄은 예산 집계에 안 섞인다
⑤ 카드: 브검 제외 ÷ ERP 매출, ERP가 기간 끝까지 없으면 마지막 날까지로 자른다
"""
import io
import os
import sys
import unittest
from datetime import date
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import pandas as pd  # noqa: E402
import app  # noqa: E402

ERP_COPY = "\n".join([
    "2026-12-01 (화)\t24,488,536\t46,463,211\t-47.2\t-47.29",
    "2026-12-02 (수)\t2,238,251\t11,877,931\t-81.1\t-81.16",
    "2026-12-05 (토)\t\t2,494,585\t-100\t-100",
    "2026-12-06 (일)\t\t\t\t",
    "2026-12-07 (월)\t38,560,431\t\t\t",
    "\t208,298,682\t181,256,481\t14.92\t",
])


class ParseText(unittest.TestCase):
    def test_erp_grid_copy_weekend_blank_is_zero(self):
        df = app.parse_erp_rev_text(ERP_COPY, 2026)
        m = dict(zip(df["report_date"], df["revenue"]))
        self.assertEqual(m[date(2026, 12, 1)], 24488536)
        self.assertEqual(m[date(2026, 12, 2)], 2238251)
        self.assertEqual(m[date(2026, 12, 5)], 0)      # 전년동일 2,494,585를 집으면 안 됨
        self.assertEqual(m[date(2026, 12, 6)], 0)
        self.assertEqual(m[date(2026, 12, 7)], 38560431)
        self.assertEqual(len(df), 5)                    # 합계 줄은 빠진다

    def test_hand_typed_lines(self):
        df = app.parse_erp_rev_text("12/2 2,238,251\n2026-12-03 12443499원\n12월 4일 23,077,318\n12/5 0", 2026)
        m = dict(zip(df["report_date"], df["revenue"]))
        self.assertEqual(m, {date(2026, 12, 2): 2238251, date(2026, 12, 3): 12443499,
                             date(2026, 12, 4): 23077318, date(2026, 12, 5): 0})

    def test_spaces_after_weekday(self):
        df = app.parse_erp_rev_text("2026-12-08 (화) 14,462,267", 2026)
        self.assertEqual(float(df["revenue"].iloc[0]), 14462267)

    def test_garbage(self):
        self.assertTrue(app.parse_erp_rev_text("일자 일매출\n합계 1,000", 2026).empty)


class ParseExcel(unittest.TestCase):
    def test_next_cell_is_revenue(self):
        raw = pd.DataFrame([
            ["일자", "일매출", "전년동일매출", "신장율"],
            [pd.Timestamp("2026-12-04"), 23077318, 2367351, 874.8],
            ["2026-12-05 (토)", None, 2494585, -100],
            [None, 208298682, 181256481, 14.92],
        ])
        buf = io.BytesIO()
        raw.to_excel(buf, header=False, index=False)
        buf.seek(0)
        df = app.parse_erp_rev_excel(buf)
        m = dict(zip(df["report_date"], df["revenue"]))
        self.assertEqual(m, {date(2026, 12, 4): 23077318, date(2026, 12, 5): 0})


class Storage(unittest.TestCase):
    def test_roundtrip_and_budget_filter(self):
        saved = {}

        def fake_save(name, df, on_conflict, src):
            saved["df"] = df.copy()
            return len(df)
        df = app.parse_erp_rev_text(ERP_COPY, 2026)
        with mock.patch.object(app, "save_table", fake_save):
            self.assertEqual(app.save_erp_rev(df, "t"), 5)
        rows = saved["df"]
        self.assertTrue(rows["channel"].str.startswith("__").all())     # 예산 집계 필터(__ 시작)에 걸림
        self.assertEqual(set(rows["scope"]), {"자사몰"})
        s = app.erp_rev_daily(rows)
        self.assertEqual(s[date(2026, 12, 7)], 38560431)
        self.assertEqual(s[date(2026, 12, 5)], 0)
        self.assertEqual(float(s.sum()), 24488536 + 2238251 + 38560431)


class Card(unittest.TestCase):
    def _df(self):
        return pd.DataFrame([
            {"구분": "자사몰", "매체": "메타", "비용": 9_000_000.0},
            {"구분": "자사몰", "매체": "네이버 브랜드검색광고", "비용": 436_333.0},
            {"구분": "자사몰", "매체": "크리테오", "비용": 1_000_000.0},
            {"구분": "외부몰", "매체": "GFA_외부몰", "비용": 3_000_000.0},
        ])

    def test_ratio_excludes_brand_search_and_external(self):
        s = pd.Series({date(2026, 12, d): 10_000_000.0 for d in range(1, 11)})
        with mock.patch.object(app, "erp_rev_daily", lambda *a, **k: s):
            info = app._cp_erp_ratio(self._df(), None, None, None, None, None,
                                     date(2026, 12, 1), date(2026, 12, 10))
        self.assertAlmostEqual(info["ratio"], 10.0)          # 1,000만 ÷ 1억
        self.assertFalse(info["partial"])
        html = app._cp_erp_card(info)
        self.assertIn("10.0%", html)
        self.assertIn("자사몰 12월 매출/광고비 비율", html)
        self.assertIn("12/1~12/10 매출 ₩100,000,000<br>목표 14%", html)
        self.assertNotIn("B0431A", html)                     # 14% 이하라 빨간색 아님

    def test_partial_period_recomputes_spend_to_last_day(self):
        s = pd.Series({date(2026, 12, d): 5_000_000.0 for d in range(1, 9)})   # 12/8까지만
        called = {}

        def fake_frame(ad, ga, mst, mix, bud, start, end):
            called["end"] = end
            return (pd.DataFrame([{"구분": "자사몰", "매체": "메타", "비용": 8_000_000.0}]), {}, {}, {}, 1)
        with mock.patch.object(app, "erp_rev_daily", lambda *a, **k: s), \
                mock.patch.object(app, "_cp_media_frame", fake_frame):
            info = app._cp_erp_ratio(self._df(), None, None, None, None, None,
                                     date(2026, 12, 1), date(2026, 12, 10))
        self.assertEqual(called["end"], date(2026, 12, 8))
        self.assertAlmostEqual(info["ratio"], 20.0)
        self.assertTrue(info["partial"])
        html = app._cp_erp_card(info)
        self.assertIn("12/1~12/8 매출 ₩40,000,000<br>목표 14%", html)
        self.assertIn("B0431A", html)                        # 14% 넘으면 빨간색

    def test_no_erp(self):
        with mock.patch.object(app, "erp_rev_daily", lambda *a, **k: pd.Series(dtype=float)):
            self.assertIsNone(app._cp_erp_ratio(self._df(), None, None, None, None, None,
                                                date(2026, 12, 1), date(2026, 12, 10)))
        self.assertIn("ERP 매출 미입력", app._cp_erp_card(None))
        self.assertIn("자사몰 12월 매출/광고비 비율",
                      app._cp_erp_card(None, date(2026, 12, 1), date(2026, 12, 17)))


if __name__ == "__main__":
    unittest.main()


class YearToDate(unittest.TestCase):
    """연간 누적 = (1~11월 기준값 + 12월 광고비) ÷ (1~11월 기준값 매출 + 12월 ERP 매출), 브검 제외."""

    def setUp(self):
        app._lt_memo().clear()

    def _budget(self):
        return pd.DataFrame([
            {"scope": "자사몰", "channel": app.ERP_YTD_MONTH, "year": 2026, "month": 0, "budget_cost": 11},
            {"scope": "자사몰", "channel": app.ERP_YTD_REV, "year": 2026, "month": 0, "budget_cost": 3_071_519_168},
            {"scope": "자사몰", "channel": app.ERP_YTD_SPEND, "year": 2026, "month": 0, "budget_cost": 407_661_168},
        ])

    def test_matches_excel_h27(self):
        s = pd.Series({date(2026, 12, d): v for d, v in [(1, 200_000_000.0), (17, 8_298_682.0)]}
                      | {date(2026, 12, d): 0.0 for d in range(2, 17)})
        dec = pd.DataFrame([{"구분": "자사몰", "매체": "메타", "비용": 33_469_787.0},
                            {"구분": "자사몰", "매체": "네이버 브랜드검색광고", "비용": 436_333.0}])
        with mock.patch.object(app, "erp_rev_daily", lambda *a, **k: s):
            info = app.erp_ytd_ratio(None, None, None, None, self._budget(), today=date(2026, 12, 18),
                                     reuse=(date(2026, 12, 1), date(2026, 12, 17), dec))
        self.assertEqual(info["last"], date(2026, 12, 17))
        self.assertAlmostEqual(info["rev"], 3_279_817_850)
        self.assertAlmostEqual(info["spend"], 441_130_955)          # 브검 436,333 제외
        self.assertEqual(f"{info['ratio']:.1f}", "13.4")
        html = app._cp_erp_ytd_card(info)
        self.assertIn("13.4%", html)
        self.assertIn("자사몰 연간 누적 매출/광고비 비율", html)
        self.assertIn("1/1~12/17 매출 ₩3,279,817,850<br>목표 14%", html)

    def test_no_base_uses_erp_from_jan1(self):
        s = pd.Series({date(2027, 1, 1): 10_000_000.0, date(2027, 1, 2): 10_000_000.0})
        called = {}

        def fake_frame(ad, ga, mst, mix, bud, start, end):
            called["range"] = (start, end)
            return (pd.DataFrame([{"구분": "자사몰", "매체": "메타", "비용": 3_000_000.0}]), {}, {}, {}, 1)
        with mock.patch.object(app, "erp_rev_daily", lambda *a, **k: s), \
                mock.patch.object(app, "_cp_media_frame", fake_frame), \
                mock.patch.object(app, "load_table", lambda n: pd.DataFrame()):
            info = app.erp_ytd_ratio(None, None, None, None, None, today=date(2027, 1, 3))
        self.assertEqual(called["range"], (date(2027, 1, 1), date(2027, 1, 2)))
        self.assertAlmostEqual(info["ratio"], 15.0)
        self.assertIsNone(info["base"])

    def test_save_rows(self):
        saved = {}
        with mock.patch.object(app, "save_table", lambda n, df, oc, src: saved.setdefault("df", df) is not None and 3):
            app.save_erp_ytd_base(2026, 11, 3_071_519_168, 407_661_168)
        b = app.erp_ytd_base(2026, saved["df"])
        self.assertEqual(b, {"month": 11, "rev": 3_071_519_168, "spend": 407_661_168})
        self.assertTrue(saved["df"]["channel"].str.startswith("__").all())


class YearToDateGaps(unittest.TestCase):
    def setUp(self):
        app._lt_memo().clear()

    def test_gap_hides_ratio(self):
        s = pd.Series({date(2026, 12, d): 10_000_000.0 for d in range(1, 18)})   # 기준값 없이 12월만
        frame = (pd.DataFrame([{"구분": "자사몰", "매체": "메타", "비용": 400_000_000.0}]), {}, {}, {}, 1)
        with mock.patch.object(app, "erp_rev_daily", lambda *a, **k: s), \
                mock.patch.object(app, "_cp_media_frame", lambda *a, **k: frame), \
                mock.patch.object(app, "load_table", lambda n: pd.DataFrame()):
            info = app.erp_ytd_ratio(None, None, None, None, None, today=date(2026, 12, 18))
        self.assertIsNone(info["ratio"])
        self.assertEqual(len(info["missing"]), 334)
        self.assertIn("빠진 날 334일", app._cp_erp_ytd_card(info))
