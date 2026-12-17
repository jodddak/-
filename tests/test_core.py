"""핵심 로직 골든 테스트(2026-12-16 리뷰 P2-23) — 지금 동작을 그대로 못박아 둔다.

실행:  python -m unittest discover -s tests -v   (저장소 루트에서)
app.py를 그대로 import하므로 Streamlit 'bare mode' 경고가 나오지만 무시해도 된다.
값이 바뀌어야 하는 정책 변경(판정 기준·KPI 정의 등)을 할 때만 기대값을 고친다.
"""
import io
import os
import sys
import unittest
from datetime import date

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import pandas as pd  # noqa: E402
import app  # noqa: E402


class AddKpis(unittest.TestCase):
    def test_values(self):
        df = pd.DataFrame([
            {"impressions": 1000, "clicks": 50, "cost_incl_vat": 110000, "cost_excl_vat": 100000,
             "conversions": 5, "revenue": 440000},
            {"impressions": 0, "clicks": 0, "cost_incl_vat": 0, "cost_excl_vat": 0,
             "conversions": 0, "revenue": 10000}])
        k = app.add_kpis(df)[["ctr", "cpc", "cpa", "cvr", "roas", "aov"]].round(4).values.tolist()
        # CPC·ROAS는 VAT 포함, CPA는 VAT 제외(P2-13: 계산 그대로, 이름·툴팁에 표기)
        self.assertEqual(k[0], [5.0, 2200.0, 20000.0, 10.0, 400.0, 88000.0])
        # 2026-12-17 후속 배치(사용자 승인 정책 변경): 비용 0·매출>0이면 ROAS는 계산 불가(NaN, 화면 '—')
        self.assertEqual(k[1][:4] + k[1][5:], [0.0, 0.0, 0.0, 0.0, 0.0])
        self.assertTrue(pd.isna(k[1][4]))
        both0 = app.add_kpis(pd.DataFrame([{"impressions": 0, "clicks": 0, "cost_incl_vat": 0,
                                            "cost_excl_vat": 0, "conversions": 0, "revenue": 0}]))
        self.assertEqual(float(both0["roas"].iloc[0]), 0.0)          # 둘 다 0이면 0% 그대로


class CrJudge(unittest.TestCase):
    CASES = [
        (("신규", 50000, 0, 0, 5, None, 10), "학습 중"),
        (("리타겟팅", 150000, 1, 80, 12, None, 300), "OFF 권장"),
        (("신규", 120000, 4, 350, 15, None, 200), "증액 검토"),
        (("신규", 20000, 2, 500, 3, None, 30), "확장 테스트"),
        (("리타겟팅", 100000, 3, 320, 10, None, 150), "증액 검토"),
    ]

    def test_labels(self):
        for args, want in self.CASES:
            with self.subTest(args=args):
                self.assertEqual(app.cr_judge(*args)[0], want)


class ChannelNorm(unittest.TestCase):
    def test_canon(self):
        want = {"카카오": "카카오톡 플친", "메타 (자사몰)": "메타", "GFA": "네이버 GFA",
                "네이버 GFA_외부몰": "네이버 GFA_외부몰", "브랜드검색": "네이버 브랜드검색광고",
                "맨즈탭": "네이버 맨즈탭", "크리테오": "크리테오", "구글": "구글"}
        for k, v in want.items():
            with self.subTest(k=k):
                self.assertEqual(app._v4_canon_channel(k), v)

    def test_names(self):
        self.assertEqual(app._creative_image_key("261201_파인울수트네이비 (1)"), "261201_파인울수트네이비")
        self.assertEqual(app._gc_tgt_norm(" 방문자 180일 (리타겟팅) "), "방문자180일(리타겟팅)")


class ReportDate(unittest.TestCase):
    def test_from_name(self):
        self.assertEqual(app.report_date_from_name("STCO_주간리포트_261214.xlsx"), date(2026, 12, 14))
        self.assertEqual(app.report_date_from_name("report_2026-12-08.xlsx"), date(2026, 12, 8))
        self.assertIsNone(app.report_date_from_name("nodate.xlsx"))


class _F(io.BytesIO):
    def __init__(self, data: bytes, name: str):
        super().__init__(data)
        self.name = name

    def getvalue(self):
        return super().getvalue()


class MediaReportParser(unittest.TestCase):
    CSV = ("기간,캠페인 이름,노출,클릭,총 비용\n"
           "2026.12.01,STCO_자사몰_베스트_MO,1000,10,\"11,000\"\n"
           "2026.12.01,STCO_자사몰_베스트_PC,500,5,\"5,500\"\n"
           "2026.12.02,STCO_MKT_데일리,999,9,\"9,999\"\n"
           "2026.12.02,STCO_외부몰_베스트,300,3,3300\n").encode("utf-8")

    def test_daily_fold(self):
        out = app.parse_media_report_file(_F(self.CSV, "GFA_자사몰_1201.csv")).to_dict("records")
        self.assertEqual(out, [
            {"report_date": date(2026, 12, 1), "channel": "네이버 GFA", "cost_incl_vat": 16500,
             "impressions": 1500, "clicks": 15},
            # 마케팅팀 STCO_MKT_데일리는 빠지고, 외부몰 캠페인은 GFA_외부몰로 간다
            {"report_date": date(2026, 12, 2), "channel": "네이버 GFA_외부몰", "cost_incl_vat": 3300,
             "impressions": 300, "clicks": 3}])


class SpendResolve(unittest.TestCase):
    def test_brand_search(self):
        r = app._resolve_spend_rows([
            {"source": "naver_api", "impressions": 400, "clicks": 200, "cost_incl_vat": 0},
            {"source": "contract", "impressions": 0, "clicks": 0, "cost_incl_vat": 27500}], "네이버 브랜드검색광고")
        self.assertEqual((r["impressions"], r["clicks"], r["cost_incl_vat"]), (400.0, 200.0, 27500.0))

    def test_api_zero_is_final(self):
        r = app._resolve_spend_rows([
            {"source": "budget_prorate", "impressions": 0, "clicks": 0, "cost_incl_vat": 50000},
            {"source": "meta_api", "impressions": 0, "clicks": 0, "cost_incl_vat": 0}], "메타")
        self.assertEqual(r["cost_incl_vat"], 0.0)


class UploadCap(unittest.TestCase):
    def test_constants(self):
        self.assertEqual(app.MAX_UPLOAD_MB, 100)
        self.assertGreaterEqual(app.MAX_UPLOAD_ROWS, 100_000)
        cfg = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".streamlit", "config.toml"),
                   encoding="utf-8").read()
        self.assertIn(f"maxUploadSize = {app.MAX_UPLOAD_MB}", cfg)

    def test_row_cap_blocks_upload_save(self):
        raw = app._supabase_raw_client
        app._supabase_raw_client = lambda: None
        try:
            big = pd.DataFrame({"report_date": ["2026-12-01"] * (app.MAX_UPLOAD_ROWS + 1),
                                "channel": [f"c{i}" for i in range(app.MAX_UPLOAD_ROWS + 1)],
                                "source": "manual", "cost_incl_vat": 1.0})
            self.assertEqual(app.save_table("ad_spend_daily", big, "report_date,channel,source", "x.xlsx"), 0)
            self.assertIn("상한", app._SAVE_ERRORS.get("ad_spend_daily", ""))
        finally:
            app._supabase_raw_client = raw


class SaveRetry(unittest.TestCase):
    def test_transient_error_retried(self):
        calls = {"n": 0}

        class Q:
            def upsert(self, *a, **k):
                return self

            def execute(self):
                calls["n"] += 1
                if calls["n"] == 1:
                    raise OSError("[Errno 11] Resource temporarily unavailable")
                return None

        class C:
            def table(self, name):
                return Q()

        raw = app._supabase_raw_client
        app._supabase_raw_client = lambda: C()
        try:
            n = app.save_table("ad_spend_daily", pd.DataFrame([{"report_date": "2026-12-01", "channel": "메타",
                                                               "source": "meta_api", "cost_incl_vat": 1.0}]),
                               "report_date,channel,source", "test")
        finally:
            app._supabase_raw_client = raw
        self.assertEqual((n, calls["n"]), (1, 2))      # 한 번 실패 → 다시 보내서 저장


if __name__ == "__main__":
    unittest.main(verbosity=2)
