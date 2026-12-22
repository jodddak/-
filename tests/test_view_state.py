"""보던 화면 유지(2026-12-22) — 접속이 새로 붙어도 메뉴·매체·필터·기간이 그대로."""
import os
import sys
import unittest
from datetime import date

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import app  # noqa: E402

SS = {"nav_page": "소재별 성과", "gc_level": "소재", "gc_media_tab_v2": "네이버 GFA (외부몰)",
      "gcp_preset": "이번 달", "gcp_s_v3": date(2026, 12, 1), "gcp_e_v3": date(2026, 12, 21),
      "_gc_keep_gc_device_네이버 GFA (외부몰)": "PC", "_gc_keep_seg::네이버 GFA (외부몰)": "리타겟팅",
      "_gc_keep_item::네이버 GFA (외부몰)": "TOTAL", "au_uid": "secret@x", "au_tag": "t"}


class View(unittest.TestCase):
    def test_new_session_gets_same_view(self):
        new = {}
        app.view_apply(new, app.view_decode(app.view_encode(app.view_collect(SS))))
        self.assertEqual(new["nav_page"], "소재별 성과")
        self.assertEqual(new["gc_media_tab_v2"], "네이버 GFA (외부몰)")
        self.assertEqual(new["_gc_keep_gc_device_네이버 GFA (외부몰)"], "PC")
        self.assertEqual(new["_gc_keep_seg::네이버 GFA (외부몰)"], "리타겟팅")
        self.assertNotIn("gcp_s_v3", new)       # 프리셋은 날짜를 안 넘긴다 — 날이 바뀌면 새로 계산

    def test_no_login_info_leaves(self):
        self.assertFalse([k for k in app.view_collect(SS) if k.startswith("au_")])

    def test_custom_period(self):
        ss = dict(SS, gcp_preset="직접 지정", gcp_s_v3=date(2026, 11, 3), gcp_e_v3=date(2026, 11, 9))
        new = {}
        app.view_apply(new, app.view_decode(app.view_encode(app.view_collect(ss))))
        self.assertEqual((new["gcp_s_v3"], new["gcp_e_v3"]), (date(2026, 11, 3), date(2026, 11, 9)))
        self.assertEqual(new["gcp_sig_v3"], ("직접 지정",) + tuple(app._cp_range_for("직접 지정")))

    def test_does_not_overwrite_click(self):
        ss = {"gc_media_tab_v2": "크리테오"}
        app.view_apply(ss, {"gc_media_tab_v2": "TOTAL", "gc_level": "소재"})
        self.assertEqual(ss, {"gc_media_tab_v2": "크리테오", "gc_level": "소재"})

    def test_bad_input_ignored(self):
        for t in ("", None, "xxx", "a" * 5000, app.view_encode({"au_role": "master", "gcp_preset": "이상한값",
                                                               "gc_level": 3, "gcp_s_v3": "x"})):
            self.assertEqual(app.view_decode(t), {}, t)
        self.assertEqual(app.view_decode(app.view_encode({"gcp_preset": "직접 지정"})), {})

    def test_length(self):
        self.assertLess(len(app.view_encode(app.view_collect(SS))), 500)


if __name__ == "__main__":
    unittest.main()
