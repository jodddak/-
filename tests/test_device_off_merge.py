"""디바이스 TOTAL 세부 타겟팅 버튼 'X'·'X - OFF' 합치기 (2026-12-22).
실행: python -m unittest discover -s tests -v
"""
import os
import sys
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import app  # noqa: E402


class MergeOffLabel(unittest.TestCase):
    def test_off_merged_into_live(self):
        live = {"쇼핑 관심타겟 (신규)", "방문자 180일 (리타겟팅)"}
        self.assertEqual(app.gc_merge_off_label("쇼핑 관심타겟 (신규) - OFF", live), "쇼핑 관심타겟 (신규)")
        self.assertEqual(app.gc_merge_off_label("방문자 180일 (리타겟팅) - OFF", live), "방문자 180일 (리타겟팅)")

    def test_all_off_group_stays_off(self):
        live = {"쇼핑 관심타겟 (신규)"}
        lab = "쇼핑관심타겟_윈터3 (신규) · 윈터페스티벌 - OFF"
        self.assertEqual(app.gc_merge_off_label(lab, live), lab)

    def test_live_label_unchanged(self):
        self.assertEqual(app.gc_merge_off_label("쇼핑 관심타겟 (신규)", {"x"}), "쇼핑 관심타겟 (신규)")


if __name__ == "__main__":
    unittest.main()
