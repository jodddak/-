"""GFA 품목 버튼도 메타처럼 — 그 품목에 켜진 소재가 없으면 빨간 OFF (2026-12-21).
실행: python -m unittest discover -s tests -v
"""
import os
import sys
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import pandas as pd  # noqa: E402
import app  # noqa: E402

MO, PC = app.GFA_MO_OWN, app.GFA_PC_OWN
WF, SUIT, BF = app.GC_ITEM_WF, app.GC_ITEM_SUIT, app.GC_ITEM_BF


def _rows(spec):
    return pd.DataFrame([dict(channel=ch, campaign=c, camp_list=[c], _seg=app.GC_SEG_RT, _item=it,
                              _media=None, sessions=1.0, conv=0.0, rev=0.0, on=on, creative=nm)
                         for ch, c, it, on, nm in spec])


def _row_on(tab, r):
    return r["on"]


def _left_on(tab, k, v):
    return v.get("on")


def _left_row(v, k):
    return {"target": str(v.get("_adset") or ""), "campaign": v.get("campaign"), "creative": v.get("name") or k[1]}


class ItemOnByRows(unittest.TestCase):
    def setUp(self):
        self.rows = _rows([
            (MO, "STCO_자사몰_윈터페스티벌_MO", WF, False, "a"),
            (MO, "STCO_자사몰_윈터페스티벌_MO", WF, False, "b"),
            (MO, "STCO_자사몰_수트_전환_MO", SUIT, True, "c"),
            (PC, "STCO_자사몰_윈터페스티벌_PC", WF, True, "d"),
        ])

    def test_all_off_item_is_off(self):
        self.assertFalse(app.gc_item_on_by_rows(MO, WF, self.rows, [], _row_on, _left_on, _left_row))
        self.assertTrue(app.gc_item_on_by_rows(MO, SUIT, self.rows, [], _row_on, _left_on, _left_row))

    def test_device_rows_counted_only_for_their_tab(self):
        # PC 윈터 줄이 켜져 있어도 MO 윈터는 꺼진 것 — 디바이스 TOTAL은 둘 다 꺼져야 OFF
        self.assertTrue(app.gc_item_on_by_rows(PC, WF, self.rows, [], _row_on, _left_on, _left_row))
        self.assertFalse(app.gc_item_on_by_rows(MO, WF, self.rows, [], _row_on, _left_on, _left_row))

    def test_unknown_status_counts_as_on(self):
        rows = _rows([(MO, "STCO_자사몰_윈터페스티벌_MO", WF, None, "a")])
        self.assertTrue(app.gc_item_on_by_rows(MO, WF, rows, [], _row_on, _left_on, _left_row))

    def test_left_rows_media_only(self):
        # GA에 못 붙은 매체 줄(실적만 있는 소재)도 본다
        left = [((MO, "x"), dict(name="x", campaign="STCO_자사몰_블랙프라이데이_MO",
                                 campaigns=["STCO_자사몰_블랙프라이데이_MO"], _adset="방문자180일",
                                 cost=1000.0, impressions=10.0, clicks=1.0, on=True,
                                 _by_campaign={"STCO_자사몰_블랙프라이데이_MO": dict(
                                     cost=1000.0, impressions=10.0, clicks=1.0, media_conv=0.0, media_rev=0.0)}))]
        self.assertTrue(app.gc_item_on_by_rows(MO, BF, self.rows, left, _row_on, _left_on, _left_row))
        left[0][1]["on"] = False
        self.assertFalse(app.gc_item_on_by_rows(MO, BF, self.rows, left, _row_on, _left_on, _left_row))

    def test_empty(self):
        self.assertFalse(app.gc_item_on_by_rows(MO, WF, pd.DataFrame(), [], _row_on, _left_on, _left_row))


class WithLiveList(unittest.TestCase):
    """실제 ON/OFF 계산(cr_safe_onoff → 라이브 소재 목록)과 묶어서 — 목록 키워드가 광고그룹 이름이어도
    윈터페스티벌 품목은 OFF, 수트 품목은 ON."""

    def test_adgroup_keyword_list(self):
        man = {("__live__", MO): {"방문자180일": {app._creative_image_key("261203_울40브러시드수트")}},
               ("__live_date__", MO): "2026-12-21 14:27"}

        def media(nm, camp, adset):
            return {"name": nm, "campaigns": [camp], "campaign": camp, "_adset": adset}
        rows = pd.DataFrame([
            dict(channel=MO, campaign="STCO_자사몰_윈터페스티벌_MO", camp_list=["STCO_자사몰_윈터페스티벌_MO"],
                 _seg=app.GC_SEG_RT, _item=WF, target="방문자180일_윈터1", cre_name="261203_트위드자켓",
                 creative="261203_트위드자켓", sessions=1.0, conv=0.0, rev=0.0,
                 _media=media("261203_트위드자켓", "STCO_자사몰_윈터페스티벌_MO", "방문자180일_윈터1")),
            dict(channel=MO, campaign="STCO_자사몰_수트_전환_MO", camp_list=["STCO_자사몰_수트_전환_MO"],
                 _seg=app.GC_SEG_RT, _item=SUIT, target="방문자180일", cre_name="261203_울40브러시드수트",
                 creative="261203_울40브러시드수트", sessions=1.0, conv=0.0, rev=0.0,
                 _media=media("261203_울40브러시드수트", "STCO_자사몰_수트_전환_MO", "방문자180일")),
        ])

        def row_on(tab, r):
            m = r.get("_media") if isinstance(r.get("_media"), dict) else {}
            return app.cr_safe_onoff(tab, r, m, {}, {}, {}, man)[1]
        self.assertFalse(app.gc_item_on_by_rows(MO, WF, rows, [], row_on, _left_on, _left_row))
        self.assertTrue(app.gc_item_on_by_rows(MO, SUIT, rows, [], row_on, _left_on, _left_row))


if __name__ == "__main__":
    unittest.main()
