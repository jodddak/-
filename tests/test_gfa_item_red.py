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


class GroupOnMap(unittest.TestCase):
    """그룹명 버튼도 표의 ON/OFF를 따른다 — 베스트 PC·MO를 표에서 끈 뒤 버튼이 켜진 채 남았다(2026-12-23)."""

    def test_all_rows_off_means_group_off(self):
        m = app.gc_group_on_map([
            (app.GFA_PC_OWN, "방문자 180일 (리타겟팅) · 베스트", False),
            (app.GFA_PC_OWN, "방문자 180일 (리타겟팅) · 베스트 - OFF", False),
            (app.GFA_MO_OWN, "방문자 180일 (리타겟팅)", False),
            (app.GFA_MO_OWN, "방문자 180일 (리타겟팅)", True)])
        self.assertEqual(m, {(app.GFA_PC_OWN, "방문자 180일 (리타겟팅) · 베스트"): False,
                             (app.GFA_MO_OWN, "방문자 180일 (리타겟팅)"): True})

    def test_unknown_and_other_media_skipped(self):
        self.assertEqual(app.gc_group_on_map([(app.GFA_PC_OWN, "A", None), (app.META_OWN_TAB, "B", True)]), {})


class ManualAcrossCampaignNames(unittest.TestCase):
    """매체 이름으로 끈 값이 GA 표기 캠페인 줄에도 먹는다(베스트 '오늘' 화면, 2026-12-23)."""

    def _k(self, camp, tgt="방문자180일", tab=None, cre="261208_파인울수트그레이"):
        return (tab or app.GFA_MO_OWN, app._creative_image_key(cre), app._gc_manual_target_key(camp, tgt))

    def _hit(self, man, camp, tgt="방문자180일", tab=None):
        return app._gc_manual_hit(man, (tab or app.GFA_MO_OWN, "261208_파인울수트그레이"), camp, tgt)

    def test_ga_name_finds_media_name(self):
        man = {self._k("STCO_자사몰_베스트_MO"): ("OFF", "2026-12-23 17:00"),
               ("__live_date__", app.GFA_MO_OWN): "2026-12-21 14:27"}
        self.assertEqual(self._hit(man, "베스트_전환_MO"), ("OFF", "2026-12-23 17:00"))
        self.assertEqual(self._hit(man, "STCO_자사몰_베스트_MO"), ("OFF", "2026-12-23 17:00"))
        self.assertIsNone(self._hit(man, "수트_전환_MO"))                     # 다른 캠페인
        self.assertIsNone(self._hit(man, "베스트_전환_MO", tgt="쇼핑관심타겟"))   # 다른 그룹
        self.assertIsNone(self._hit(man, "베스트_전환_PC", tab=app.GFA_PC_OWN))   # 다른 기기

    def test_latest_wins(self):
        man = {self._k("베스트_전환_MO"): ("OFF", "2026-12-23 17:20"),
               self._k("STCO_자사몰_베스트_MO"): ("ON", "2026-12-28 09:00")}
        self.assertEqual(self._hit(man, "베스트_전환_MO")[0], "ON")
        self.assertEqual(self._hit(man, "STCO_자사몰_베스트_MO")[0], "ON")

    def test_other_media_exact_only(self):
        man = {self._k("STCO_베스트", tab=app.META_OWN_TAB): ("OFF", "2026-12-23 17:00")}
        self.assertIsNone(self._hit(man, "베스트_전환", tab=app.META_OWN_TAB))

    def test_cr_onoff_uses_it_over_older_live_list(self):
        man = {self._k("STCO_자사몰_베스트_MO"): ("OFF", "2026-12-23 17:00"),
               ("__live__", app.GFA_MO_OWN): {app._gc_tgt_norm("베스트"): {"261208_파인울수트그레이"}},
               ("__live_date__", app.GFA_MO_OWN): "2026-12-21 14:27"}
        row = pd.Series({"cre_name": "261208_파인울수트그레이", "cre_title": "", "target": "방문자180일",
                         "campaign": "베스트_전환_MO"})
        self.assertEqual(app.cr_onoff(app.GFA_MO_OWN, row, {}, {}, {}, {}, man)[1], False)


class LastDatesSkipInventory(unittest.TestCase):
    """손으로 등록한 실적 0 소재의 날짜를 '업로드 리포트 최신 날짜'로 세지 않는다(2026-12-24)."""

    def test_inventory_rows_ignored(self):
        df = pd.DataFrame([
            dict(channel=app.GFA_PC_EXT, report_date="2026-12-23", source="report"),
            dict(channel=app.GFA_PC_EXT, report_date="2026-12-24", source="creative_inventory"),
            dict(channel="메타", report_date="2026-12-23", source=None)])
        got = app._creative_last_dates(df)
        self.assertEqual({str(v) for v in got.values()}, {"2026-12-23"})
        self.assertEqual(len(app._creative_last_dates(df.drop(columns="source"))), 2)


if __name__ == "__main__":
    unittest.main()
