"""매체별 소재 이미지(2026-12-18) — 같은 소재명이라도 GFA 탭엔 GFA 배너, 메타 탭엔 메타 배너.
실행: python -m unittest discover -s tests -v
"""
import os
import sys
import unicodedata
import unittest
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import pandas as pd  # noqa: E402
import app  # noqa: E402

NAME = "261218_울발마칸체크코트"


class SplitTag(unittest.TestCase):
    def test_tag_forms(self):
        for stem, want in [
            (f"{NAME}(GFA)", (NAME, "gfa")),
            (f"{NAME} (GFA)", (NAME, "gfa")),
            (f"{NAME}_(메타)", (NAME, "meta")),
            (f"{NAME}(메타)", (NAME, "meta")),
            (f"{NAME}_GFA", (NAME, "gfa")),
            (f"{NAME}_메타", (NAME, "meta")),
            (f"{NAME}[gfa]", (NAME, "gfa")),
            (f"{NAME}(카카오)", (NAME, "kakao")),
            (f"{NAME}(애드부스트)", (NAME, "adboost")),
        ]:
            self.assertEqual(app._split_img_media_tag(stem), want, stem)

    def test_not_a_media_tag_stays_in_name(self):
        for stem in (NAME, "260807_수피마티셔츠(수정)", "261014_고객감사제2", "261109_컴포트슬랙스_정방형",
                     "GFA"):   # 꼬리표만 있고 소재명이 없으면 떼지 않는다
            self.assertEqual(app._split_img_media_tag(stem), (stem, None), stem)

    def test_nfd_filename_normalized(self):
        # 맥에서 올린 한글 파일명(NFD)도 같은 소재로 본다
        nfd = unicodedata.normalize("NFD", f"{NAME}(메타)")
        self.assertEqual(app._split_img_media_tag(nfd), (NAME, "meta"))


class Families(unittest.TestCase):
    def test_tab_to_family(self):
        self.assertEqual(app._img_media_families(app.GFA_PC_OWN), ["gfa"])
        self.assertEqual(app._img_media_families(app.GFA_MO_EXT), ["gfa"])
        self.assertEqual(app._img_media_families(app.META_OWN_TAB), ["meta"])
        self.assertEqual(app._img_media_families(app.META_ZERO_TAB), ["meta"])
        self.assertEqual(app._img_media_families(app.ADBOOST_TAB), ["adboost", "gfa"])
        self.assertEqual(app._img_media_families("카카오모먼트 PC"), ["kakao", "gfa"])
        self.assertEqual(app._img_media_families("크리테오"), ["criteo", "gfa"])
        self.assertEqual(app._img_media_families("TOTAL"), [])
        self.assertEqual(app._img_media_families(None), [])

    def test_store_name_generic_unchanged(self):
        # 꼬리표 없는 이미지는 예전과 같은 경로 — 기존 이미지가 그대로 붙어야 한다
        self.assertEqual(app._img_store_name(NAME), app._safe_storage_name(NAME))
        self.assertEqual(app._img_store_name(NAME, "gfa"), app._safe_storage_name(NAME) + "__m-gfa")


class PickImage(unittest.TestCase):
    def _row(self):
        return pd.Series({"creative": NAME, "cre_name": NAME, "cre_label": NAME, "cre_date": ""})

    def _idx(self, generic=True, gfa=True, meta=True):
        idx = {}
        if generic:
            idx[app._img_store_name(NAME)] = "U_GENERIC"
        if gfa:
            idx[app._img_store_name(NAME, "gfa")] = "U_GFA"
        if meta:
            idx[app._img_store_name(NAME, "meta")] = "U_META"
        return idx

    def test_each_tab_gets_its_own_banner(self):
        idx = self._idx()
        self.assertEqual(app._gc_pick_image(self._row(), {}, idx, tab=app.GFA_PC_OWN), "U_GFA")
        self.assertEqual(app._gc_pick_image(self._row(), {}, idx, tab=app.GFA_MO_OWN), "U_GFA")
        self.assertEqual(app._gc_pick_image(self._row(), {}, idx, tab=app.META_OWN_TAB), "U_META")
        # 메타가 아닌 매체는 자기 매체용이 없으면 GFA 배너(2026-12-23 요청)
        for tab in ("크리테오", "카카오모먼트", "카카오톡 플친", "구글", "네이버 맨즈탭 (자사몰)"):
            self.assertEqual(app._gc_pick_image(self._row(), {}, idx, tab=tab), "U_GFA", tab)
        idx[app._img_store_name(NAME, "kakao")] = "U_KAKAO"
        self.assertEqual(app._gc_pick_image(self._row(), {}, idx, tab="카카오모먼트"), "U_KAKAO")
        # 탭을 안 주면(예전 호출) 공통 이미지 — 동작이 바뀌지 않는다
        self.assertEqual(app._gc_pick_image(self._row(), {}, idx), "U_GENERIC")

    def test_media_banner_beats_report_and_generic(self):
        idx = self._idx(generic=True, gfa=True, meta=False)
        img_map = {NAME: "U_REPORT"}
        self.assertEqual(app._gc_pick_image(self._row(), img_map, idx, tab=app.GFA_PC_OWN), "U_GFA")
        # 메타용이 없으면 공통(Storage) → 리포트 순서 그대로
        self.assertEqual(app._gc_pick_image(self._row(), img_map, idx, tab=app.META_OWN_TAB), "U_GENERIC")
        self.assertEqual(app._gc_pick_image(self._row(), img_map, {}, tab=app.META_OWN_TAB), "U_REPORT")

    def test_media_only_no_generic(self):
        # 공통이 없어도 메타 탭엔 메타, 나머지 매체엔 GFA. 메타 배너가 다른 매체로 새지 않는다
        idx = self._idx(generic=False, gfa=True, meta=True)
        self.assertEqual(app._gc_pick_image(self._row(), {}, idx, tab=app.META_OWN_TAB), "U_META")
        self.assertEqual(app._gc_pick_image(self._row(), {}, idx, tab="크리테오"), "U_GFA")
        only_meta = self._idx(generic=False, gfa=False, meta=True)
        self.assertIsNone(app._gc_pick_image(self._row(), {}, only_meta, tab="크리테오"))
        only_gfa = self._idx(generic=False, gfa=True, meta=False)
        self.assertIsNone(app._gc_pick_image(self._row(), {}, only_gfa, tab=app.META_OWN_TAB))
        self.assertIsNone(app._gc_pick_image(self._row(), {}, idx, tab="TOTAL"))

    def test_adboost_falls_back_to_gfa(self):
        idx = self._idx(generic=True, gfa=True, meta=True)
        self.assertEqual(app._gc_pick_image(self._row(), {}, idx, tab=app.ADBOOST_TAB), "U_GFA")
        idx[app._img_store_name(NAME, "adboost")] = "U_ADB"
        self.assertEqual(app._gc_pick_image(self._row(), {}, idx, tab=app.ADBOOST_TAB), "U_ADB")

    def test_utm_style_row_matches_media_banner(self):
        # GA 줄은 UTM 작명(타겟팅_날짜_소재명)에서 날짜+소재명으로 찾아온다
        r = pd.Series({"creative": "쇼핑관심타겟_261218_울발마칸체크코트", "cre_name": "울발마칸체크코트",
                       "cre_label": "", "cre_date": "2026-12-18"})
        self.assertEqual(app._gc_pick_image(r, {}, self._idx(), tab=app.GFA_MO_OWN), "U_GFA")
        self.assertEqual(app._gc_pick_image(r, {}, self._idx(), tab=app.META_OWN_TAB), "U_META")


class ColorSuffixNames(unittest.TestCase):
    """2026-12-23 소재 — 이름 끝에 색상이 붙고(_베이지) 카카오는 모양(_정방형)이 더 붙는다."""

    def test_color_names_split_by_media(self):
        n = "261223_이태리수트_베이지"
        self.assertEqual(app._split_img_media_tag(n + "(메타)"), (n, "meta"))
        self.assertEqual(app._split_img_media_tag(n + "(GFA)"), (n, "gfa"))
        idx = {app._img_store_name(n, "gfa"): "G", app._img_store_name(n, "meta"): "M"}
        row = lambda c: pd.Series({"creative": c, "cre_name": c, "cre_label": c, "cre_date": ""})  # noqa: E731
        self.assertEqual(app._gc_pick_image(row(n), {}, idx, tab=app.META_OWN_TAB), "M")
        self.assertEqual(app._gc_pick_image(row(n), {}, idx, tab="크리테오"), "G")
        self.assertEqual(app._gc_pick_image(row(n + "_직각형"), {}, idx, tab="카카오모먼트"), "G")
        self.assertIsNone(app._gc_pick_image(row("261223_이태리수트_와인"), {}, idx, tab="크리테오"))


class _File:
    def __init__(self, name, data=b"x"):
        self.name, self._d = name, data

    def getvalue(self):
        return self._d


class Upload(unittest.TestCase):
    def test_upload_paths_and_keys(self):
        uploaded = []
        bucket = mock.MagicMock()
        bucket.upload.side_effect = lambda path, data, opts: uploaded.append(path)
        bucket.get_public_url.side_effect = lambda path: f"https://x/{path}"
        client = mock.MagicMock()
        client.storage.from_.return_value = bucket
        files = [_File(f"{NAME}(GFA).jpg"), _File(f"{NAME}(메타).jpg"), _File("260807_수피마티셔츠.jpg")]
        with mock.patch.object(app, "get_supabase_client", return_value=client), \
                mock.patch.object(app, "_square_jpeg", side_effect=lambda d: d):
            urls, errs = app.upload_ga_creative_images(files)
        self.assertEqual(errs, [])
        base = app._safe_storage_name(NAME)
        self.assertEqual(uploaded, [f"{app.GC_IMAGE_FOLDER}/{base}__m-gfa.jpeg",
                                    f"{app.GC_IMAGE_FOLDER}/{base}__m-meta.jpeg",
                                    f"{app.GC_IMAGE_FOLDER}/{app._safe_storage_name('260807_수피마티셔츠')}.jpeg"])
        # 매체 이미지는 '소재명 (매체)' — 공백으로 공통 이미지와 가른다
        self.assertEqual(sorted(urls), sorted([f"{NAME} (GFA)", f"{NAME} (메타)", "260807_수피마티셔츠"]))
        generic = {k for k in urls if " " not in k}
        self.assertEqual(generic, {"260807_수피마티셔츠"})

    def test_uploaded_paths_are_found_by_index_stem(self):
        # Storage 목록은 파일명에서 확장자만 뗀 것을 키로 쓴다 — 올린 경로와 찾는 키가 맞아야 한다
        stem = f"{app._img_store_name(NAME, 'gfa')}.jpeg".rsplit(".", 1)[0]
        r = pd.Series({"creative": NAME, "cre_name": NAME, "cre_label": NAME, "cre_date": ""})
        self.assertEqual(app._gc_pick_image(r, {}, {stem: "U"}, tab=app.GFA_PC_OWN), "U")


class StoredIndexPaging(unittest.TestCase):
    """Storage 목록이 1000개에서 잘리면 뒤쪽(최근) 이미지가 '이미지 없음'이 된다."""

    def test_reads_past_first_1000(self):
        names = [f"img{i:05d}.jpeg" for i in range(2005)]
        calls = []

        def _list(folder, opts):
            calls.append((opts.get("offset", 0), opts["limit"]))
            o = opts.get("offset", 0)
            return [{"name": n, "updated_at": "2026-12-18T00:00:00"} for n in names[o:o + opts["limit"]]]

        bucket = mock.MagicMock()
        bucket.list.side_effect = _list
        bucket.get_public_url.side_effect = lambda path: f"https://x/{path}"
        client = mock.MagicMock()
        client.storage.from_.return_value = bucket
        app._gc_stored_image_index.clear()
        try:
            with mock.patch.object(app, "get_supabase_client", return_value=client):
                idx = app._gc_stored_image_index()
        finally:
            app._gc_stored_image_index.clear()
        self.assertEqual(len(idx), 2005)
        self.assertIn("img02004", idx)                    # 2000번째 뒤도 잡힌다
        self.assertEqual([c[0] for c in calls], [0, 1000, 2000])

    def test_first_page_failure_returns_empty(self):
        bucket = mock.MagicMock()
        bucket.list.side_effect = RuntimeError("down")
        client = mock.MagicMock()
        client.storage.from_.return_value = bucket
        app._gc_stored_image_index.clear()
        try:
            with mock.patch.object(app, "get_supabase_client", return_value=client):
                self.assertEqual(app._gc_stored_image_index(), {})
        finally:
            app._gc_stored_image_index.clear()


if __name__ == "__main__":
    unittest.main()
