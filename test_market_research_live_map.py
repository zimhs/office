"""시장조사 탭 — 아이패드 GPS 현장 지도. 다른 탭은 그대로."""
from __future__ import annotations

import unittest
from unittest.mock import patch


class MarketResearchLiveMapTest(unittest.TestCase):
    def setUp(self):
        import market_research_tab as mr

        self.mr = mr

    def test_helpers_and_defaults(self):
        self.assertTrue(callable(self.mr._mr_live_map_html))
        self.assertTrue(callable(self.mr._mr_render_live_map_section))
        self.assertTrue(callable(self.mr._mr_survey_sites_for_map))
        self.assertAlmostEqual(self.mr.MR_LIVE_MAP_DEFAULT_LAT, 37.1995, places=3)
        self.assertAlmostEqual(self.mr.MR_LIVE_MAP_DEFAULT_LON, 126.8310, places=3)
        self.assertIn("아이패드", self.mr.MR_LIVE_MAP_EXPANDER)

    def test_survey_sites_exclude_factory_db(self):
        import pandas as pd

        df = pd.DataFrame(
            [
                {
                    "업체명": "조사가스",
                    "주소": "경기도 화성시 팔탄면 발안로 1",
                    "공급사": "신일가스",
                    "출처": "지역시장조사",
                    "_factory_only": False,
                    "조사일": "2026-01-02",
                    "지역": "화성",
                    "산업단지": "화성발안일반산업단지",
                    "업종": "도금",
                    "사용가스": "LN2",
                    "담당자": "김혁수",
                    "연락처": "010-0000-0000",
                    "비고": "방문",
                },
                {
                    "업체명": "공장만",
                    "주소": "경기도 화성시 동탄대로 2",
                    "공급사": "",
                    "출처": "화성공장등록",
                    "_factory_only": True,
                    "조사일": "",
                    "지역": "화성",
                    "산업단지": "화성동탄일반산업단지",
                    "업종": "제조",
                    "사용가스": "",
                    "담당자": "",
                    "연락처": "",
                    "비고": "",
                },
                {
                    "업체명": "주소없음",
                    "주소": "",
                    "공급사": "A",
                    "출처": "방문조사",
                    "_factory_only": False,
                    "조사일": "",
                    "지역": "화성",
                    "산업단지": "미분류",
                    "업종": "",
                    "사용가스": "",
                    "담당자": "",
                    "연락처": "",
                    "비고": "",
                },
            ]
        )
        sites, skipped = self.mr._mr_survey_sites_for_map(df)
        self.assertEqual([s["name"] for s in sites], ["조사가스", "주소없음"])
        self.assertEqual(sites[0]["sup"], "신일가스")
        self.assertEqual(sites[0]["extra"]["업종"], "도금")
        self.assertEqual(sites[1]["addr"], "화성")
        self.assertEqual(skipped, 1)
        self.assertNotIn("공장만", [s["name"] for s in sites])

    def test_spread_duplicate_coords(self):
        pts = [
            {"lat": 37.2, "lon": 126.83, "name": "A", "how": "approx"},
            {"lat": 37.2, "lon": 126.83, "name": "B", "how": "approx"},
        ]
        out = self.mr._mr_spread_duplicate_coords(pts)
        self.assertNotEqual((out[0]["lat"], out[0]["lon"]), (out[1]["lat"], out[1]["lon"]))

    def test_spread_keeps_kakao_address_coords(self):
        pts = [
            {"lat": 37.16911, "lon": 127.08858, "name": "금강쿼츠", "how": "kakao"},
            {"lat": 37.16911, "lon": 127.08858, "name": "옆건물", "how": "cache"},
        ]
        out = self.mr._mr_spread_duplicate_coords(pts)
        self.assertAlmostEqual(out[0]["lat"], 37.16911, places=5)
        self.assertAlmostEqual(out[0]["lon"], 127.08858, places=5)
        self.assertAlmostEqual(out[1]["lat"], 37.16911, places=5)
        self.assertAlmostEqual(out[1]["lon"], 127.08858, places=5)

    def test_html_uses_ipad_watchposition_and_vworld(self):
        html = self.mr._mr_live_map_html()
        self.assertIn("watchPosition", html)
        self.assertIn("enableHighAccuracy: true", html)
        self.assertIn("geoFrom(window.parent)", html)
        self.assertIn("win.navigator.geolocation", html)
        self.assertIn("아이패드 위치 따라가기", html)
        self.assertIn("내 위치(아이패드)", html)
        self.assertIn("xdworld.vworld.kr", html)
        self.assertIn("leaflet@1.9.4", html)
        self.assertIn("__mrGps", html)
        self.assertIn("setInterval(pullParentGps, 400)", html)
        self.assertIn("height:740px", html)
        self.assertIn("extraWrap", html)
        self.assertIn("showSite", html)
        self.assertIn("공급사", html)
        self.assertIn('createPane("mrSites")', html)
        self.assertIn("interactive: false", html)
        self.assertIn('pane: "mrSites"', html)
        self.assertNotIn("siteList", html)
        self.assertNotIn("표시할 시장조사 업체가 없습니다", html)
        self.assertNotIn("kakao.maps.Map", html)

    def test_geocode_uses_kakao_address_not_complex_centroid(self):
        rows = [
            {
                "name": "(주)금강쿼츠",
                "addr": "경기도 화성시 방교동 835-6번지",
                "sup": "디아이지",
                "extra": {"지역": "화성", "산업단지": "화성동탄일반산업단지"},
            }
        ]
        with patch.object(self.mr, "_mr_load_geocode_cache", return_value={}):
            with patch.object(
                self.mr, "_mr_kakao_geocode_one", return_value=(37.16911, 127.08858)
            ):
                with patch.object(self.mr, "_mr_load_json_cache", return_value={}):
                    with patch.object(self.mr, "_mr_save_geocode_cache"):
                        pts, info = self.mr._mr_geocode_survey_sites(rows, budget=5)
        self.assertEqual(len(pts), 1)
        self.assertAlmostEqual(pts[0]["lat"], 37.16911, places=4)
        self.assertAlmostEqual(pts[0]["lon"], 127.08858, places=4)
        self.assertNotEqual(round(pts[0]["lat"], 3), 37.199)
        self.assertEqual(info["api_hits"], 1)
        self.assertEqual(info["approx"], 0)

    def test_addr_looks_specific_for_lot_and_road(self):
        self.assertTrue(self.mr._mr_addr_looks_specific("경기도 화성시 방교동 835-6번지"))
        self.assertTrue(self.mr._mr_addr_looks_specific("동탄산단6길15-13"))
        self.assertTrue(self.mr._mr_addr_looks_specific("동탄산단6길 19"))
        self.assertFalse(self.mr._mr_addr_looks_specific("화성동탄일반산업단지"))
        self.assertFalse(self.mr._mr_addr_looks_specific("동탄"))
        self.assertFalse(self.mr._mr_addr_looks_specific("평택"))

    def test_kakao_queries_prefix_region_on_short_addr(self):
        qs = self.mr._mr_kakao_query_strings("제3공단3길52", "안성")
        self.assertTrue(any("경기도 안성시" in q and "제3공단3길" in q for q in qs))
        self.assertIn("경기도 안성시 제3공단3길 52", qs)
        full = self.mr._mr_kakao_query_strings("경기도 화성시 방교동 835-6번지", "화성")
        self.assertTrue(all("경기도 안성시" not in q for q in full))
        self.assertFalse(any(q.startswith("경기도 화성시 경기도") for q in full))

    def test_geocode_passes_region_and_avoids_anseong_city_hall(self):
        rows = [
            {
                "name": "유한홀로텍",
                "addr": "제3공단3길52",
                "sup": "",
                "extra": {"지역": "안성"},
            }
        ]
        with patch.object(self.mr, "_mr_load_geocode_cache", return_value={}):
            with patch.object(
                self.mr, "_mr_kakao_geocode_one", return_value=(36.97198, 127.26804)
            ) as kakao:
                with patch.object(self.mr, "_mr_load_json_cache", return_value={}):
                    with patch.object(self.mr, "_mr_save_geocode_cache"):
                        pts, info = self.mr._mr_geocode_survey_sites(rows, budget=5)
        kakao.assert_called()
        self.assertEqual(kakao.call_args.kwargs.get("region"), "안성")
        self.assertAlmostEqual(pts[0]["lat"], 36.97198, places=4)
        self.assertGreater(abs(pts[0]["lat"] - 37.008), 0.02)
        self.assertGreater(abs(pts[0]["lon"] - 127.279), 0.005)

    def test_dongtan_area_coords_are_bangyo_not_posco_theshop(self):
        gen = self.mr.MR_AREA_COORDS["화성동탄일반산업단지"]
        self.assertAlmostEqual(gen[0], 37.167, places=3)
        self.assertAlmostEqual(gen[1], 127.090, places=3)
        hi = self.mr.MR_AREA_COORDS["화성동탄도시첨단산업단지"]
        self.assertAlmostEqual(hi[0], 37.211, places=3)
        self.assertAlmostEqual(hi[1], 127.089, places=3)
        dong = self.mr.MR_AREA_COORDS["동탄"]
        self.assertAlmostEqual(dong[0], 37.167, places=3)
        self.assertAlmostEqual(dong[1], 127.090, places=3)
        lat, lon = self.mr._mr_approx_coords(
            "경기도 화성시 방교동", "화성", "화성동탄일반산업단지"
        )
        self.assertAlmostEqual(lat, 37.167, places=3)
        self.assertAlmostEqual(lon, 127.090, places=3)
        self.assertGreater(abs(lat - 37.199), 0.01)
        self.assertGreater(abs(lon - 127.070), 0.01)

    def test_vague_complex_addr_skips_kakao_and_uses_bangyo_centroid(self):
        rows = [
            {
                "name": "단지업체",
                "addr": "화성동탄일반산업단지",
                "sup": "",
                "extra": {"지역": "화성", "산업단지": "화성동탄일반산업단지"},
            }
        ]
        with patch.object(self.mr, "_mr_load_geocode_cache", return_value={}):
            with patch.object(self.mr, "_mr_kakao_geocode_one") as kakao:
                with patch.object(self.mr, "_mr_load_json_cache", return_value={}):
                    pts, info = self.mr._mr_geocode_survey_sites(rows, budget=5)
        kakao.assert_not_called()
        self.assertEqual(pts[0]["how"], "approx")
        self.assertAlmostEqual(pts[0]["lat"], 37.167, places=3)
        self.assertAlmostEqual(pts[0]["lon"], 127.090, places=3)
        self.assertEqual(info["api_hits"], 0)
        self.assertEqual(info["approx"], 1)

    def test_geocode_falls_back_to_area_coords(self):
        rows = [
            {
                "name": "조사가스",
                "addr": "경기도 화성시 팔탄면 발안로 1",
                "sup": "신일가스",
                "extra": {"지역": "화성", "산업단지": "화성발안일반산업단지"},
            }
        ]
        with patch.object(self.mr, "_mr_load_geocode_cache", return_value={}):
            with patch.object(self.mr, "_mr_kakao_geocode_one", return_value=(None, None)):
                with patch.object(self.mr, "_mr_load_json_cache", return_value={}):
                    pts, info = self.mr._mr_geocode_survey_sites(rows, budget=0)
        self.assertEqual(len(pts), 1)
        self.assertEqual(pts[0]["name"], "조사가스")
        self.assertIsNotNone(pts[0]["lat"])
        self.assertIsNotNone(pts[0]["lon"])
        self.assertEqual(info["approx"], 1)

    def test_html_embeds_survey_site(self):
        html = self.mr._mr_live_map_html(
            [
                {
                    "lat": 37.2,
                    "lon": 126.83,
                    "name": "조사가스",
                    "addr": "화성시 팔탄면",
                    "sup": "신일가스",
                    "extra": {"업종": "도금"},
                }
            ]
        )
        self.assertIn("조사가스", html)
        self.assertIn("신일가스", html)
        self.assertIn("화성시 팔탄면", html)
        self.assertIn('p.how === "approx"', html)
        self.assertIn("#94a3b8", html)
        self.assertIn("#ea580c", html)
        self.assertIn("#7c3aed", html)
        self.assertIn("#0d9488", html)
        self.assertIn("#db2777", html)
        self.assertIn("CLIENT_KINDS", html)
        self.assertIn("충전소", html)
        self.assertIn("대납", html)

    def test_direct_clients_include_charger_and_proxy(self):
        import pandas as pd

        ind = pd.DataFrame(
            [
                {"거래처": "경민산업", "분류": "직납처", "영업담당자": "김혁수"},
                {"거래처": "대승산업가스", "분류": "대납처", "영업담당자": "김혁수"},
                {"거래처": "가스텍", "분류": "충전소(대납)", "영업담당자": "김명현"},
                {"거래처": "고려대한가스", "분류": "충전소", "영업담당자": "김명현"},
                {"거래처": "끝난곳", "분류": "거래종료", "영업담당자": "김혁수"},
            ]
        )
        addr = pd.DataFrame(
            [
                {"거래처": "경민산업", "주소": "경기도 안성시 대덕면 모산로 243"},
                {"거래처": "대승산업가스", "주소": "경기도 화성시"},
                {"거래처": "가스텍", "주소": "인천"},
                {"거래처": "고려대한가스", "주소": "경기도 안산시"},
            ]
        )
        with patch.object(self.mr, "_mr_read_csv_df", side_effect=[ind, addr]):
            rows = self.mr._mr_direct_client_rows()
        kinds = {r["name"]: r["kind"] for r in rows}
        self.assertEqual(kinds["경민산업"], "direct")
        self.assertEqual(kinds["대승산업가스"], "proxy")
        self.assertEqual(kinds["가스텍"], "proxy")
        self.assertEqual(kinds["고려대한가스"], "charger")
        self.assertNotIn("끝난곳", kinds)

    def test_direct_sites_use_cache_not_city_hall(self):
        rows = [{"name": "경민산업", "addr": "경기도 안성시 대덕면 모산로 243", "staff": "김혁수", "kind": "direct", "label": "직납처"}]
        cache = {
            "경민산업||경기도 안성시 대덕면 모산로 243": {
                "lat": 37.2345,
                "lon": 127.1111,
            }
        }
        with patch.object(self.mr, "_mr_direct_client_rows", return_value=rows):
            with patch.object(self.mr, "_mr_load_geocode_cache", return_value=cache):
                pts, info = self.mr._mr_direct_sites_for_map()
        self.assertEqual(info["shown"], 1)
        self.assertEqual(pts[0]["kind"], "direct")
        self.assertAlmostEqual(pts[0]["lat"], 37.2345, places=3)
        self.assertGreater(abs(pts[0]["lat"] - 37.008), 0.02)

    def test_html_direct_popup_and_color(self):
        html = self.mr._mr_live_map_html(
            [
                {
                    "lat": 37.01,
                    "lon": 127.24,
                    "name": "경민산업",
                    "addr": "안성시 대덕면",
                    "sup": "김혁수",
                    "kind": "direct",
                    "how": "cache",
                    "extra": {"담당자": "김혁수", "출처": "직거래(카카오맵)"},
                }
            ]
        )
        self.assertIn("경민산업", html)
        self.assertIn("직거래", html)
        self.assertIn("#7c3aed", html)

    def test_html_charger_and_proxy_colors(self):
        html = self.mr._mr_live_map_html(
            [
                {
                    "lat": 37.32,
                    "lon": 126.83,
                    "name": "고려대한가스",
                    "addr": "안산",
                    "sup": "김명현",
                    "kind": "charger",
                    "how": "cache",
                    "extra": {},
                },
                {
                    "lat": 37.13,
                    "lon": 126.88,
                    "name": "대승산업가스",
                    "addr": "화성",
                    "sup": "김혁수",
                    "kind": "proxy",
                    "how": "cache",
                    "extra": {},
                },
            ]
        )
        self.assertIn("고려대한가스", html)
        self.assertIn("대승산업가스", html)
        self.assertIn("#0d9488", html)
        self.assertIn("#db2777", html)

    def test_tab_wires_section_only_in_market_research(self):
        with open(self.mr.__file__, encoding="utf-8") as f:
            src = f.read()
        self.assertIn("_mr_render_live_map_section()", src)
        self.assertIn("def render_market_research_tab", src)
        head, _, _ = src.partition("def render_market_research_tab")
        self.assertIn("def _mr_live_map_html", head)
        self.assertIn("def _mr_render_live_map_section", head)
        # 업로드·직접입력 섹션은 유지
        self.assertIn('with st.expander("📁 엑셀 업로드"', src)
        self.assertIn('with st.expander("✍️ 새 시장조사 입력"', src)

    def test_row_click_helpers_and_focus_html(self):
        self.assertEqual(self.mr._mr_map_kind_from_category("충전소"), "charger")
        self.assertEqual(self.mr._mr_map_kind_from_category("판매점"), "shop")
        self.assertEqual(self.mr._mr_map_kind_from_category("시장조사"), "survey")
        self.assertEqual(self.mr._mr_dataframe_selected_rows(None), [])
        self.assertEqual(
            self.mr._mr_dataframe_selected_rows({"selection": {"rows": [2]}}),
            [2],
        )
        rec = {
            "대분류": "충전소",
            "업체명": "대승산업가스",
            "주소": "경기도 안성시 서운면 안성맞춤대로 114",
            "지역": "안성",
            "산업단지": "안성일반산업단지",
            "공급사": "",
        }
        with patch.object(self.mr, "_mr_load_geocode_cache", return_value={}):
            with patch.object(
                self.mr, "_mr_kakao_geocode_one", return_value=(37.0, 127.2)
            ):
                with patch.object(self.mr, "_mr_load_json_cache", return_value={}):
                    with patch.object(self.mr, "_mr_save_geocode_cache"):
                        site = self.mr._mr_map_site_from_record(rec)
        self.assertEqual(site["name"], "대승산업가스")
        self.assertEqual(site["kind"], "charger")
        self.assertTrue(site["focus"])
        self.assertAlmostEqual(site["lat"], 37.0, places=3)
        html = self.mr._mr_live_map_html([site], focus=site)
        self.assertIn("대승산업가스", html)
        self.assertIn("var FOCUS", html)
        self.assertIn("#facc15", html)
        self.assertIn("height:500px", html)
        src = open(self.mr.__file__, encoding="utf-8").read()
        self.assertIn('selection_mode="single-row"', src)
        self.assertIn("_mr_pickable_company_table", src)
        self.assertIn('key="mr_tbl_main"', src)
        self.assertIn('지도로 볼 업체', src)
        self.assertIn("_mr_render_site_map", src)

    def test_app_py_tabs_untouched(self):
        import pathlib

        app_path = pathlib.Path(self.mr.__file__).with_name("app.py")
        src = app_path.read_text(encoding="utf-8")
        self.assertIn("render_market_research_tab", src)
        self.assertNotIn("_mr_live_map_html", src)
        self.assertNotIn("_mr_render_live_map_section", src)
        self.assertNotIn("아이패드 위치 따라가기", src)
        tab6 = src[src.index("with tab6:") : src.index("with tab7:")]
        self.assertIn("V-World", tab6)
        self.assertNotIn("아이패드 위치 따라가기", tab6)


if __name__ == "__main__":
    unittest.main()
