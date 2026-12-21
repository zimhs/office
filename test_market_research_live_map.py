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
            {"lat": 37.2, "lon": 126.83, "name": "A"},
            {"lat": 37.2, "lon": 126.83, "name": "B"},
        ]
        out = self.mr._mr_spread_duplicate_coords(pts)
        self.assertNotEqual((out[0]["lat"], out[0]["lon"]), (out[1]["lat"], out[1]["lon"]))

    def test_html_uses_ipad_watchposition_and_vworld(self):
        html = self.mr._mr_live_map_html()
        self.assertIn("watchPosition", html)
        self.assertIn("enableHighAccuracy: true", html)
        self.assertIn("geoFrom(window.parent)", html)
        self.assertIn("win.navigator.geolocation", html)
        self.assertIn("아이패드 위치 따라가기", html)
        self.assertIn("내 위치 (아이패드)", html)
        self.assertIn("xdworld.vworld.kr", html)
        self.assertIn("leaflet@1.9.4", html)
        self.assertIn("__mrGps", html)
        self.assertIn("setInterval(pullParentGps, 400)", html)
        self.assertIn("height:740px", html)
        self.assertIn("extraWrap", html)
        self.assertIn("showSite", html)
        self.assertIn("공급사", html)
        self.assertNotIn("siteList", html)
        self.assertNotIn("표시할 시장조사 업체가 없습니다", html)
        self.assertNotIn("kakao.maps.Map", html)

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
