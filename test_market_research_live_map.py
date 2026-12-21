"""시장조사 탭 — 아이패드 GPS 현장 지도. 다른 탭은 그대로."""
from __future__ import annotations

import unittest


class MarketResearchLiveMapTest(unittest.TestCase):
    def setUp(self):
        import market_research_tab as mr

        self.mr = mr

    def test_helpers_and_defaults(self):
        self.assertTrue(callable(self.mr._mr_live_map_html))
        self.assertTrue(callable(self.mr._mr_render_live_map_section))
        self.assertAlmostEqual(self.mr.MR_LIVE_MAP_DEFAULT_LAT, 37.1995, places=3)
        self.assertAlmostEqual(self.mr.MR_LIVE_MAP_DEFAULT_LON, 126.8310, places=3)
        self.assertIn("아이패드", self.mr.MR_LIVE_MAP_EXPANDER)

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
        self.assertNotIn("kakao.maps.Map", html)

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
