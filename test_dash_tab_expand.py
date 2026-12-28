"""탭 로딩: 가벼운 탭·필터 규칙. heavy는 필터 변경 시에만 stub."""
from __future__ import annotations

import unittest


class DashTabExpandTest(unittest.TestCase):
    def test_filter_does_not_skip_tabs(self):
        """상단 필터가 바뀐 실행만 다른 탭을 건너뛴다. 탭 이동은 이미 그린 화면을 연다."""
        with open("app.py", encoding="utf-8") as f:
            src = f.read()
        skip = src.split("def _dash_skip_inactive_on_filter", 1)[1].split("def ", 1)[0]
        self.assertIn("return False", skip)
        self.assertIn("return True", skip)
        self.assertIn("_dash_tab_is_open", skip)
        self.assertIn("_dash_filter_changed_flag", skip)
        light = src.split("def _dash_should_defer_light_tab", 1)[1].split("def ", 1)[0]
        heavy = src.split("def _dash_should_defer_heavy_tab", 1)[1].split("def ", 1)[0]
        self.assertIn("_dash_skip_inactive_on_filter", light)
        self.assertIn("return False", heavy)
        self.assertIn("return True", heavy)
        self.assertIn("_dash_tabs_warmed", heavy)
        self.assertIn("__dashTabsSkipped", src)
        self.assertIn("__dashReloadGuardVer", src)
        self.assertIn("document.__dashReloadGuardVer = 30;", src)
        self.assertIn("function mainDashTabList()", src)
        self.assertIn("tab.getAttribute('aria-controls')", src)
        self.assertNotIn(
            "var panels=document.querySelectorAll('[role=\\\"tabpanel\\\"]');",
            src.split("function panelLooksEmpty", 1)[1].split("function openTab", 1)[0],
        )
        self.assertIn("def _dash_mark_tabs_skipped", src)
        self.assertIn("def _dash_remember_tab", src)
        self.assertIn('key=f"_dash_remember_tab_{_i}"', src)
        self.assertIn('key=f"_dash_reload_tab_{_dash_i}"', src)
        self.assertNotIn("tab14", src)


class CloudClipFixIsolationTest(unittest.TestCase):
    def test_cloud_clip_css_not_inside_shared_inject(self):
        with open("app.py", encoding="utf-8") as f:
            src = f.read()
        shared = src.split("def inject_custom_css():", 1)[1].split("def parse_date_series_robust", 1)[0]
        self.assertNotIn("dashboard-cloud-tab2-head-gap", shared)
        self.assertIn("def inject_cloud_clip_fix_css", src)
        self.assertIn("if _is_streamlit_cloud():\n    inject_cloud_clip_fix_css()", src)
        cloud_css = src.split("def inject_cloud_clip_fix_css():", 1)[1].split(
            "# 5. 메인 실행 흐름", 1
        )[0]
        self.assertNotIn("#dashboard-sticky-spacer", cloud_css)
        warm = src.split("def _dash_map_autowarm_fragment", 1)[1].split(
            "if not st.session_state.get(\"_dash_map_autowarm_done\")", 1
        )[0]
        self.assertIn("if _is_streamlit_cloud():", warm)
        self.assertIn("function pushCloudContentBelowBar", src)
        self.assertIn("need = Math.round(bottom - mainTop);", src)
        self.assertIn("streamlit.app", src)
        self.assertIn("function detectCloudHost", src)
        self.assertIn("function isLocalDesktopHost", src)
        self.assertIn("if (isLocalDesktopHost()) return false;", src)
        self.assertIn("function firstCloudContentEl", src)
        self.assertIn("dashboard-cloud-content-pad", src)
        self.assertIn("os.path.isdir(\"/mount/src\")", src)
        self.assertIn("/home/adminuser", src)
        self.assertIn("if (!cloudMode) return clampSpacerH(h);", src)
        self.assertIn("padding-top: 15px !important;", cloud_css)
        self.assertIn("z-index: 100000 !important;", cloud_css)
        self.assertNotIn("z-index: 100000 !important;", shared)
        self.assertIn("z-index', '990'", src)
        self.assertIn("dashboard-bar-shield", src)
        self.assertIn("function syncBarShield", src)
        self.assertNotIn("cloudMode ? '100' : '990'", src)
        self.assertIn("Math.round(bot)", src)
        self.assertNotIn("return Math.max(got, 64)", src)
        self.assertIn("stSidebarCollapsedControl", src)
        self.assertIn(
            "html:not(.dashboard-touch-mode) [data-testid=\"stHeader\"]",
            src,
        )
        self.assertIn("맥 로컬·Cloud: 좌 >>", src)
        self.assertIn("function cloudAvoidSidebarOverlap", src)
        self.assertIn("function syncIpadTopShield", src)
        self.assertIn("var topPx = 44", src)
        self.assertIn("최상단 Streamlit 줄", src)
        self.assertNotIn(
            "html.dashboard-touch-mode [data-testid=\"stToolbar\"],\n"
            "            html.dashboard-touch-mode [data-testid=\"stDecoration\"] {\n"
            "                display: none !important;",
            src,
        )
        self.assertNotIn("Math.max(Math.round(topPx) || 0, Math.round(barBottom)", src)
        self.assertIn("html.dashboard-touch-mode #dashboard-top-shield", src)
        self.assertIn("dashboard-ipad-chrome-css", src)
        self.assertIn("function ensureIpadChromeVisible", src)
        self.assertIn("function ensureMainTabScrollArrows", src)
        self.assertIn("dashboard-tab-scroll-btn", src)
        self.assertIn("dashboard-tab-scroll-prev", src)
        self.assertIn("dashboard-tab-scroll-next", src)
        self.assertIn("aria-label', '이전 탭'", src)
        self.assertIn("function sizeMainTabScrollWrap", src)
        self.assertIn("_sticky_py_ver = 114", src)
        self.assertIn("_STICKY_INJECT_VER = 105", src)
        self.assertIn("stExpandSidebarButton", src)
        self.assertIn("function syncTopChrome", src)
        self.assertNotIn("btn.id = 'dashboard-sidebar-toggle'", src)
        self.assertIn("오른쪽 Stop · Deploy · 메뉴가 가려지지 않게", src)
        self.assertIn("function ensureSidebarToggleLive", src)
        self.assertNotIn(
            "html:not(.dashboard-touch-mode) [data-testid=\"collapsedControl\"],\n"
            "            html:not(.dashboard-touch-mode) [data-testid=\"stSidebarCollapsedControl\"] {\n"
            "                display: flex !important;",
            src,
        )
        self.assertIn("tid === 'stTabsScrollLeft'", src)
        self.assertIn("function removeStickyTabScrollWraps", src)
        self.assertIn("function wireHostTabScrollArrows", src)
        self.assertIn(".dashboard-filter-sticky .dashboard-tab-scroll-btn", src)
        self.assertIn("[data-testid=\"stTabsScrollLeft\"]", src)
        self.assertNotIn("if (prev) prev.disabled = list.scrollLeft <= 2;", src)
        self.assertIn("z-index: 999980 !important", src)
        self.assertNotIn("z-index: 999999 !important", src)
        self.assertIn("Safari 주소창 접힘", src)
        self.assertIn("if (prev && Math.abs(w - prev) < 24) return", src)
        self.assertIn("parentWin.__dashboardIpadRaf = null", src)
        self.assertIn("if (isTouchPadEarly()) return clampSpacerH(h)", src)
        self.assertIn("fromNav(parentWin.navigator)", src)
        self.assertIn("dashboard-cloud-clipfix.dashboard-touch-mode", src)
        self.assertIn("if (!cloudMode) return clampSpacerH(h);", src)
        self.assertIn("function healBlankTopGap", src)
        self.assertIn("if (nextH < barMinH) nextH = clampSpacerH(barMinH);", src)
        self.assertIn("STICKY_SCRIPT_VER_MAC = 58", src)
        self.assertIn("STICKY_SCRIPT_VER_IPAD = 77", src)
        tab2 = src.split("# Tab 2:", 1)[1].split("with tab3:", 1)[0]
        self.assertIn("dashboard-cloud-tab2-head-gap", tab2)
        self.assertIn("if _is_streamlit_cloud():", tab2)
        self.assertIn("영업 실적 및 요약", tab2)
        self.assertIn("연도별 월 매출 추이", tab2)
        self.assertLess(
            tab2.find("영업 실적 및 요약"),
            tab2.find("연도별 월 매출 추이"),
        )
        self.assertLess(
            tab2.find("품목별 상세 분석"),
            tab2.find("매출 비교 ("),
        )
        self.assertIn("같은 달 당해년도·전년도", tab2)
        self.assertIn("{_m} 당해년도", tab2)
        self.assertIn("{_m} 전년도", tab2)
        _summary_idx = tab2.find("영업 실적 및 요약")
        _btn_idx = tab2.find("tab2_action_btns")
        _deliv_idx = tab2.find("render_tab2_delivery_status")
        self.assertLess(_summary_idx, _deliv_idx)
        self.assertLess(_summary_idx, _btn_idx)
        self.assertIn("납품현황", tab2)
        self.assertIn("render_tab2_delivery_status", tab2)
        self.assertLess(tab2.find("납품현황"), tab2.find("tab2_action_btns"))
        self.assertLess(tab2.find("tab2_delivery_status"), tab2.find("tab2_action_btns"))
        self.assertIn("_dash_debt_staff_sig", src)
        self.assertIn("def _dash_series_eq", src)
        self.assertIn("def _dash_memo", src)
        self.assertIn("def _yearly_monthly_pivot", src)
        self.assertIn("def _client_item_qty_pivot_compute", src)
        self.assertIn("def _tab3_pivots_compute", src)
        self.assertIn("def _industry_pivot_compute", src)
        self.assertIn('"pivot_m_client": pivot_m_client', src)
        bulk4 = src.split("def _tab1_bulk4_ensure_pack", 1)[1].split(
            "def render_tab1_bulk4_item_panel", 1
        )[0]
        self.assertNotIn("selected_client", bulk4)
        self.assertNotIn("selected_staff", bulk4)
        self.assertIn("품목별 상세분석", src)
        self.assertNotIn("주요 4대 품목 상세 분석", src)
        self.assertIn('_TAB1_CYLINDER_LABEL = "실린더"', src)
        self.assertIn("def _tab1_is_cylinder_item", src)
        self.assertIn("def _tab1_is_cylinder_sales_item", src)
        self.assertIn("def _tab1_is_cylinder_qty_item", src)
        self.assertIn("개(병)", src)
        self.assertIn("_TAB1_BULK4_PACK_VER", src)
        self.assertNotIn("cached_get_yearly_monthly_pivot(df_client_filtered", tab2)
        self.assertIn("_dash_tab2_item_pivot", tab2)
        self.assertIn("pivot_m_client.reindex", tab2)
        self.assertIn("_dash_ind_pivot", src.split("# Tab 1:", 1)[1].split("# Tab 2:", 1)[0])

    def test_cloud_command_opens_one_tab(self):
        with open("dashboard_Cloud.command", encoding="utf-8") as f:
            src = f.read()
        self.assertNotIn("Chrome 탭 열기 실패", src)
        self.assertNotIn("display alert", src.split("_chrome_ensure_cloud_tab", 1)[-1])
        self.assertIn('open -a "Google Chrome"', src)
        self.assertIn("make new tab at end of tabs of keepWin", src)
        self.assertIn('if seenCloud then', src)

    def test_filter_clear_uses_per_field_buttons(self):
        with open("app.py", encoding="utf-8") as f:
            src = f.read()
        self.assertIn("def _dash_on_filter_clear_client", src)
        self.assertIn('key="_dash_filter_clear_client_btn"', src)
        self.assertIn("_dash_filter_clear_client_btn", src)
        self.assertIn("_DASH_FILTER_BIND_VER = 14", src)
        self.assertIn("function bindDirectInputs", src)
        self.assertIn("function clearForNewInput", src)
        self.assertIn("function holdCleared", src)
        self.assertIn("DATE_KEYS = ['dash_filter_start', 'dash_filter_end']", src)
        self.assertIn("clickClearRerunBtn(fieldKey)", src)
        self.assertIn('placeholder="거래처명 입력"', src)
        self.assertIn('placeholder="담당자명 입력"', src)
        self.assertIn('placeholder="품목명 입력"', src)
        self.assertIn("dash_filter_staff_sb_v33", src)
        self.assertIn("dash_filter_client_sb_v33", src)
        self.assertIn("dash_filter_item_sb_v33", src)
        filt = src.split("with filter_container:", 1)[1].split("df_base = df_base_opts", 1)[0]
        self.assertIn('placeholder="담당자명 입력"', filt)
        self.assertIn('placeholder="거래처명 입력"', filt)
        self.assertIn('placeholder="품목명 입력"', filt)
        self.assertIn("fc3.selectbox(", filt)
        self.assertIn("fc4.multiselect(", filt)
        self.assertIn("fc5.multiselect(", filt)
        self.assertEqual(filt.count("index=None"), 1)
        self.assertNotIn("accept_new_options=True", filt)


class WorklogDraftSurviveFilterTest(unittest.TestCase):
    """상단 검색/필터 후 일일업무일지로 돌아와도 미저장 초안이 남아야 한다."""

    def test_worklog_restore_does_not_pop_drafts(self):
        with open("app.py", encoding="utf-8") as f:
            src = f.read()
        restore = src.split("def _dash_restore_session_keys", 1)[1].split(
            "def _dash_should_defer_light_tab", 1
        )[0]
        self.assertIn('store_key != "_dash_bak_worklog"', restore)
        self.assertIn("미저장 초안", restore)

    def test_worklog_draft_keys_are_state_not_widgets(self):
        with open("app.py", encoding="utf-8") as f:
            src = f.read()
        prefixes = src.split("_DASH_WL_STATE_PREFIXES = (", 1)[1].split(")", 1)[0]
        for p in (
            "wl_entries_",
            "wl_next_",
            "wl_notes_",
            "wl_lines_live_",
            "wl_clients_live_",
            "wl_remarks_live_",
            "wl_ent_r_",
            "worklog_booted_",
        ):
            self.assertIn(f'"{p}"', prefixes)
        classifier = src.split("def _dash_is_wl_widget_key", 1)[1].split(
            "_DASH_FILTER_ALL_STAFF", 1
        )[0]
        state_idx = classifier.find("_DASH_WL_STATE_PREFIXES")
        wl_idx = classifier.find('key.startswith("wl_")')
        self.assertGreater(state_idx, -1)
        self.assertGreater(wl_idx, -1)
        self.assertLess(state_idx, wl_idx)

    def _load_restore_helpers(self):
        import types

        with open("app.py", encoding="utf-8") as f:
            src = f.read()
        prefix_src = src[
            src.find("# 업무일지 — 편집 상태") : src.find("_DASH_FILTER_ALL_STAFF")
        ]
        restore_src = src[
            src.find("def _dash_restore_session_keys") : src.find(
                "def _dash_should_defer_light_tab"
            )
        ]
        ns = {
            "st": types.SimpleNamespace(session_state={}),
            "_dash_is_mr_widget_key": lambda key: False,
            "_dash_is_pi_widget_key": lambda key: False,
        }
        exec(prefix_src + restore_src, ns)
        return ns

    def test_restore_keeps_unsaved_worklog_drafts(self):
        ns = self._load_restore_helpers()
        st = ns["st"]
        iso = "2026-09-09"
        st.session_state.update(
            {
                "_dash_bak_worklog": {
                    "worklog_selected": iso,
                    "wl_next_month": True,
                },
                f"wl_entries_{iso}": [{"client": "테스트거래처", "content": "초안내용"}],
                f"wl_next_area_{iso}": "익일 초안",
                f"wl_notes_area_{iso}": "특이 초안",
                f"wl_lines_live_{iso}_0": ["줄1", ""],
                f"worklog_booted_{iso}": True,
                "wl_date_pick": iso,
            }
        )
        ns["_dash_restore_session_keys"]("_dash_bak_worklog")
        self.assertEqual(st.session_state[f"wl_next_area_{iso}"], "익일 초안")
        self.assertEqual(st.session_state[f"wl_notes_area_{iso}"], "특이 초안")
        self.assertEqual(
            st.session_state[f"wl_entries_{iso}"][0]["client"], "테스트거래처"
        )
        self.assertTrue(st.session_state[f"worklog_booted_{iso}"])
        self.assertEqual(st.session_state[f"wl_lines_live_{iso}_0"], ["줄1", ""])
        self.assertEqual(st.session_state["wl_date_pick"], iso)
        self.assertFalse(ns["_dash_is_wl_widget_key"](f"wl_entries_{iso}"))
        self.assertFalse(ns["_dash_is_wl_widget_key"](f"wl_next_area_{iso}"))
        self.assertTrue(ns["_dash_is_wl_widget_key"]("wl_date_pick"))
        self.assertTrue(ns["_dash_is_wl_widget_key"]("wl_next_month"))
        self.assertTrue(ns["_dash_is_wl_widget_key"]("wl_prev_month"))
        self.assertTrue(ns["_dash_is_wl_widget_key"]("wl_today"))
        self.assertNotIn("wl_next_month", st.session_state)


class Tab3GasYearMonthTest(unittest.TestCase):
    def test_tab3_usage_has_year_month_pickers(self):
        with open("app.py", encoding="utf-8") as f:
            src = f.read()
        tab3 = src.split("# Tab 3:", 1)[1].split("with tab4:", 1)[0]
        self.assertIn('"tab3_gas_year_sb"', tab3)
        self.assertIn('"tab3_gas_month_from_sb"', tab3)
        self.assertIn('"tab3_gas_month_to_sb"', tab3)
        self.assertIn("시작월", tab3)
        self.assertIn("종료월", tab3)
        self.assertIn("_tab3_month_range_labels", tab3)
        self.assertIn("_u_sel_months", tab3)
        self.assertIn("months_tuple=_u_sel_months", tab3)
        call = tab3.split("cached_tab3_client_gas_usage", 1)[1][:280]
        self.assertIn("_u_sel_months", call)

    def test_month_range_labels_inclusive_and_swaps(self):
        with open("app.py", encoding="utf-8") as f:
            src = f.read()
        start = src.find("def _tab3_month_range_labels")
        end = src.find("\ndef _tab3_month_spans")
        ns = {}
        exec(src[start:end], ns)
        months = [f"{i:02d}월" for i in range(1, 13)]
        self.assertEqual(
            ns["_tab3_month_range_labels"]("03월", "05월", months),
            ("03월", "04월", "05월"),
        )
        self.assertEqual(
            ns["_tab3_month_range_labels"]("09월", "07월", months),
            ("07월", "08월", "09월"),
        )
        self.assertEqual(
            ns["_tab3_month_range_labels"]("09월", "09월", months),
            ("09월",),
        )

    def test_month_spans_keep_only_selected_month(self):
        import pandas as pd

        with open("app.py", encoding="utf-8") as f:
            src = f.read()
        start = src.find("def _tab3_month_spans")
        end = src.find("\ndef _tab3_gas_row_card_html")
        ns = {"pd": pd}
        exec(src[start:end], ns)
        spans = ns["_tab3_month_spans"](
            ("2026",), pd.Timestamp("2026-09-16"), months_tuple=("09월",)
        )
        self.assertEqual([(2026, 9)], [(y, m) for y, m, _ in spans])
        self.assertEqual(spans[0][2][0], 16)
        all_spans = ns["_tab3_month_spans"](
            ("2026",), pd.Timestamp("2026-09-16"), months_tuple=()
        )
        self.assertGreater(len(all_spans), 1)
        self.assertEqual(all_spans[0][:2], (2026, 9))
        rng = ns["_tab3_month_spans"](
            ("2026",),
            pd.Timestamp("2026-09-16"),
            months_tuple=("07월", "08월", "09월"),
        )
        self.assertEqual([(2026, 9), (2026, 8), (2026, 7)], [(y, m) for y, m, _ in rng])


class Tab1CylinderItemTest(unittest.TestCase):
    def _ns(self):
        import re as _re

        with open("app.py", encoding="utf-8") as f:
            src = f.read()
        start = src.find("_TAB1_CYLINDER_LABEL")
        end = src.find("\ndef _tab1_week_labels")
        ns = {"re": _re}
        exec(src[start:end], ns)
        return ns

    def test_four_non_bulk_match_cylinder(self):
        ns = self._ns()
        qty = ns["_tab1_is_cylinder_qty_item"]
        self.assertTrue(qty("CO2 40kg"))
        self.assertTrue(qty("질소"))
        self.assertTrue(qty("산소 7m3"))
        self.assertTrue(qty("AR 47L"))
        self.assertTrue(qty("Ar (일반)"))
        self.assertTrue(qty("CO2 (공업용, 40kg)"))
        self.assertFalse(qty("CO2 (kg, Bulk)"))
        self.assertFalse(qty("N2 (kg, Bulk)"))
        self.assertFalse(qty("O2 (kg, Bulk)"))
        self.assertFalse(qty("AR (kg, Bulk)"))
        self.assertFalse(qty("아세틸렌"))
        self.assertFalse(qty("운송비 (운반비 CO2)"))
        self.assertFalse(qty("Mix (O2 2% + Ar Bal)"))
        self.assertFalse(qty("LPG (20kg)"))

    def test_cylinder_sales_is_all_non_bulk4(self):
        ns = self._ns()
        sales = ns["_tab1_is_cylinder_sales_item"]
        self.assertTrue(sales("운송비 (운반비 CO2)"))
        self.assertTrue(sales("Mix (O2 2% + Ar Bal)"))
        self.assertTrue(sales("LPG (20kg)"))
        self.assertTrue(sales("H2 (일반, 용기)"))
        self.assertTrue(sales("CO2 (공업용, 40kg)"))
        self.assertFalse(sales("CO2 (kg, Bulk)"))
        self.assertFalse(sales("N2 (kg, Bulk)"))
        self.assertFalse(sales("입금 (가스매출)"))


if __name__ == "__main__":
    unittest.main()
