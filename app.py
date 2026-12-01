import io
import os
import re
import sys
import html
import json
import glob
import hashlib
import time
import importlib
import subprocess
import shutil
import tempfile
import unicodedata
import urllib.parse
import requests
from bs4 import BeautifulSoup
import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
import plotly.graph_objects as go
import plotly.express as px
import datetime
from matplotlib.colors import LinearSegmentedColormap
import sys
# 유저님 맥북에 다트 부품이 확실하게 설치되어 있는 '진짜 주소'를 강제로 주입합니다!
sys.path.append("/Library/Frameworks/Python.framework/Versions/3.13/lib/python3.13/site-packages")

try:
    import OpenDartReader
except ImportError:
    OpenDartReader = None
# Tab3 히트맵 — 파스텔만 사용 (진한 네이비/브라운 제외)
_TAB3_CMAP_BLUE = LinearSegmentedColormap.from_list(
    "tab3_blue", ["#F8FAFC", "#DBEAFE", "#93C5FD"]
)
_TAB3_CMAP_GREEN = LinearSegmentedColormap.from_list(
    "tab3_green", ["#F8FAFC", "#DCFCE7", "#86EFAC"]
)
_TAB3_CMAP_ORANGE = LinearSegmentedColormap.from_list(
    "tab3_orange", ["#FFF7ED", "#FFEDD5", "#FDBA74"]
)
# OpenDartReader — requirements.txt에 포함. Cloud 부트에서 pip install 금지(로딩 폭증).
try:
    import OpenDartReader
except ImportError:
    OpenDartReader = None


def _dash_initial_sidebar_state() -> str:
    """iPad Mini 등 터치: 사이드바를 접고 시작. 맥 데스크톱은 expanded."""
    try:
        cookies = getattr(st.context, "cookies", None)
        if cookies is not None and str(cookies.get("dashboard_touch", "") or "") == "1":
            return "collapsed"
    except Exception:
        pass
    try:
        headers = getattr(st.context, "headers", None)
        ua = ""
        if headers is not None:
            ua = str(headers.get("User-Agent") or headers.get("user-agent") or "")
        if ua and (
            re.search(r"iPad|iPhone|iPod", ua)
            or ("Macintosh" in ua and "Mobile" in ua)
        ):
            return "collapsed"
    except Exception:
        pass
    try:
        qp = st.query_params.get("touch_ui", "")
        if isinstance(qp, (list, tuple)):
            qp = qp[0] if qp else ""
        if str(qp).strip() in ("1", "true", "yes", "True"):
            return "collapsed"
    except Exception:
        pass
    return "expanded"


# 페이지 및 Styler 가동 한도 설정 (과부하 방지용)
pd.set_option("styler.render.max_elements", 2000000)
st.set_page_config(
    page_title="통합 영업 분석 대시보드",
    layout="wide",
    initial_sidebar_state=_dash_initial_sidebar_state(),
)

from dev_mode import apply_dev_ui_gate, dev_caption, is_dev_mode

apply_dev_ui_gate()
# ==========================================
# 0. 로컬 파일 자동 저장을 위한 디렉토리 설정
# ==========================================
CACHE_DIR = "./uploaded_cache"
os.makedirs(CACHE_DIR, exist_ok=True)

# 맥·아이패드 공용 Streamlit Cloud (업무일지·캐시 연동)
# secrets/환경변수로 덮어쓸 수 있음
DASHBOARD_CLOUD_URL = (
    os.environ.get("DASHBOARD_CLOUD_URL")
    or "https://office-g8ryabkapprkpjmfwa5aypw.streamlit.app"
).strip().rstrip("/")

try:
    from drive_autoload import (
        sync_cache_to_drive_copy,
        sync_dashboard_copy_on_boot,
        sync_drive_copy_into_cache,
        sync_local_uproad_into_cache,
        write_debt_upload_stamp,
        load_sidebar_slot_from_connected_path,
    )
except Exception:  # pragma: no cover
    sync_drive_copy_into_cache = None  # type: ignore
    sync_cache_to_drive_copy = None  # type: ignore
    sync_dashboard_copy_on_boot = None  # type: ignore
    sync_local_uproad_into_cache = None  # type: ignore
    write_debt_upload_stamp = None  # type: ignore
    load_sidebar_slot_from_connected_path = None  # type: ignore

try:
    from data_freshness_lock import (
        clear_data_lock,
        lock_status_caption,
        restore_locked_latest,
        write_bytes_if_newer,
    )
except Exception:  # pragma: no cover
    clear_data_lock = None  # type: ignore
    lock_status_caption = None  # type: ignore
    restore_locked_latest = None  # type: ignore
    write_bytes_if_newer = None  # type: ignore


def _is_local_macos() -> bool:
    """로컬 맥에서 streamlit run 중일 때만 True (Notes 자동화 가능)."""
    return sys.platform == "darwin" and not _is_streamlit_cloud()


def _is_streamlit_cloud() -> bool:
    """Streamlit Community Cloud 여부. 로컬 맥 Desktop(localhost)은 False."""
    try:
        env = (os.environ.get("STREAMLIT_RUNTIME_ENVIRONMENT") or "").strip().lower()
        if env == "cloud":
            return True
    except Exception:
        pass
    for _k in ("STREAMLIT_CLOUD", "IS_STREAMLIT_CLOUD"):
        _v = (os.environ.get(_k) or "").strip().lower()
        if _v in ("1", "true", "yes"):
            return True
    try:
        if os.path.isdir("/mount/src"):
            return True
        cwd = os.path.abspath(os.getcwd())
        if cwd.startswith("/mount/src"):
            return True
    except Exception:
        pass
    try:
        home = (os.environ.get("HOME") or "").rstrip("/")
        if home == "/home/adminuser":
            return True
    except Exception:
        pass
    try:
        ctx = getattr(st, "context", None)
        headers = getattr(ctx, "headers", None) if ctx is not None else None
        host = ""
        if headers:
            host = str(headers.get("host") or headers.get("Host") or "")
        if "streamlit.app" in host.lower():
            return True
    except Exception:
        pass
    return False


def _cloud_app_url() -> str:
    """공용 Cloud URL (secrets > env > 기본값)."""
    try:
        secrets = getattr(st, "secrets", None)
        if secrets is not None:
            u = str(secrets.get("dashboard_cloud_url", "") or "").strip()
            if u:
                return u.rstrip("/")
    except Exception:
        pass
    return DASHBOARD_CLOUD_URL


def _drive_boot_copy_affects_dashboard(copied) -> bool:
    """worklog만 갱신된 부트 sync는 전체 rerun 생략."""
    if not copied:
        return False
    for name in copied:
        s = str(name)
        if s.startswith("worklog/") or s.startswith("worklog_err:"):
            continue
        return True
    return False


def _cache_has_dashboard_data(cache_dir: str) -> bool:
    """Cloud 시드/캐시에 매출·기본 CSV가 있으면 True (부트 1pass 가속)."""
    try:
        sales_dir = os.path.join(cache_dir, "sales")
        if os.path.isdir(sales_dir):
            for name in os.listdir(sales_dir):
                if name.endswith(".csv"):
                    return True
        for rel in ("address.csv", "industry.csv", "debt.csv"):
            if os.path.isfile(os.path.join(cache_dir, rel)):
                return True
    except OSError:
        pass
    return False


def _render_cloud_sync_banner() -> None:
    """로컬(localhost)에서만: 맥·아이패드는 같은 Cloud URL 쓰도록 안내."""
    url = _cloud_app_url()
    if _is_streamlit_cloud():
        st.sidebar.success("Cloud · Drive「dashboard 복사본/uproad」에서 자동 로드")
        st.sidebar.caption(
            "맥에서 ☁️ Drive 복사본으로 동기화 후 재시작하면 최신 CSV·매출이 반영됩니다."
        )
        return
    st.sidebar.error(
        "로컬 실행 중입니다. 아이패드와 맞추려면 **Cloud**를 쓰세요."
    )
    try:
        st.sidebar.link_button(
            "▶ Cloud에서 열기 (권장)",
            url,
            use_container_width=True,
            type="primary",
        )
    except TypeError:
        st.sidebar.markdown(f"**[▶ Cloud에서 열기]({url})**")
    st.sidebar.caption(url)
    st.sidebar.caption(
        "로컬 업로드는 이 맥에만 남습니다. Drive 복사는 백업용입니다."
    )

# ==========================================
# 1. 상단 공백 최소화 및 사이드바 무손실 복구 CSS
# ==========================================
# OpenDartReader 임포트 (설치되지 않았을 경우를 대비한 예외 처리)
try:
    import OpenDartReader
except ImportError:
    OpenDartReader = None

# 페이지 및 Styler 가동 한도 설정 (과부하 방지용)
pd.set_option("styler.render.max_elements", 2000000)

# ==========================================
# 0. 로컬 파일 자동 저장을 위한 디렉토리 설정
# ==========================================
CACHE_DIR = "./uploaded_cache"
os.makedirs(CACHE_DIR, exist_ok=True)


# ==========================================
# 1. 상단 공백 최소화 및 사이드바 무손실 복구 CSS
# ==========================================
# ==========================================
# 1. 상단 공백 최소화 및 사이드바 무손실 복구 CSS
# ==========================================
# ==========================================
# 1. 상단 공백 최소화 및 사이드바 무손실 복구 CSS
# ==========================================
def inject_custom_css():
    st.markdown(
        """
        <script>
            document.documentElement.lang = 'ko';
            document.documentElement.classList.add('notranslate');
        </script>
        <meta name="google" content="notranslate" />
            <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no, viewport-fit=cover" />
        <style>
            /* 기본 불필요 UI 숨김 */
            div[data-baseweb="select"] + div:has(span) { display: none !important; }
            div[data-testid="stMultiSelect"] [data-testid="stWidgetInstructions"] { display: none !important; }
            small[data-testid="stCaptionContainer"] { display: none !important; }
            
            html, body, .stApp {
                background-color: #F8FAFC !important;
                color: #1E293B !important;
                font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
                -webkit-tap-highlight-color: transparent;
            }
            
            /* ★★★ 상단 여백 최소화 (Streamlit 헤더는 그대로) ★★★ */
            section.main .block-container,
            [data-testid="stMainBlockContainer"],
            .stMainBlockContainer {
                padding-top: 0 !important; 
                padding-bottom: 0.75rem !important;
                padding-left: 1rem !important;
                padding-right: 1rem !important;
                max-width: 99% !important; 
            }

            section.main [data-testid="stVerticalBlock"]:first-child,
            section.main [data-testid="stVerticalBlockBorderWrapper"]:first-child {
                margin-top: 0 !important;
                padding-top: 0 !important;
            }

            /* 사이드바 — 접힘/펼침은 Streamlit 기본. position/height 덮어쓰면 >> 가 죽거나 창이 안 보임.
               헤더(z-index 1000002)가 왼쪽 << 버튼을 덮지 않도록 사이드바만 그 위에 둔다. */
            [data-testid="stSidebar"] {
                background-color: #F1F5F9 !important;
                border-right: 1px solid #E2E8F0;
                z-index: 1000005 !important;
            }
            [data-testid="stSidebarCollapseButton"] {
                position: relative !important;
                z-index: 1000007 !important;
            }
            [data-testid="stSidebar"] > div:first-child {
                overflow-y: auto !important;
                height: 100% !important;
            }
            [data-testid="stSidebar"] .block-container { 
                padding-top: 1.5rem !important; 
                padding-bottom: 15rem !important; /* 하단 짤림 방지 여유 쿠션 */
            }
            [data-testid="stSidebar"] p, [data-testid="stSidebar"] span, 
            [data-testid="stSidebar"] label, [data-testid="stSidebar"] .stMarkdown {
                color: #334155 !important;
            }
            /* 접힘/펼침 상태는 Streamlit(aria)만 따른다 — JS로 width/display 강제하지 않음.
               aria=false 일 때만 CSS로 잔여 폭·고정바 left를 보정(분기사업분석 안정 + 갭 보완). */
            html:not(.dashboard-touch-mode) [data-testid="stSidebar"][aria-expanded="false"],
            html:not(.dashboard-touch-mode) section[data-testid="stSidebar"][aria-expanded="false"] {
                min-width: 0 !important;
                max-width: 0 !important;
                width: 0 !important;
                margin: 0 !important;
                padding: 0 !important;
                border: none !important;
                flex: 0 0 0px !important;
                overflow: hidden !important;
            }
            html:not(.dashboard-touch-mode) [data-testid="stAppViewContainer"]:has([data-testid="stSidebar"][aria-expanded="false"]) {
                grid-template-columns: 0 minmax(0, 1fr) !important;
            }
            html:not(.dashboard-touch-mode) [data-testid="stAppViewContainer"]:has([data-testid="stSidebar"][aria-expanded="false"]) [data-testid="stMain"],
            html:not(.dashboard-touch-mode) [data-testid="stAppViewContainer"]:has([data-testid="stSidebar"][aria-expanded="false"]) section.main {
                width: 100% !important;
                max-width: 100% !important;
                margin-left: 0 !important;
                flex: 1 1 auto !important;
            }
            html:has([data-testid="stSidebar"][aria-expanded="false"]):not(.dashboard-touch-mode) .dashboard-filter-sticky,
            html:has([data-testid="stSidebar"][aria-expanded="false"]):not(.dashboard-touch-mode)
                [data-testid="stVerticalBlockBorderWrapper"]:has(#sticky-marker),
            html:has([data-testid="stExpandSidebarButton"]):not(.dashboard-touch-mode) .dashboard-filter-sticky,
            html:has([data-testid="stExpandSidebarButton"]):not(.dashboard-touch-mode)
                [data-testid="stVerticalBlockBorderWrapper"]:has(#sticky-marker) {
                left: 12px !important;
                width: calc(100vw - 24px) !important;
                max-width: calc(100vw - 24px) !important;
            }
            [data-testid="stExpandSidebarButton"] {
                visibility: visible !important;
                opacity: 1 !important;
                pointer-events: auto !important;
                z-index: 1000008 !important;
            }

            div[data-testid="column"] { align-self: flex-start; }

            .metric-box {
                background: #FFFFFF;
                padding: 16px 20px;
                border-radius: 10px;
                border: 1px solid #E2E8F0;
                box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.05);
                margin-bottom: 8px;
            }
            .metric-label { color: #475569; font-size: 14px; font-weight: 600; margin-bottom: 6px; letter-spacing: 0; }
            .metric-value { color: #0F172A; font-size: 22px; font-weight: 750; letter-spacing: -0.02em; }

            /* 거래처 분석 — 기업정보 펼침 카드 가독성 (조회 로직은 그대로) */
            .tab2-kakao-addr {
                font-size: 14px !important;
                font-weight: 650 !important;
                line-height: 1.45 !important;
                margin-top: 6px !important;
                word-break: break-word;
            }
            .tab2-corp-card {
                background: #FFFFFF;
                border: 1px solid #CBD5E1;
                border-left: 4px solid #1D4ED8;
                border-radius: 12px;
                padding: 18px 20px 16px;
                margin: 10px 0 16px;
                box-shadow: 0 4px 10px -2px rgba(15, 23, 42, 0.08);
            }
            .tab2-corp-title {
                color: #0F172A;
                font-size: 18px;
                font-weight: 750;
                letter-spacing: -0.02em;
                line-height: 1.35;
                margin: 0 0 6px 0;
            }
            .tab2-corp-meta {
                color: #475569;
                font-size: 14px;
                font-weight: 600;
                line-height: 1.45;
                margin: 0 0 12px 0;
            }
            .tab2-corp-card .sec-title,
            .tab2-corp-sec .sec-title {
                color: #0F172A;
                font-size: 15px;
                font-weight: 750;
                letter-spacing: -0.01em;
                margin: 14px 0 8px;
                padding-top: 10px;
                border-top: 1px solid #E2E8F0;
            }
            .tab2-corp-card > .sec-title:first-of-type {
                border-top: 0;
                padding-top: 0;
                margin-top: 4px;
            }
            .tab2-corp-grid .row {
                display: grid;
                grid-template-columns: 7.2rem minmax(0, 1fr);
                gap: 6px 14px;
                padding: 8px 0;
                border-bottom: 1px solid #F1F5F9;
                align-items: start;
            }
            .tab2-corp-grid .row:last-child { border-bottom: 0; }
            .tab2-corp-grid .k {
                color: #475569;
                font-size: 14px;
                font-weight: 700;
                line-height: 1.45;
            }
            .tab2-corp-grid .v {
                color: #0F172A;
                font-size: 16px;
                font-weight: 650;
                line-height: 1.5;
                word-break: break-word;
            }
            .tab2-corp-op {
                display: inline-block;
                font-size: 15px !important;
                font-weight: 750 !important;
                line-height: 1.45;
            }
            .tab2-corp-sec {
                margin-top: 4px;
            }
            .tab2-corp-sec a {
                font-size: 15px;
                font-weight: 650;
                color: #1D4ED8;
                line-height: 1.45;
            }
            
            .sub-header {
                color: #0F172A;
                font-size: 18px;
                font-weight: 750;
                letter-spacing: -0.02em;
                line-height: 1.35;
                margin-top: 0 !important;
                margin-bottom: 14px;
                border-left: 4px solid #1D4ED8;
                padding-left: 12px;
            }

            /* 탭 본문 가독성 — 칼럼·위젯 순서·고정바는 그대로, 글씨·대비·줄간격만 */
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) p,
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) li,
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) [data-testid="stMarkdown"] p {
                font-size: 15px !important;
                line-height: 1.55 !important;
                color: #1E293B !important;
            }
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) [data-testid="stCaptionContainer"],
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) small[data-testid="stCaptionContainer"] {
                display: block !important;
                font-size: 13.5px !important;
                line-height: 1.5 !important;
                color: #475569 !important;
                font-weight: 500 !important;
            }
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) [data-testid="stWidgetLabel"] p,
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) [data-testid="stWidgetLabel"] label,
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) label {
                font-size: 13.5px !important;
                font-weight: 650 !important;
                color: #0F172A !important;
                line-height: 1.4 !important;
            }
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) [data-testid="stExpander"] summary,
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) [data-testid="stExpander"] summary p {
                font-size: 14.5px !important;
                font-weight: 650 !important;
                color: #0F172A !important;
                line-height: 1.4 !important;
            }
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) [data-testid="stDataFrame"] {
                font-size: 13.5px !important;
            }
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) h1,
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) h2,
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) h3 {
                color: #0F172A !important;
                letter-spacing: -0.02em;
                line-height: 1.35 !important;
            }

            .dashboard-tabs-host-compact [role="tabpanel"] {
                padding-top: 4mm !important;
                margin-top: 0 !important;
            }

            .dashboard-tab-title-row {
                min-height: 44px !important;
                align-items: flex-start !important;
            }
            
            div[role="radiogroup"] {
                padding: 10px;
                background: white;
                border-radius: 8px;
                border: 1px solid #E2E8F0;
            }

            /* ===== 상단 통합 고정바 (필터 + 탭) ===== */
            #dashboard-sticky-spacer {
                width: 100% !important;
                /* 기본 0 — JS가 fixed 직후 실측으로만 채움(사전 96/120이 이중 여백·출렁임 원인) */
                height: var(--dashboard-fixed-bar-height, 0px) !important;
                min-height: 0 !important;
                /* 간헐적 과대 스페이서(빈 화면) 상한 — 고정바 실측은 보통 100~160px */
                max-height: 220px !important;
                margin: 0 !important;
                padding: 0 !important;
                border: 0 !important;
                line-height: 0 !important;
                font-size: 0 !important;
                overflow: hidden !important;
                pointer-events: none !important;
                flex-shrink: 0 !important;
                background: transparent !important;
            }
            html.dashboard-touch-mode #dashboard-sticky-spacer {
                max-height: 280px !important;
            }
            /* spacer/필터 주변 Streamlit 래퍼 여백 제거 */
            [data-testid="stElementContainer"]:has(#dashboard-sticky-spacer),
            [data-testid="stMarkdownContainer"]:has(#dashboard-sticky-spacer),
            [data-testid="stVerticalBlock"]:has(> #dashboard-sticky-spacer),
            div:has(> #dashboard-sticky-spacer) {
                margin: 0 !important;
                padding: 0 !important;
                gap: 0 !important;
                min-height: 0 !important;
                border: none !important;
            }
            /* fixed 필터의 element-container 슬롯만 0 — 스페이서 컨테이너는 제외 */
            [data-testid="stElementContainer"]:has(.dashboard-filter-sticky):not(:has(#dashboard-sticky-spacer)),
            [data-testid="stElementContainer"]:has(> [data-testid="stVerticalBlockBorderWrapper"].dashboard-filter-sticky),
            [data-testid="stVerticalBlock"]:has(> [data-testid="stElementContainer"] .dashboard-filter-sticky):not(:has(#dashboard-sticky-spacer)):not(:has([data-testid="stTabs"])) {
                height: 0 !important;
                min-height: 0 !important;
                max-height: 0 !important;
                margin: 0 !important;
                padding: 0 !important;
                border: none !important;
                overflow: visible !important;
                flex: 0 0 0 !important;
            }
            /* 탭줄을 필터로 옮긴 뒤 host에 남는 빈 껍질 여백 제거 */
            html:has(.dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter)
                [data-testid="stTabs"]:not([role="tabpanel"] *) {
                margin-top: 0 !important;
                padding-top: 0 !important;
                gap: 0 !important;
            }
            html:has(.dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter)
                [data-testid="stTabs"]:not([role="tabpanel"] *) > div:not(:has([role="tabpanel"])):not(:has([data-testid="stTabsScrollLeft"])):not(:has([data-testid="stTabsScrollRight"])) {
                display: none !important;
                height: 0 !important;
                min-height: 0 !important;
                max-height: 0 !important;
                margin: 0 !important;
                padding: 0 !important;
                overflow: hidden !important;
                border: none !important;
                visibility: hidden !important;
                pointer-events: none !important;
            }
            html:has(.dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter)
                [data-testid="stElementContainer"]:has([data-testid="stTabs"]) {
                margin-top: 0 !important;
                padding-top: 0 !important;
            }

            #dashboard-top-shield {
                pointer-events: none !important;
            }

            section.main {
                overflow: visible !important;
            }

            .dashboard-tabs-host-compact {
                margin-top: 0 !important;
                padding-top: 0 !important;
                height: auto !important;
                max-height: none !important;
                overflow: visible !important;
            }

            /* 통합 고정바 = 탭줄을 필터 박스 안으로 장착.
               ⚠️ host 탭줄 숨김은 필터 안에 .dashboard-tabs-in-filter 가 있을 때만.
               (장착 전에 숨기면 탭바가 통째로 사라짐 — Cloud heavy 탭 무한로딩처럼 보임) */
            html:has(.dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter) .dashboard-filter-sticky {
                /* 좌·우·상 테두리 제거, 하단 구분선만 유지 → 본문과 이질감 제거 */
                border: none !important;
                border-bottom: 1px solid #BFDBFE !important;
                border-radius: 0 !important;
                box-shadow: none !important;
            }
            html:has(.dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter) .dashboard-filter-sticky::after {
                display: none !important;
            }
            html:has(.dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter)
                [data-testid="stTabs"]:not([role="tabpanel"] *) [role="tablist"] {
                display: none !important;
                visibility: hidden !important;
                height: 0 !important;
                max-height: 0 !important;
                min-height: 0 !important;
                overflow: hidden !important;
                margin: 0 !important;
                padding: 0 !important;
                border: none !important;
                pointer-events: none !important;
            }
            [data-testid="stTabsScrollLeft"],
            [data-testid="stTabsScrollRight"] {
                display: flex !important;
                visibility: visible !important;
                pointer-events: auto !important;
                opacity: 1 !important;
            }
            .dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter {
                display: flex !important;
                flex-wrap: nowrap !important;
                align-items: center !important;
                visibility: visible !important;
                height: auto !important;
                max-height: 56px !important;
                overflow-x: auto !important;
                overflow-y: hidden !important;
                margin: 0 !important;
                padding: 0 6px 2px 6px !important;
                /* 맥북 Cloud와 동일 — 탭줄을 밀지 않음 */
                transform: none !important;
                pointer-events: auto !important;
                position: relative !important;
                top: auto !important;
                left: auto !important;
                width: 100% !important;
                max-width: 100% !important;
                background: #FFFFFF !important;
                border: none !important;
                box-shadow: none !important;
                -webkit-overflow-scrolling: touch !important;
            }
            .dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter [role="tab"],
            .dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter [data-testid="stTab"] {
                flex: 0 0 auto !important;
                white-space: nowrap !important;
                pointer-events: auto !important;
            }
            /* 메인 탭줄 좌·우 화살표 — 잘린 탭을 가로 스크롤 */
            .dashboard-tab-scroll {
                display: flex !important;
                align-items: stretch !important;
                width: 100% !important;
                max-width: 100% !important;
                min-width: 0 !important;
                box-sizing: border-box !important;
                background: #FFFFFF !important;
                gap: 0 !important;
                overflow: hidden !important;
            }
            .dashboard-tab-scroll-btn {
                flex: 0 0 28px !important;
                width: 28px !important;
                min-width: 28px !important;
                border: none !important;
                background: #FFFFFF !important;
                color: #334155 !important;
                font-size: 22px !important;
                line-height: 1 !important;
                cursor: pointer !important;
                padding: 0 !important;
                margin: 0 !important;
                z-index: 1000004 !important;
                pointer-events: auto !important;
            }
            /* 위쪽 고정바 화살표만 제거. 아래 Streamlit 화살표는 그대로 */
            .dashboard-filter-sticky .dashboard-tab-scroll-btn {
                display: none !important;
            }
            .dashboard-tab-scroll-btn:hover:not(.dashboard-tab-scroll-end) {
                background: #F1F5F9 !important;
                color: #0F172A !important;
            }
            .dashboard-tab-scroll-btn.dashboard-tab-scroll-end {
                opacity: 0.28 !important;
                cursor: default !important;
            }
            [data-testid="stTabs"] [role="tabpanel"][hidden],
            [data-testid="stTabs"] [role="tabpanel"][aria-hidden="true"] {
                content-visibility: hidden !important;
            }
            .dashboard-tab-scroll > [role="tablist"],
            .dashboard-tab-scroll > [role="tablist"].dashboard-tabs-in-filter {
                flex: 1 1 0 !important;
                width: 0 !important;
                min-width: 0 !important;
                max-width: none !important;
                overflow-x: auto !important;
                overflow-y: hidden !important;
            }
            /* 공문 등 탭패널 안 중첩 tabs */
            html:has(.dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter)
                [role="tabpanel"] [data-testid="stTabs"] [role="tablist"] {
                display: flex !important;
                visibility: visible !important;
                height: auto !important;
                max-height: none !important;
                overflow: visible !important;
                pointer-events: auto !important;
                position: relative !important;
            }

            .dashboard-tabs-host-compact > div[role="tabpanel"]:not([hidden]),
            .dashboard-tabs-host-compact [role="tabpanel"]:not([hidden]) {
                display: block !important;
                height: auto !important;
                max-height: none !important;
                min-height: 0 !important;
                overflow: visible !important;
            }
            /* 숨긴 탭이 display:block 으로 쌓이면 고정바 아래 큰 빈 여백이 됨 */
            [data-testid="stTabs"] [role="tabpanel"][hidden],
            [data-testid="stTabs"] [role="tabpanel"][aria-hidden="true"],
            .dashboard-tabs-host-compact [role="tabpanel"][hidden],
            .dashboard-tabs-host-compact [role="tabpanel"][aria-hidden="true"] {
                display: none !important;
                visibility: hidden !important;
                height: 0 !important;
                min-height: 0 !important;
                max-height: 0 !important;
                overflow: hidden !important;
                padding: 0 !important;
                margin: 0 !important;
                border: 0 !important;
                content-visibility: hidden !important;
                pointer-events: none !important;
            }

            .dashboard-filter-sticky.dashboard-filter-sticky-with-tabs {
                /* 좌·우·상 테두리 제거, 하단 구분선만 유지 */
                border: none !important;
                border-bottom: 1px solid #BFDBFE !important;
                border-radius: 0 !important;
                box-shadow: none !important;
            }
            .dashboard-filter-sticky.dashboard-filter-sticky-with-tabs::after {
                display: none !important;
            }

            /* rerun 직후 JS가 dashboard-filter-sticky 클래스를 붙이기 전에도, 마커가 든
               필터 컨테이너(st.container(border=True))를 즉시 동일 스타일로 고정한다.
               → 거래처 변경 시 필터+탭이 잠깐 일반 흐름으로 처졌다 위로 튀는 "흔들림" 방지.
               (JS findFilterBox 가 클래스를 붙이는 대상과 동일 요소) */
            .dashboard-filter-sticky,
            [data-testid="stVerticalBlockBorderWrapper"]:has(#sticky-marker) {
                position: fixed !important;
                top: var(--dashboard-bar-top, 2.75rem) !important;
                left: var(--dashboard-bar-left, 0px) !important;
                width: var(--dashboard-bar-width, 100%) !important;
                max-width: var(--dashboard-bar-width, 100%) !important;
                z-index: 990 !important;
                background-color: #FFFFFF !important;
                /* 좌·우·상 테두리 제거, 하단 구분선만 유지 → 본문과 이질감 제거 */
                border: none !important;
                border-bottom: 1px solid #BFDBFE !important;
                border-radius: 0 !important;
                padding: 1px 6px 0 6px !important;
                box-shadow: none !important;
                box-sizing: border-box !important;
                overflow-x: visible !important;
                overflow-y: visible !important;
                margin: 0 !important;
            }

            .dashboard-filter-sticky-touch {
                z-index: 999980 !important;
                top: 2.75rem !important;
                border: 2px solid #2563EB !important;
                border-top: 3px solid #2563EB !important;
                border-radius: 0 0 8px 8px !important;
                padding: 8px 10px 0 10px !important;
                box-shadow: 0 8px 14px -4px rgba(37, 99, 235, 0.18) !important;
                margin-top: 0 !important;
                background-color: #FFFFFF !important;
            }

            /* iPad만: 흰 가림막이 좌 >> · 우 메뉴를 덮지 않게 끔.
               맥 실드 z-index 989는 그대로 */
            html.dashboard-touch-mode #dashboard-top-shield {
                display: none !important;
                height: 0 !important;
                z-index: 1 !important;
                pointer-events: none !important;
            }

            /* iPad만: 최상단 Streamlit 줄(좌 >> · 우 Share 등)은 고정바보다 위.
               고정 필터바는 그 아래에 둔다. */
            html.dashboard-touch-mode [data-testid="stHeader"] {
                position: fixed !important;
                top: 0 !important;
                left: 0 !important;
                right: 0 !important;
                height: auto !important;
                min-height: 2.5rem !important;
                overflow: visible !important;
                background: #FFFFFF !important;
                opacity: 1 !important;
                visibility: visible !important;
                display: flex !important;
                pointer-events: auto !important;
                z-index: 1000002 !important;
            }
            html.dashboard-touch-mode [data-testid="stToolbar"],
            html.dashboard-touch-mode [data-testid="stDecoration"] {
                display: flex !important;
                visibility: visible !important;
                opacity: 1 !important;
                pointer-events: auto !important;
                z-index: 1000003 !important;
            }
            html.dashboard-touch-mode [data-testid="stToolbar"] button,
            html.dashboard-touch-mode [data-testid="stToolbar"] a,
            html.dashboard-touch-mode [data-testid="stMainMenu"] {
                visibility: visible !important;
                opacity: 1 !important;
                pointer-events: auto !important;
                z-index: 1000003 !important;
            }

            /* 맥 로컬·Cloud: 좌 >> · 우 메뉴는 그대로 두고, Streamlit 헤더만 버튼 높이로
               줄여 고정바를 그 바로 아래까지 올린다. (iPad touch-mode 규칙은 위쪽 유지) */
            html:not(.dashboard-touch-mode) [data-testid="stHeader"] {
                min-height: 2.75rem !important;
                height: 2.75rem !important;
                overflow: visible !important;
                background: #FFFFFF !important;
                z-index: 1000002 !important;
            }
            html:not(.dashboard-touch-mode) [data-testid="stToolbar"],
            html:not(.dashboard-touch-mode) [data-testid="stDecoration"] {
                display: flex !important;
                visibility: visible !important;
                opacity: 1 !important;
                min-height: 2.75rem !important;
                height: 2.75rem !important;
                align-items: center !important;
            }
            /* >> 버튼: display는 Streamlit이 접힘일 때만 킴. 강제 flex는 비활성/유령 버튼을 만듦 */
            [data-testid="stExpandSidebarButton"],
            [data-testid="stSidebarCollapsedControl"],
            [data-testid="collapsedControl"] {
                pointer-events: auto !important;
                z-index: 1000006 !important;
            }

            html.dashboard-touch-mode [data-testid="stSidebar"],
            html.dashboard-touch-mode [data-testid="stSidebarBackdrop"],
            html.dashboard-touch-mode section[data-testid="stSidebar"] {
                z-index: 1000005 !important;
            }

            /* 터치에서도 세로 스크롤 유지 (visible로 바꾸면 스크롤이 죽는 기기 있음) */
            html.dashboard-touch-mode [data-testid="stAppViewContainer"] {
                overflow-x: hidden !important;
                overflow-y: auto !important;
                -webkit-overflow-scrolling: touch !important;
                touch-action: pan-y;
            }
            html.dashboard-touch-mode section.main,
            html.dashboard-touch-mode section.main .block-container {
                overflow-x: hidden !important;
                overflow-y: visible !important;
            }

            /* 고정바 내부 공백 최소화 */
            .dashboard-filter-sticky [data-testid="stVerticalBlock"],
            .dashboard-filter-sticky [data-testid="stHorizontalBlock"] {
                gap: 0.1rem !important;
            }
            .dashboard-filter-sticky [data-testid="column"] {
                padding-top: 0 !important;
                padding-bottom: 0 !important;
            }
            .dashboard-filter-sticky [data-testid="stWidgetLabel"],
            .dashboard-filter-sticky label {
                margin-bottom: 0 !important;
                padding-bottom: 0 !important;
                font-size: 11px !important;
                line-height: 1.15 !important;
                min-height: auto !important;
            }
            .dashboard-filter-sticky [data-testid="stTextInput"],
            .dashboard-filter-sticky [data-testid="stSelectbox"],
            .dashboard-filter-sticky [data-testid="stMultiSelect"] {
                margin-bottom: 0 !important;
                padding-bottom: 0 !important;
            }
            .dashboard-filter-sticky [data-testid="stTextInput"] > div > div,
            .dashboard-filter-sticky [data-baseweb="select"] > div {
                min-height: 1.85rem !important;
            }
            /* 필터 selectbox ▼ 목록 스크롤 */
            .dashboard-filter-sticky [data-baseweb="popover"] ul,
            .dashboard-filter-sticky [data-testid="stSelectboxVirtualDropdown"] {
                max-height: 280px !important;
                overflow-y: auto !important;
                -webkit-overflow-scrolling: touch !important;
            }
            .dashboard-filter-sticky [data-testid="stMarkdownContainer"] {
                margin: 0 !important;
                padding: 0 !important;
            }

            div[data-testid="stVerticalBlockBorderWrapper"].dashboard-filter-sticky {
                padding-top: 2px !important;
                padding-bottom: 0 !important;
            }

            /* 고정바 하단 구분선 — 가늘고 연하게 */
            .dashboard-filter-sticky::after {
                content: '' !important;
                display: block !important;
                height: 1px !important;
                margin: 2px -6px 0 -6px !important;
                background: #CBD5E1 !important;
                box-shadow: none !important;
                border-radius: 0 !important;
            }

            /* 탭 패널 높이 — 대시보드 메인 탭만 */
            .dashboard-tabs-host-compact,
            .dashboard-tabs-host-compact > div,
            .dashboard-tabs-host-compact [role="tabpanel"] {
                overflow: visible !important;
                max-height: none !important;
                height: auto !important;
            }

            div[data-testid="stDataFrame"] > div {
                -webkit-overflow-scrolling: touch;
            }

            /* 탭: 필터 고정바 내부 하단, 세로모드 가로 스크롤 */
            .dashboard-filter-sticky [role="tablist"],
            .dashboard-tabs-in-filter {
                display: flex !important;
                flex-wrap: nowrap !important;
                overflow-x: auto !important;
                overflow-y: visible !important;
                -webkit-overflow-scrolling: touch !important;
                width: 100% !important;
                max-width: 100% !important;
                margin-top: 1px !important;
                margin-bottom: 0 !important;
                padding: 0 0 2px 0 !important;
                border-top: 1px solid #E2E8F0 !important;
                background-color: #FFFFFF !important;
                box-sizing: border-box !important;
                scrollbar-width: none;
                touch-action: pan-x !important;
            }

            .dashboard-filter-sticky [role="tab"] {
                flex: 0 0 auto !important;
                white-space: nowrap !important;
                min-width: -webkit-max-content !important;
                min-width: max-content !important;
                padding: 2px 8px 3px 8px !important;
                font-size: 12px !important;
                pointer-events: auto !important;
                cursor: pointer !important;
            }

            .dashboard-filter-sticky-cloud {
                overflow-x: visible !important;
                overflow-y: visible !important;
            }

            .dashboard-filter-sticky-cloud [role="tablist"],
            .dashboard-filter-sticky-cloud .dashboard-tabs-in-filter {
                pointer-events: auto !important;
                touch-action: pan-x !important;
            }

            /* 프록시 탭바 잔여분 제거 — 로컬·Cloud·iPad 모두 네이티브 탭 */
            #dashboard-ipad-h-tabs {
                display: none !important;
                height: 0 !important;
                max-height: 0 !important;
                overflow: hidden !important;
                visibility: hidden !important;
                pointer-events: none !important;
            }
            .dashboard-ipad-hide-tabs {
                display: flex !important;
                visibility: visible !important;
                height: auto !important;
                max-height: none !important;
                overflow-x: auto !important;
                pointer-events: auto !important;
            }

            .dashboard-filter-sticky [role="tablist"]::-webkit-scrollbar,
            .dashboard-tabs-in-filter::-webkit-scrollbar,
            .dashboard-tab-scroll [role="tablist"]::-webkit-scrollbar {
                display: none;
            }
            .dashboard-tab-scroll [role="tablist"] {
                scrollbar-width: none;
            }

            .dashboard-tabs-host-compact [role="tabpanel"] {
                /* 고정바와 본문 사이 약 4mm 숨 쉴 간격 */
                padding-top: 4mm !important;
                margin-top: 0 !important;
            }

            .dashboard-tab-panel-head {
                padding-top: 0 !important;
                margin-top: 0 !important;
                margin-bottom: 4px !important;
            }

            .dashboard-tabs-host-compact [role="tabpanel"]:not([hidden]) {
                padding-bottom: 48px !important;
                padding-top: 4mm !important;
                margin-top: 0 !important;
                /* 큰 scroll-margin은 본문 클릭 시 scrollIntoView가 큰 공백을 만듦 */
                scroll-margin-top: 4mm !important;
            }
            /* 고정바 바로 아래 본문 첫 블록 여백 제거(탭패널 4mm만 유지) */
            section.main .block-container,
            [data-testid="stMainBlockContainer"],
            .stMainBlockContainer {
                padding-top: 0 !important;
            }
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]),
            [data-testid="stTabContent"] {
                padding-top: 4mm !important;
                margin-top: 0 !important;
            }
            [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) > div:first-child {
                margin-top: 0 !important;
                padding-top: 0 !important;
            }
            .dashboard-tabs-host-compact {
                margin-top: 0 !important;
                padding-top: 0 !important;
            }
            /* Streamlit 세로 gap이 고정바 아래 큰 흰 여백을 만듦 → 필터/스페이서 있는 블록만 0 */
            [data-testid="stVerticalBlock"]:has(> [data-testid="stElementContainer"]:has(#dashboard-sticky-spacer)),
            [data-testid="stVerticalBlock"]:has(> [data-testid="stElementContainer"]:has(#sticky-marker)) {
                gap: 0 !important;
                row-gap: 0 !important;
            }
            [data-testid="stElementContainer"]:has(> [data-testid="stTabs"]),
            [data-testid="stElementContainer"]:has([data-testid="stTabs"]) {
                margin-top: 0 !important;
                padding-top: 0 !important;
            }
            [data-testid="stTabs"] {
                margin-top: 0 !important;
                padding-top: 0 !important;
            }
            .dashboard-tab-panel-head.sub-header,
            .sub-header.dashboard-tab-panel-head {
                margin-top: 0 !important;
                padding-top: 0 !important;
            }

            /* Streamlit 기본 스크롤 복구 */
            [data-testid="stAppViewContainer"] {
                overflow-y: auto !important;
                overflow-x: hidden !important;
                -webkit-overflow-scrolling: touch !important;
            }

            .dashboard-filter-sticky [role="tab"] p,
            .dashboard-filter-sticky [role="tab"] span,
            .dashboard-filter-sticky [role="tab"] label {
                white-space: nowrap !important;
            }

            @media (max-width: 1024px) {
                .dashboard-filter-sticky {
                    padding: 2px 6px 0 6px !important;
                }

                .dashboard-filter-sticky [role="tab"] {
                    font-size: 10px !important;
                    padding: 2px 6px 3px 6px !important;
                }
            }

            /* iPad Mini 7 (CSS 744×1133) 세로 — 필터 2열 wrap, 탭 가로스크롤 */
            @media (max-width: 850px) {
                section.main .block-container {
                    padding-left: 0.45rem !important;
                    padding-right: 0.45rem !important;
                }
                #dashboard-sticky-spacer {
                    min-height: 0 !important;
                    height: var(--dashboard-fixed-bar-height, 0px) !important;
                }
                .dashboard-filter-sticky,
                .dashboard-filter-sticky-touch {
                    left: max(4px, env(safe-area-inset-left, 0px)) !important;
                    right: max(4px, env(safe-area-inset-right, 0px)) !important;
                    width: auto !important;
                    max-width: calc(100vw - 8px) !important;
                    padding: 4px 6px 0 6px !important;
                }
                .dashboard-filter-sticky [data-testid="stHorizontalBlock"] {
                    flex-wrap: wrap !important;
                    gap: 0.2rem 0.35rem !important;
                }
                .dashboard-filter-sticky [data-testid="column"] {
                    min-width: calc(50% - 0.25rem) !important;
                    flex: 1 1 calc(50% - 0.25rem) !important;
                    max-width: 100% !important;
                }
                .dashboard-filter-sticky [data-testid="column"]:nth-child(4),
                .dashboard-filter-sticky [data-testid="column"]:nth-child(5) {
                    flex: 1 1 100% !important;
                    min-width: 100% !important;
                }
                .dashboard-filter-sticky [role="tab"],
                .dashboard-filter-sticky-touch [role="tab"] {
                    font-size: 11px !important;
                    padding: 4px 8px !important;
                }
                .dashboard-filter-sticky [data-testid="stWidgetLabel"],
                .dashboard-filter-sticky label {
                    font-size: 10px !important;
                }
                .dashboard-tabs-host-compact [role="tabpanel"]:not([hidden]) {
                    padding-top: 4mm !important;
                    scroll-margin-top: 4mm !important;
                }
            }

            /* iPad Mini 7 가로 (CSS 1133×744) — 필터 한 줄, Safari 크롬 낮음 */
            @media (min-width: 851px) and (max-width: 1180px) and (orientation: landscape) {
                .dashboard-filter-sticky [data-testid="stHorizontalBlock"] {
                    flex-wrap: nowrap !important;
                }
                .dashboard-filter-sticky [data-testid="column"] {
                    min-width: 0 !important;
                    flex: 1 1 0 !important;
                    max-width: none !important;
                }
                .dashboard-filter-sticky [role="tab"] {
                    font-size: 12px !important;
                    padding: 3px 9px !important;
                }
                #dashboard-sticky-spacer {
                    min-height: 0 !important;
                    height: var(--dashboard-fixed-bar-height, 0px) !important;
                }
                html.dashboard-touch-mode .dashboard-filter-sticky-touch {
                    top: 2.75rem !important;
                    left: max(6px, env(safe-area-inset-left, 0px)) !important;
                    right: max(6px, env(safe-area-inset-right, 0px)) !important;
                    width: auto !important;
                    max-width: none !important;
                }
            }

            /* iPad 가로만: 사이드바 << 가 고정 헤더 뒤에 있지 않게.
               맥 로컬·Cloud 데스크톱은 dashboard-touch-mode 가 없어 적용되지 않음. */
            @media (orientation: landscape) and (hover: none) and (pointer: coarse) {
                html.dashboard-touch-mode .metric-box {
                    padding: 10px 8px !important;
                }
                html.dashboard-touch-mode .metric-label {
                    font-size: 12px !important;
                    line-height: 1.3 !important;
                }
                html.dashboard-touch-mode .metric-value {
                    font-size: 16px !important;
                    line-height: 1.2 !important;
                    white-space: nowrap !important;
                }
                html.dashboard-touch-mode .dashboard-filter-sticky,
                html.dashboard-touch-mode .dashboard-tab-scroll {
                    max-width: 100% !important;
                    min-width: 0 !important;
                    box-sizing: border-box !important;
                }
                html.dashboard-touch-mode .dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter {
                    width: 100% !important;
                    max-width: 100% !important;
                    min-width: 0 !important;
                    overflow-x: auto !important;
                    overflow-y: hidden !important;
                }
                html.dashboard-touch-mode [data-testid="stHorizontalBlock"]:has([data-testid="stDataFrame"]):has(.js-plotly-plot) {
                    flex-direction: column !important;
                }
                html.dashboard-touch-mode [data-testid="stHorizontalBlock"]:has([data-testid="stDataFrame"]):has(.js-plotly-plot) > [data-testid="stColumn"] {
                    width: 100% !important;
                    flex: 1 1 auto !important;
                    min-width: 0 !important;
                }
                html.dashboard-touch-mode [data-testid="stSidebarHeader"] {
                    margin-top: 2.75rem !important;
                    display: flex !important;
                    justify-content: flex-end !important;
                    align-items: center !important;
                    min-height: 2.25rem !important;
                    background: #F1F5F9 !important;
                    position: relative !important;
                    z-index: 2 !important;
                }
                html.dashboard-touch-mode [data-testid="stSidebarCollapseButton"] {
                    visibility: visible !important;
                    opacity: 1 !important;
                    display: flex !important;
                    pointer-events: auto !important;
                    position: relative !important;
                }
            }

            @media (orientation: portrait) and (max-width: 850px) {
                html.dashboard-touch-mode .dashboard-filter-sticky-touch {
                    top: 2.75rem !important;
                }
            }

            /* iPad 세로만: 고정 높이로 늘어난 블록이 제목 아래 빈칸을 만들지 않게.
               가로·맥은 이 쿼리에 안 걸린다. */
            @media (orientation: portrait) and (hover: none) and (pointer: coarse) {
                html.dashboard-touch-mode .dashboard-tabs-host-compact [data-testid="stVerticalBlock"],
                html.dashboard-touch-mode .dashboard-tabs-host-compact [data-testid="stVerticalBlockBorderWrapper"] {
                    height: auto !important;
                    min-height: 0 !important;
                    flex: 0 0 auto !important;
                    justify-content: flex-start !important;
                }
                html.dashboard-touch-mode .dashboard-tabs-host-compact [role="tabpanel"]:not([hidden]) {
                    min-height: 0 !important;
                    padding-bottom: 12px !important;
                }
                html.dashboard-touch-mode [data-testid="stElementContainer"]:has(iframe[height="0"]) {
                    height: 0 !important;
                    min-height: 0 !important;
                    max-height: 0 !important;
                    margin: 0 !important;
                    padding: 0 !important;
                    overflow: hidden !important;
                }
                html.dashboard-touch-mode [data-testid="stHorizontalBlock"]:has([data-testid="stDataFrame"]):has(iframe),
                html.dashboard-touch-mode [data-testid="stHorizontalBlock"]:has(.stCustomComponentV1) {
                    flex-direction: column !important;
                }
                html.dashboard-touch-mode [data-testid="stHorizontalBlock"]:has([data-testid="stDataFrame"]):has(iframe) > [data-testid="stColumn"],
                html.dashboard-touch-mode [data-testid="stHorizontalBlock"]:has([data-testid="stDataFrame"]):has(iframe) > div > [data-testid="stColumn"],
                html.dashboard-touch-mode [data-testid="stHorizontalBlock"]:has(.stCustomComponentV1) > [data-testid="stColumn"],
                html.dashboard-touch-mode [data-testid="stHorizontalBlock"]:has(.stCustomComponentV1) > div > [data-testid="stColumn"] {
                    width: 100% !important;
                    flex: 0 0 auto !important;
                    min-width: 0 !important;
                    max-width: 100% !important;
                }
            }

            /* iPad만: 필터 fixed 슬롯·Cloud 패드가 고정바 아래 흰 여백을 만들지 않게.
               맥북(로컬·Cloud)은 dashboard-touch-mode가 없어 적용되지 않음. */
            html.dashboard-touch-mode [data-testid="stElementContainer"]:has(.dashboard-filter-sticky):not(:has(#dashboard-sticky-spacer)) {
                height: 0 !important;
                min-height: 0 !important;
                max-height: 0 !important;
                margin: 0 !important;
                padding: 0 !important;
                overflow: visible !important;
                flex: 0 0 0 !important;
            }
            html.dashboard-touch-mode #dashboard-cloud-content-pad {
                height: 0 !important;
                min-height: 0 !important;
                max-height: 0 !important;
            }
            /* 아이패드·터치만 (맥북 hover 있음 → 미적용) */
            @media (hover: none) and (pointer: coarse) {
                #dashboard-cloud-content-pad {
                    height: 0 !important;
                    min-height: 0 !important;
                    max-height: 0 !important;
                }
            }

            @supports (top: env(safe-area-inset-top)) {
                .dashboard-filter-sticky {
                    padding-left: max(10px, env(safe-area-inset-left)) !important;
                    padding-right: max(10px, env(safe-area-inset-right)) !important;
                }
            }

            /* iPad 가로만: 오른쪽 여백 제거. 왼쪽과 맥 여백은 그대로. */
            @media (orientation: landscape) and (hover: none) and (pointer: coarse) {
                html.dashboard-touch-mode section.main .block-container,
                html.dashboard-touch-mode [data-testid="stMainBlockContainer"],
                html.dashboard-touch-mode .stMainBlockContainer {
                    padding-right: 0 !important;
                    max-width: 100% !important;
                }
                html.dashboard-touch-mode .dashboard-filter-sticky,
                html.dashboard-touch-mode .dashboard-filter-sticky-touch {
                    right: 0 !important;
                    padding-right: 0 !important;
                }
            }

            /* ==========================================
               [최종 팝업 방어 패치] 거대 하얀 박스 완벽 차단
               ========================================== */
            /* 1. 팝업창 가로 크기가 화면 전체를 덮는 현상 원천 차단 */
            div[data-baseweb="popover"] {
                max-width: 400px !important; 
            }
            
            /* 2. 검색 팝업 높이만 제한. 화면 전체를 키우는 padding(50vh/60vh)은 쓰지 않는다. */
            div[data-baseweb="popover"] > div,
            ul[role="listbox"] {
                max-height: 35vh !important;
                overflow-y: auto !important;
            }
            
            /* 3. 쓸데없는 경고 툴팁 아예 숨김 처리 */
            div[data-baseweb="tooltip"] {
                display: none !important;
                opacity: 0 !important;
                pointer-events: none !important;
            }
        </style>
        """,
        unsafe_allow_html=True
    )
# ==========================================
# 2. 날짜 파싱 및 데이터 정규화 유틸리티
# ==========================================
def parse_date_series_robust(series, default_year="2026"):
    if series.empty:
        return pd.Series(pd.NaT, index=series.index)
    s_str = series.astype(str).str.strip()
    parsed = pd.Series(pd.NaT, index=series.index)
    digits = s_str.str.replace(r"\D", "", regex=True)
    cond_8 = (digits.str.len() == 8) & parsed.isna()
    if cond_8.any():
        parsed[cond_8] = pd.to_datetime(
            digits[cond_8], format="%Y%m%d", errors="coerce"
        )
    cond_6 = (digits.str.len() == 6) & parsed.isna()
    if cond_6.any():
        parsed[cond_6] = pd.to_datetime(
            "20" + digits[cond_6], format="%Y%m%d", errors="coerce"
        )
    remaining_mask = (
        parsed.isna() & (s_str != "") & (s_str != "nan") & (s_str != "None")
    )
    if remaining_mask.any():
        rem_series = s_str[remaining_mask]
        parts_df = rem_series.str.split(r"[-/.\s]+", expand=True)
        parts_df = parts_df.apply(lambda col: col.str.strip()).replace("", None)
        num_parts = parts_df.notna().sum(axis=1)
        cond_3 = num_parts >= 3
        if cond_3.any():
            sub = parts_df[cond_3]
            y = sub[0].astype(str).str.strip()
            y = np.where(y.str.len() == 2, "20" + y, y)
            m = sub[1].astype(str).str.strip().str.zfill(2)
            d = sub[2].astype(str).str.strip().str.zfill(2)
            dt_str = y + "-" + m + "-" + d
            parsed.loc[sub.index] = pd.to_datetime(
                dt_str, format="%Y-%m-%d", errors="coerce"
            )
        cond_2 = num_parts == 2
        if cond_2.any():
            sub = parts_df[cond_2]
            m = sub[0].astype(str).str.strip().str.zfill(2)
            d = sub[1].astype(str).str.strip().str.zfill(2)
            dt_str = str(default_year) + "-" + m + "-" + d
            parsed.loc[sub.index] = pd.to_datetime(
                dt_str, format="%Y-%m-%d", errors="coerce"
            )
    valid_range = (parsed >= pd.Timestamp("2000-01-01")) & (
        parsed <= pd.Timestamp("2099-12-31")
    )
    parsed[~valid_range] = pd.NaT
    return parsed
def normalize_items_vectorized(df):
    if "품목명" not in df.columns or df.empty:
        return df
    p_str = df["품목명"].astype(str)
    p_upper = p_str.str.upper().str.replace(" ", "")
    is_bulk = p_upper.str.contains("BULK", na=False) | p_str.str.contains("벌크", na=False)
    
    is_ar = is_bulk & (p_upper.str.contains("AR", na=False) | p_str.str.contains("아르곤|아르", na=False))
    is_co2 = is_bulk & (p_upper.str.contains("CO2", na=False) | p_str.str.contains("탄산", na=False))
    is_o2 = is_bulk & ~is_co2 & (p_upper.str.contains("O2", na=False) | p_str.str.contains("산소", na=False))
    is_n2 = is_bulk & (p_upper.str.contains("N2", na=False) | p_str.str.contains("질소", na=False))
    is_n2_liter = is_n2 & (p_upper.str.contains(r"\bL\b|LITER", regex=True, na=False) | p_str.str.contains("리터", na=False))
    df.loc[is_ar, "품목명"] = "AR (kg, Bulk)"
    df.loc[is_co2, "품목명"] = "CO2 (kg, Bulk)"
    df.loc[is_o2, "품목명"] = "O2 (kg, Bulk)"
    df.loc[is_n2, "품목명"] = "N2 (kg, Bulk)"
    return df
def get_exact_original_price(series):
    s = series[series > 0]
    if s.empty:
        return 0
    return s.mode().iloc[0]


def _ensure_numeric_unit_price(df, col="단가"):
    """단가 열을 float64로 강제 — Cloud Python 3.14 / pandas setitem TypeError 방지."""
    out = df.copy()
    if col not in out.columns:
        out[col] = np.float64(0.0)
        return out
    out[col] = (
        pd.to_numeric(
            out[col].astype(str).str.replace(r"[^\d.-]", "", regex=True),
            errors="coerce",
        )
        .astype(np.float64)
        .fillna(0.0)
    )
    return out


def _apply_n2_bulk_price_multiplier(df, *, clients, item="N2 (kg, Bulk)", mult=1.238, col="단가"):
    """N2 벌크 특정 거래처 단가 보정 — loc setitem 대신 numpy 배열로 적용."""
    out = _ensure_numeric_unit_price(df, col)
    if out.empty or "거래처" not in out.columns or "품목명" not in out.columns:
        return out
    mask = (out["거래처"].isin(clients)) & (out["품목명"] == item)
    if not mask.any():
        return out
    prices = out[col].to_numpy(dtype=np.float64, copy=True)
    prices[mask.to_numpy()] *= float(mult)
    out[col] = prices
    return out


def apply_forward_unit_price(unit_price_df, qty_df, years, all_months):
    """당월 출고 없음(0)이어도 직전 최종 변경 단가를 이월 표시."""
    if unit_price_df.empty:
        return unit_price_df
    filled = unit_price_df.copy()
    chron_cols = [
        f"{yr[2:]}년 {m}"
        for yr in sorted(years)
        for m in all_months
        if f"{yr[2:]}년 {m}" in filled.columns
    ]
    # pandas 2.x: int64 열에 278.55 같은 소수 단가를 넣으면 TypeError
    for col in chron_cols:
        filled[col] = pd.to_numeric(filled[col], errors="coerce").fillna(0.0).astype(np.float64)
    for idx in filled.index:
        last_price = 0.0
        for col in chron_cols:
            price = float(filled.at[idx, col]) if pd.notna(filled.at[idx, col]) else 0.0
            qty = 0.0
            if idx in qty_df.index and col in qty_df.columns:
                qty = float(qty_df.at[idx, col]) if pd.notna(qty_df.at[idx, col]) else 0.0
            if qty > 0 and price > 0:
                last_price = price
            elif last_price > 0 and (qty == 0 or price == 0):
                filled.at[idx, col] = last_price
    return filled


def build_unit_price_change_pivot(unit_price_df, years, all_months, item_names=None):
    """단가표에서 최초 적용·변동 월만 남긴 추이표 (tab3 품목 선택 시 사용).

    item_names가 있으면 해당 품목만. 열=변동 연월, 값=그 시점 단가.
    """
    if unit_price_df is None or unit_price_df.empty:
        return pd.DataFrame()
    src = unit_price_df
    if item_names:
        keep = [i for i in item_names if i in src.index]
        if not keep:
            return pd.DataFrame()
        src = src.loc[keep]
    yrs = sorted([str(y) for y in years if y])
    chron_cols = [
        f"{yr[2:]}년 {m}"
        for yr in yrs
        for m in all_months
        if f"{yr[2:]}년 {m}" in src.columns
    ]
    if not chron_cols:
        return pd.DataFrame()

    change_months = []
    seen_m = set()
    per_item = {}
    for idx in src.index:
        prev = None
        hits = {}
        for col in chron_cols:
            raw = src.at[idx, col]
            if pd.isna(raw):
                continue
            val = float(raw)
            if val <= 0:
                continue
            if prev is None or abs(val - prev) > 0.5:
                hits[col] = val
                if col not in seen_m:
                    seen_m.add(col)
                    change_months.append(col)
                prev = val
        if hits:
            per_item[idx] = hits
    if not per_item:
        return pd.DataFrame()

    chron_rank = {c: i for i, c in enumerate(chron_cols)}
    change_months = sorted(change_months, key=lambda c: chron_rank.get(c, 10**9))
    out = pd.DataFrame(index=list(per_item.keys()), columns=change_months, dtype=float)
    for idx, hits in per_item.items():
        for col, val in hits.items():
            out.at[idx, col] = val
    return out


def _dash_excel_hex(color) -> str:
    """openpyxl PatternFill 용 RRGGBB."""
    s = str(color or "").strip()
    if not s:
        return "FFFFFF"
    low = s.lower()
    if low.startswith("rgb"):
        nums = re.findall(r"[\d.]+", s)
        if len(nums) >= 3:
            r, g, b = [max(0, min(255, int(float(n)))) for n in nums[:3]]
            return f"{r:02X}{g:02X}{b:02X}"
        return "FFFFFF"
    if s.startswith("#"):
        s = s[1:]
    if len(s) == 3:
        s = "".join(ch * 2 for ch in s)
    if len(s) >= 6 and all(c in "0123456789abcdefABCDEF" for c in s[:6]):
        return s[:6].upper()
    return "FFFFFF"


def _dash_excel_flatten_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if isinstance(out.columns, pd.MultiIndex):
        out.columns = [
            "_".join([str(c) for c in col if str(c) not in ("", "None", "nan")])
            for col in out.columns
        ]
    out.columns = [str(c) for c in out.columns]
    return out


def _dash_excel_heatmap_colors(data_df, cmap_name="Blues", axis=None, skip_last=False):
    """대시보드 background_gradient 와 같은 셀 배경·글자색."""
    out = {}
    if data_df is None or getattr(data_df, "empty", True):
        return out
    work = data_df.iloc[:-1] if skip_last and len(data_df.index) else data_df
    try:
        num = work.apply(pd.to_numeric, errors="coerce")
        num_cols = [c for c in num.columns if pd.api.types.is_numeric_dtype(num[c])]
        if not num_cols:
            return out
        num = num[num_cols].fillna(0.0)
        styler = num.style.background_gradient(cmap=cmap_name, axis=axis)
        styler._compute()
        ctx = getattr(styler, "ctx", None) or {}
        idxs = list(num.index)
        cols = list(num.columns)
        for (r, c), props in ctx.items():
            if r >= len(idxs) or c >= len(cols):
                continue
            bg, fg = "#FFFFFF", "#0F172A"
            for item in props:
                if not isinstance(item, (list, tuple)) or len(item) < 2:
                    continue
                k, v = str(item[0]).lower(), str(item[1]).strip()
                if "background" in k:
                    bg = v
                elif k == "color":
                    fg = v
            try:
                if abs(float(num.iat[r, c])) < 1e-12:
                    bg, fg = "#FFFFFF", "#0F172A"
            except Exception:
                pass
            out[(idxs[r], cols[c])] = (bg, fg)
    except Exception:
        pass
    return out


def _dash_excel_safe_sheet(name: str, used: set[str]) -> str:
    raw = re.sub(r'[\[\]\*\/\\\?\:]', "_", str(name or "Sheet")).strip() or "Sheet"
    raw = raw[:31]
    base, n = raw, 1
    while raw in used:
        n += 1
        suffix = f"_{n}"
        raw = (base[: 31 - len(suffix)] + suffix)
    used.add(raw)
    return raw


def convert_dash_excel_sheets(items):
    """탭·라벨로 고른 표를 대시보드 그라디언트·숫자양식과 같게 xlsx로 만든다.
    차트·페이지 배치는 엑셀 표로 옮기지 않는다."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    default = wb.active
    used_names: set[str] = set()
    header_fill = PatternFill("solid", fgColor="1E3A8A")
    header_font = Font(name="Malgun Gothic", bold=True, color="FFFFFF", size=10)
    index_fill = PatternFill("solid", fgColor="F8FAFC")
    sum_fill = PatternFill("solid", fgColor="E2E8F0")
    sum_font = Font(name="Malgun Gothic", bold=True, color="0F172A", size=10)
    body_font = Font(name="Malgun Gothic", color="0F172A", size=10)
    thin = Border(
        left=Side(style="thin", color="E2E8F0"),
        right=Side(style="thin", color="E2E8F0"),
        top=Side(style="thin", color="E2E8F0"),
        bottom=Side(style="thin", color="E2E8F0"),
    )
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")
    sheets_written = 0
    for spec in items or []:
        df = spec.get("df")
        if df is None or getattr(df, "empty", True):
            continue
        work = _dash_excel_flatten_df(df)
        scale = spec.get("scale")
        if scale not in (None, 0, 1) and isinstance(work, pd.DataFrame) and not work.empty:
            num_cols = work.select_dtypes(include=[np.number]).columns
            if len(num_cols):
                work = work.copy()
                work[num_cols] = work[num_cols] * float(scale)
        add_sum = bool(spec.get("add_sum"))
        if add_sum:
            work = get_display_df_with_sum(work, spec.get("sum_label") or "합계")
        index_name = spec.get("index_name")
        if index_name and getattr(work.index, "nlevels", 1) == 1 and work.index.name != index_name:
            work = work.copy()
            work.index.name = index_name
        use_index = bool(spec.get("use_index", True))
        num_fmt = spec.get("num_fmt") or "#,##0"
        cmap = spec.get("cmap")
        cmap_map = spec.get("cmap_map") or {}
        color_map = {}
        skip_last = add_sum and len(work.index) > 0
        if cmap:
            color_map.update(
                _dash_excel_heatmap_colors(
                    work, cmap_name=cmap, axis=spec.get("axis"), skip_last=skip_last
                )
            )
        for cols, cname in cmap_map.items():
            subset_cols = [c for c in cols if c in work.columns]
            if not subset_cols:
                continue
            color_map.update(
                _dash_excel_heatmap_colors(
                    work[subset_cols],
                    cmap_name=cname,
                    axis=spec.get("axis"),
                    skip_last=skip_last,
                )
            )
        ws = wb.create_sheet(_dash_excel_safe_sheet(spec.get("sheet") or "Sheet", used_names))
        index_names = []
        if use_index:
            names = list(work.index.names)
            if work.index.nlevels == 1:
                index_names = [names[0] if names and names[0] else "구분"]
            else:
                index_names = [
                    n if n else f"구분{i + 1}" for i, n in enumerate(names)
                ]
        headers = index_names + [str(c) for c in work.columns]
        for c, h in enumerate(headers, 1):
            cell = ws.cell(1, c, h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center
            cell.border = thin
        n_idx = len(index_names)
        last_r = 1 + len(work.index)
        numeric_cols = set(
            str(c)
            for c in work.select_dtypes(include=[np.number]).columns
        )
        for r_i, idx in enumerate(work.index):
            excel_r = r_i + 2
            is_sum = add_sum and r_i == len(work.index) - 1
            if n_idx == 1:
                idx_vals = [idx]
            elif n_idx > 1:
                idx_vals = list(idx) if isinstance(idx, tuple) else [idx]
            else:
                idx_vals = []
            for c_i, val in enumerate(idx_vals):
                cell = ws.cell(excel_r, c_i + 1, "" if val is None else str(val))
                cell.fill = sum_fill if is_sum else index_fill
                cell.font = sum_font if is_sum else body_font
                cell.alignment = left
                cell.border = thin
            for c_i, col in enumerate(work.columns):
                raw = work.iat[r_i, c_i]
                excel_c = n_idx + c_i + 1
                is_num = str(col) in numeric_cols
                if is_num:
                    try:
                        if pd.isna(raw):
                            val = None
                        else:
                            val = float(raw)
                    except (TypeError, ValueError):
                        val = raw
                        is_num = False
                else:
                    val = "" if raw is None or (isinstance(raw, float) and pd.isna(raw)) else raw
                cell = ws.cell(excel_r, excel_c, val)
                cell.border = thin
                cell.alignment = center if is_num else left
                if is_sum:
                    cell.fill = sum_fill
                    cell.font = sum_font
                else:
                    bg_fg = color_map.get((idx, col))
                    if bg_fg:
                        bg, fg = bg_fg
                        cell.fill = PatternFill("solid", fgColor=_dash_excel_hex(bg))
                        cell.font = Font(
                            name="Malgun Gothic",
                            color=_dash_excel_hex(fg),
                            size=10,
                        )
                    else:
                        cell.font = body_font
                if is_num and val is not None and not isinstance(val, str):
                    cell.number_format = num_fmt
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(last_r, 1)}"
        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = False
        for c in range(1, len(headers) + 1):
            maxlen = len(str(headers[c - 1] or ""))
            for r in range(2, min(last_r, 40) + 1):
                v = ws.cell(r, c).value
                if v is not None:
                    maxlen = max(maxlen, min(len(str(v)), 24))
            ws.column_dimensions[get_column_letter(c)].width = min(max(maxlen + 3, 9), 22)
        sheets_written += 1
    if default is not None:
        if sheets_written:
            wb.remove(default)
        else:
            default.title = "No Data"
            default["A1"] = "저장할 데이터가 없습니다."
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@st.cache_data
def convert_dfs_to_excel(dfs_dict):
    items = []
    for sheet_name, (df, use_index) in (dfs_dict or {}).items():
        items.append({"sheet": sheet_name, "df": df, "use_index": use_index})
    return convert_dash_excel_sheets(items)


def _dash_xlsx_from_styler(styler, sheet="표", hide_index=False) -> bytes:
    """st.dataframe 에 넘긴 Styler 그대로(그라디언트·숫자양식) 엑셀로."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    if styler is None:
        return convert_dash_excel_sheets([])
    data = getattr(styler, "data", None)
    sheet = _dash_excel_safe_sheet(sheet, set())
    try:
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            styler.to_excel(writer, sheet_name=sheet, index=not hide_index)
        raw = buf.getvalue()
        shp = getattr(data, "shape", None) or (0, 0)
        # 큰 표는 두 번째 워크북 패스를 생략해 클릭 응답을 지킨다.
        if int(shp[0] or 0) * int(shp[1] or 0) > 2500:
            return raw
        from openpyxl import load_workbook

        wb = load_workbook(io.BytesIO(raw))
        ws = wb[sheet]
        header_fill = PatternFill("solid", fgColor="1E3A8A")
        header_font = Font(name="Malgun Gothic", bold=True, color="FFFFFF", size=10)
        thin = Border(
            left=Side(style="thin", color="E2E8F0"),
            right=Side(style="thin", color="E2E8F0"),
            top=Side(style="thin", color="E2E8F0"),
            bottom=Side(style="thin", color="E2E8F0"),
        )
        max_r, max_c = ws.max_row or 1, ws.max_column or 1
        for c in range(1, max_c + 1):
            cell = ws.cell(1, c)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin
            letter = get_column_letter(c)
            maxlen = len(str(cell.value or ""))
            for r in range(2, min(max_r, 50) + 1):
                body = ws.cell(r, c)
                body.border = thin
                v = body.value
                if v is not None:
                    maxlen = max(maxlen, min(len(str(v)), 24))
            ws.column_dimensions[letter].width = min(max(maxlen + 3, 9), 22)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(max_c)}{max_r}"
        ws.sheet_view.showGridLines = False
        out = io.BytesIO()
        wb.save(out)
        return out.getvalue()
    except Exception:
        if data is not None and not getattr(data, "empty", True):
            return _dash_xlsx_from_df(data, sheet=sheet, hide_index=hide_index)
        return convert_dash_excel_sheets([])


_DASH_LBL_CSS_EMITTED = False


def _dash_xlsx_btn_css() -> None:
    global _DASH_LBL_CSS_EMITTED
    if _DASH_LBL_CSS_EMITTED:
        return
    _DASH_LBL_CSS_EMITTED = True
    st.markdown(
        """
        <style>
        .dash-lbl-inline {
          display: flex !important;
          align-items: center !important;
          min-height: 24px !important;
          width: auto !important;
          margin: 0 !important;
          padding: 0 !important;
        }
        .dash-lbl-inline > .sub-header,
        .dash-lbl-inline > div {
          margin: 0 !important;
          padding-top: 0 !important;
          padding-bottom: 0 !important;
          display: inline-flex !important;
          align-items: center !important;
          min-height: 24px !important;
          line-height: 24px !important;
          width: auto !important;
        }
        div[class*="st-key-dash_lbl_"] {
          margin: 0 0 10px 0 !important;
        }
        div[class*="st-key-dash_lbl_"] div[data-testid="stHorizontalBlock"] {
          justify-content: flex-start !important;
          align-items: center !important;
          gap: 6px !important;
          flex-wrap: nowrap !important;
        }
        div[class*="st-key-dash_lbl_"] div[data-testid="stHorizontalBlock"] > div {
          width: auto !important;
          flex: 0 0 auto !important;
          display: flex !important;
          align-items: center !important;
          margin: 0 !important;
          padding: 0 !important;
        }
        div[class*="st-key-dash_lbl_"] [data-testid="stMarkdown"],
        div[class*="st-key-dash_lbl_"] [data-testid="stMarkdownContainer"],
        div[class*="st-key-dash_lbl_"] [data-testid="element-container"],
        div[class*="st-key-dash_lbl_"] [data-testid="stDownloadButton"],
        div[class*="st-key-dash_xlsx_"] [data-testid="stDownloadButton"],
        div[class*="st-key-dash_png_"] [data-testid="stDownloadButton"] {
          width: fit-content !important;
          margin: 0 !important;
          padding: 0 !important;
          overflow: visible !important;
          display: flex !important;
          align-items: center !important;
        }
        div[class*="st-key-dash_lbl_"] [data-testid="stMarkdown"] p {
          margin: 0 !important;
          padding: 0 !important;
          line-height: 24px !important;
          font-size: inherit !important;
        }
        div[class*="st-key-dash_lbl_"] button,
        div[class*="st-key-dash_xlsx_"] button,
        div[class*="st-key-dash_png_"] button,
        div[class*="st-key-dash_lbl_"] button:hover,
        div[class*="st-key-dash_xlsx_"] button:hover,
        div[class*="st-key-dash_png_"] button:hover,
        div[class*="st-key-dash_lbl_"] button:focus,
        div[class*="st-key-dash_xlsx_"] button:focus,
        div[class*="st-key-dash_png_"] button:focus,
        div[class*="st-key-dash_lbl_"] button:active,
        div[class*="st-key-dash_xlsx_"] button:active,
        div[class*="st-key-dash_png_"] button:active {
          box-sizing: border-box !important;
          min-height: 24px !important;
          height: 24px !important;
          max-height: 24px !important;
          min-width: 0 !important;
          padding: 0 8px !important;
          border-radius: 6px !important;
          border: 1px solid #CBD5E1 !important;
          background: #F8FAFC !important;
          color: #334155 !important;
          font-size: 12px !important;
          font-weight: 700 !important;
          line-height: 22px !important;
          box-shadow: none !important;
          margin: 0 !important;
        }
        div[class*="st-key-dash_lbl_"] button p,
        div[class*="st-key-dash_xlsx_"] button p,
        div[class*="st-key-dash_png_"] button p {
          font-size: 12px !important;
          font-weight: 700 !important;
          line-height: 22px !important;
          margin: 0 !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _dash_png_from_fig(fig) -> tuple[bytes, str, str] | None:
    """그래프 PNG (kaleido). 클릭 시에만 호출한다."""
    if fig is None:
        return None
    try:
        raw = fig.to_image(format="png", scale=2, width=1200, height=700)
        if raw:
            return raw, "png", "image/png"
    except Exception:
        pass
    try:
        raw = fig.to_image(format="png", engine="kaleido")
        if raw:
            return raw, "png", "image/png"
    except Exception:
        return None
    return None


def _dash_xlsx_from_df(df, sheet="표", hide_index=True) -> bytes:
    if df is None or getattr(df, "empty", True):
        return convert_dash_excel_sheets([])
    return convert_dash_excel_sheets(
        [{"sheet": sheet, "df": df, "use_index": not hide_index}]
    )


def _dash_table_shape_sig(styler=None, df=None):
    src = None
    if styler is not None and hasattr(styler, "data"):
        src = styler.data
    elif df is not None:
        src = df
    if src is None:
        return None
    shp = getattr(src, "shape", None)
    if not shp or len(shp) < 2:
        return None
    return (int(shp[0]), int(shp[1]))


def _dash_build_xlsx_bytes(styler=None, df=None, *, sheet: str = "표", hide_index: bool = False):
    if styler is not None:
        empty = hasattr(styler, "data") and getattr(styler.data, "empty", False)
        if not empty:
            return _dash_xlsx_from_styler(styler, sheet=sheet, hide_index=hide_index)
    elif df is not None and not getattr(df, "empty", True):
        return _dash_xlsx_from_df(df, sheet=sheet, hide_index=hide_index)
    return None


@st.fragment
def _dash_label_with_xlsx(
    title_html: str,
    *,
    key: str,
    styler=None,
    file_name: str = "표.xlsx",
    hide_index: bool = False,
    sheet: str = "표",
    fig=None,
    graph_name: str | None = None,
    df=None,
    sheets=None,
) -> None:
    """라벨 제목 옆에 작은 엑셀·그래프 버튼.

    파일은 클릭 시에만 만들고, fragment라서 앱 전체를 다시 돌리지 않는다.
    sheets가 있으면 그 시트들을 한 파일로 저장한다. 없으면 기존 단일 표 경로.
    """
    sheet_items = [
        s
        for s in (sheets or [])
        if isinstance(s, dict)
        and s.get("df") is not None
        and not getattr(s.get("df"), "empty", True)
    ]
    _dash_xlsx_btn_css()
    has_table = False
    if sheet_items:
        has_table = True
    elif styler is not None:
        has_table = not (hasattr(styler, "data") and getattr(styler.data, "empty", False))
    elif df is not None and not getattr(df, "empty", True):
        has_table = True
    has_fig = fig is not None
    if not has_table and not has_fig:
        if title_html:
            st.markdown(title_html, unsafe_allow_html=True)
        return
    gname = graph_name or (str(file_name).rsplit(".", 1)[0] + ".png")
    if not str(gname).lower().endswith(".png"):
        gname = str(gname).rsplit(".", 1)[0] + ".png"
    if sheet_items:
        x_sig = tuple(
            (str(s.get("sheet") or ""), tuple(getattr(s.get("df"), "shape", ())))
            for s in sheet_items
        )
    else:
        x_sig = _dash_table_shape_sig(styler, df)
    x_key = f"_dash_xlsx_bytes_{key}"
    x_sig_key = f"_dash_xlsx_sig_{key}"
    xbytes = st.session_state.get(x_key)
    if xbytes is not None and st.session_state.get(x_sig_key) != x_sig:
        xbytes = None
        st.session_state.pop(x_key, None)
        st.session_state.pop(x_sig_key, None)
    p_key = f"_dash_png_{key}"
    packed = st.session_state.get(p_key) if has_fig else None
    label_html = f'<div class="dash-lbl-inline">{title_html or ""}</div>'
    with st.container(
        horizontal=True,
        gap="small",
        vertical_alignment="center",
        key=f"dash_lbl_{key}",
    ):
        if title_html:
            st.markdown(label_html, unsafe_allow_html=True)
        if has_table:
            if xbytes is None:
                if st.button(
                    "엑셀",
                    key=f"dash_xlsx_go_{key}",
                    help="화면에 보이는 표와 그라디언트 그대로 받습니다.",
                    type="secondary",
                    width="content",
                ):
                    try:
                        if sheet_items:
                            xbytes = convert_dash_excel_sheets(sheet_items)
                        else:
                            xbytes = _dash_build_xlsx_bytes(
                                styler, df, sheet=sheet, hide_index=hide_index
                            )
                    except Exception:
                        xbytes = None
                    if xbytes:
                        st.session_state[x_key] = xbytes
                        st.session_state[x_sig_key] = x_sig
            if xbytes:
                st.download_button(
                    "엑셀",
                    data=xbytes,
                    file_name=file_name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"dash_xlsx_{key}",
                    help="화면에 보이는 표와 그라디언트 그대로 받습니다.",
                    type="secondary",
                    on_click="ignore",
                    width="content",
                )
        if has_fig:
            if not packed:
                if st.button(
                    "그래프",
                    key=f"dash_png_go_{key}",
                    help="그래프 PNG 파일을 저장합니다.",
                    type="secondary",
                    width="content",
                ):
                    packed = _dash_png_from_fig(fig)
                    st.session_state[p_key] = packed
            if packed and packed[0]:
                raw, ext, mime = packed
                st.download_button(
                    "그래프",
                    data=raw,
                    file_name=gname if ext == "png" else gname.rsplit(".", 1)[0] + f".{ext}",
                    mime="image/png" if ext == "png" else mime,
                    key=f"dash_png_{key}",
                    help="그래프 PNG 파일을 저장합니다.",
                    type="secondary",
                    on_click="ignore",
                    width="content",
                )
            elif packed:
                st.caption("PNG로 만들지 못했습니다.")


def _ppt_format_value(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    if isinstance(val, (pd.Timestamp, datetime.datetime, datetime.date)):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, (int, np.integer)):
        return f"{val:,}"
    if isinstance(val, (float, np.floating)):
        if abs(val) >= 100:
            return f"{val:,.0f}"
        return f"{val:,.2f}"
    text = str(val).replace("\n", " ")
    return text[:40] + ("…" if len(text) > 40 else "")
def _ppt_add_title_bar(slide, title, subtitle=""):
    from pptx.util import Inches, Pt
    box = slide.shapes.add_textbox(Inches(0.4), Inches(0.25), Inches(9.2), Inches(0.7))
    tf = box.text_frame
    tf.text = title
    p = tf.paragraphs[0]
    p.font.size = Pt(24)
    p.font.bold = True
    if subtitle:
        sub = slide.shapes.add_textbox(Inches(0.4), Inches(0.85), Inches(9.2), Inches(0.45))
        stf = sub.text_frame
        stf.text = subtitle
        stf.paragraphs[0].font.size = Pt(11)
def _ppt_add_bullets(slide, lines, top=1.35):
    from pptx.util import Inches, Pt
    box = slide.shapes.add_textbox(Inches(0.55), Inches(top), Inches(9.0), Inches(5.5))
    tf = box.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.font.size = Pt(14)
        p.level = 0
def _ppt_add_dataframe(slide, df, max_rows=14, max_cols=8, top=1.25):
    from pptx.util import Inches
    if df is None or df.empty:
        _ppt_add_bullets(slide, ["표시할 데이터가 없습니다."], top=top)
        return
    view = df.copy()
    if isinstance(view.columns, pd.MultiIndex):
        view.columns = ["_".join(str(c) for c in col if c) for col in view.columns]
    view = view.iloc[:max_rows, :max_cols]
    rows = len(view) + 1
    cols = len(view.columns) + (1 if view.index.name or not isinstance(view.index, pd.RangeIndex) else 0)
    has_index = not isinstance(view.index, pd.RangeIndex) or view.index.name
    if not has_index:
        cols = len(view.columns)
    if cols == 0:
        _ppt_add_bullets(slide, ["표시할 데이터가 없습니다."], top=top)
        return
    left, width, height = Inches(0.35), Inches(9.3), Inches(0.28)
    table_shape = slide.shapes.add_table(rows, cols, left, Inches(top), width, height * rows)
    table = table_shape.table
    col_offset = 0
    if has_index:
        table.cell(0, 0).text = str(view.index.name or "")
        col_offset = 1
    for c, col_name in enumerate(view.columns):
        table.cell(0, c + col_offset).text = _ppt_format_value(col_name)
    for r in range(len(view)):
        row = view.iloc[r]
        if has_index:
            table.cell(r + 1, 0).text = _ppt_format_value(view.index[r])
        for c, col_name in enumerate(view.columns):
            table.cell(r + 1, c + col_offset).text = _ppt_format_value(row[col_name])
def _ppt_try_add_chart(slide, fig, top=1.2):
    from pptx.util import Inches
    if fig is None:
        return False
    try:
        img_bytes = fig.to_image(format="png", width=960, height=540, scale=1)
        slide.shapes.add_picture(io.BytesIO(img_bytes), Inches(0.45), Inches(top), width=Inches(9.1))
        return True
    except Exception:
        return False
def _ppt_new_content_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])
def _ppt_tab_slide(prs, tab_title, section_title, df, chart_fig=None, bullets=None):
    slide = _ppt_new_content_slide(prs)
    _ppt_add_title_bar(slide, tab_title, section_title)
    row_top = 1.25
    if bullets:
        _ppt_add_bullets(slide, bullets, top=row_top)
        row_top = 2.15
    if chart_fig is not None and _ppt_try_add_chart(slide, chart_fig, top=row_top):
        return
    _ppt_add_dataframe(slide, df, top=row_top)
def _ppt_cover_subtitle(latest_update_str, selected_client, selected_staff_tuple):
    today_str = datetime.date.today().strftime("%Y-%m-%d")
    staff_label = ", ".join(selected_staff_tuple) if selected_staff_tuple else "전체"
    return (
        f"생성일: {today_str}\n"
        f"데이터 기준: {latest_update_str}\n"
        f"조회 거래처: {selected_client}\n"
        f"담당자: {staff_label}"
    )
def _ppt_save_presentation(prs):
    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()
@st.cache_data(show_spinner="PPT 파일 생성 중...")
def convert_dashboard_to_ppt(
    latest_update_str,
    selected_client,
    selected_staff_tuple,
    latest_month_str_total,
    tot_sales_val,
    cur_sales_val,
    mom_rate_total,
    avg_rate_total,
    pivot_m_total,
    pivot_m_client,
    client_item_qty_pivot,
    sales_p,
    qty_p,
    staff_pivot,
    df_detail,
    filtered_debt_df,
    df_base,
    df_tank,
    df_vaporizer,
    df_integrated,
    all_months_tuple,
    years_tuple,
    target_items_tuple,
):
    try:
        from pptx import Presentation
    except ImportError as exc:
        raise ImportError("python-pptx 패키지가 필요합니다. pip install python-pptx") from exc
    all_months = list(all_months_tuple)
    years = list(years_tuple)
    target_items = list(target_items_tuple)
    prs = Presentation()
    cover = prs.slides.add_slide(prs.slide_layouts[0])
    cover.shapes.title.text = "통합 영업 분석 대시보드"
    cover.placeholders[1].text = _ppt_cover_subtitle(latest_update_str, selected_client, selected_staff_tuple)
    # Tab1
    _ppt_tab_slide(
        prs, "📌 Tab1 · 영업 종합 요약", "주요 실적 지표", pivot_m_total,
        bullets=[
            f"총 누적 매출(부가세 별도): {tot_sales_val:,.0f} 만원",
            f"최근 월 매출 ({latest_month_str_total}): {cur_sales_val:,.0f} 만원",
            f"전월 대비(MoM): {mom_rate_total:+.0f}%",
            f"월평균 대비 증감: {avg_rate_total:+.0f}%",
        ],
    )
    _ppt_tab_slide(
        prs, "📌 Tab1 · 영업 종합 요약", "연도별 월 매출 추이 (차트)", pivot_m_total,
        chart_fig=create_stacked_bar_chart(pivot_m_total, title_text=""),
    )
    _ppt_tab_slide(prs, "📌 Tab1 · 영업 종합 요약", "연도별 월 매출 (표)", pivot_m_total)
    if not df_base.empty and target_items:
        item_pivot = cached_get_item_pivot(
            df_base, target_items[0], "매출액 (만원)", all_months, years
        )
        _ppt_tab_slide(prs, "📌 Tab1 · 영업 종합 요약", f"주요 품목 분석 — {target_items[0]}", item_pivot)
    # Tab2
    tab2_title = f"🏢 Tab2 · 거래처 분석 [{selected_client}]"
    _ppt_tab_slide(
        prs, tab2_title, "연도별 월 매출 추이 (차트)", pivot_m_client,
        chart_fig=create_stacked_bar_chart(pivot_m_client, title_text="") if not pivot_m_client.empty else None,
    )
    _ppt_tab_slide(prs, tab2_title, "연도별 월 매출 (표)", pivot_m_client)
    _ppt_tab_slide(prs, tab2_title, "거래처별 품목 사용량", client_item_qty_pivot)
    # Tab3
    sales_view = sales_p / 10000 if not sales_p.empty else sales_p
    _ppt_tab_slide(prs, "📦 Tab3 · 품목 및 단가 분석", "품목별 매출액 (만원, 부가세 별도)", sales_view)
    _ppt_tab_slide(prs, "📦 Tab3 · 품목 및 단가 분석", "품목별 출고량", qty_p)
    # Tab4
    _ppt_tab_slide(prs, "👤 Tab4 · 담당자 & 상세내역", "담당자별 월 매출 (만원)", staff_pivot)
    detail_view = df_detail.sort_values(by="매출일_dt", ascending=False).head(20) if not df_detail.empty else df_detail
    _ppt_tab_slide(prs, "👤 Tab4 · 담당자 & 상세내역", "거래 상세 내역 (최신 20건)", detail_view)
    # Tab5
    _ppt_tab_slide(prs, "📌 Tab5 · 채권 관리", "채권 현황", filtered_debt_df)
    # Tab6
    if not df_base.empty:
        map_summary = (
            df_base.groupby("담당자")["거래처"].nunique().reset_index(name="거래처 수").sort_values("거래처 수", ascending=False)
        )
        addr_count = df_base["거래처"].nunique()
        _ppt_tab_slide(prs, "📍 Tab6 · 지도 분포", f"담당자별 거래처 수 (전체 {addr_count}곳)", map_summary)
    else:
        _ppt_tab_slide(prs, "📍 Tab6 · 지도 분포", "거래처 분포", pd.DataFrame())
    # Tab7
    _ppt_tab_slide(prs, "🏭 Tab7 · 설비 재고", "탱크 재고 현황", df_tank)
    _ppt_tab_slide(prs, "🏭 Tab7 · 설비 재고", "기화기 재고 현황", df_vaporizer)
    # Tab8
    _ppt_tab_slide(prs, "🛢️ Tab8 · 통합 탱크 재고", "통합 탱크 재고 현황", df_integrated)
    return _ppt_save_presentation(prs)
# ==========================================
# ★ 네이버 크롤링 + DART API 하이브리드 유틸리티 ★
# ==========================================
def _company_name_candidates(company_name):
    """DART/네이버 검색용 상호 후보 최적화 (무한로딩 폭탄 제거)"""
    raw = str(company_name or "").strip()
    cands = []

    def _add(x):
        x = re.sub(r"\s+", " ", str(x or "").strip())
        if x and len(x) > 1 and x not in cands:
            cands.append(x)

    # 1. 괄호 안의 내용(구상호) 및 법인 표기 완전 제거 -> 핵심 이름만 쏙 뽑기 (예: 라쿨)
    core_name = re.sub(r"\(.*?\)|\[.*?\]|\(주\)|주식회사|㈜|\(유\)|유한회사", "", raw).strip()
    _add(core_name)
    
    # 2. 원래 이름에서 괄호만 제거한 버전 (예: 라쿨 주식회사)
    no_bracket = re.sub(r"\(.*?\)|\[.*?\]", "", raw).strip()
    _add(no_bracket)

    # 핵심 키워드 딱 2개까지만 반환 (후보가 많아지면 수십번 API를 긁어 앱이 뻗는 현상 원천 차단)
    return cands[:2]


def _dart_first_corp_row(by_name):
    """company_by_name 결과(list/DataFrame)에서 첫 법인 dict 추출."""
    rows = _dart_corp_rows(by_name)
    return rows[0] if rows else None


def _dart_corp_rows(by_name):
    """company_by_name 결과 → dict 리스트."""
    if by_name is None:
        return []
    if isinstance(by_name, pd.DataFrame):
        if by_name.empty:
            return []
        return [r.to_dict() for _, r in by_name.iterrows()]
    if isinstance(by_name, list):
        return [r for r in by_name if isinstance(r, dict)]
    if isinstance(by_name, dict) and by_name.get("corp_code"):
        return [by_name]
    return []


def _loc_tokens_from_address(address):
    """주소에서 동명회사 구분용 지역 토큰 (시/군/구·읍/면/동 등)."""
    if not address or str(address).strip() in ("", "등록된 주소 정보가 없습니다."):
        return []
    a = re.sub(r"\(.*?\)|\[.*?\]", " ", str(address))
    tokens = []
    for m in re.finditer(
        r"((?:서울|부산|대구|인천|광주|대전|울산|세종)특별시|세종특별자치시|"
        r"경기(?:도)?|충남|충북|전남|전북|경남|경북|강원(?:도)?|제주(?:도)?)",
        a,
    ):
        tokens.append(m.group(1))
    for m in re.finditer(r"([가-힣]+(?:시|군|구))", a):
        tokens.append(m.group(1))
    for m in re.finditer(r"([가-힣]+(?:읍|면|동|리))", a):
        tokens.append(m.group(1))
    out = []
    for t in tokens:
        t = str(t).strip()
        if t and t not in out:
            out.append(t)
    return out[:8]


def _score_text_vs_loc_tokens(text, tokens):
    if not tokens:
        return 0
    blob = str(text or "")
    return sum(1 for t in tokens if t and t in blob)


def _factory_err_is_fatal(err: str) -> bool:
    """키 오류만 즉시 중단. 빈 본문·타임아웃은 재시도 대상."""
    s = str(err or "")
    return any(
        x in s
        for x in (
            "SERVICE_KEY",
            "등록되지 않은 서비스키",
            "UNAUTHORIZED",
            "만료",
            "폐기",
            "INVALID_SERVICE_KEY",
        )
    )


def _factory_err_is_transient(err: str) -> bool:
    s = str(err or "").lower()
    return any(
        x in s
        for x in (
            "empty_body",
            "timeout",
            "해외ip",
            "timed out",
            "connection",
            "max retries",
            "temporarily",
        )
    )


def _api_clear_soft_block(*flags: str) -> None:
    for flag in flags:
        st.session_state.pop(flag, None)
        st.session_state.pop(f"{flag}_n", None)
        st.session_state.pop(f"{flag}_until", None)


def _api_should_skip(flag: str) -> bool:
    """연속 실패 후에만 잠깐 쉬고, 쿨다운이 끝나면 다시 시도."""
    until = float(st.session_state.get(f"{flag}_until") or 0)
    if until and until > time.time():
        return True
    if until and until <= time.time():
        _api_clear_soft_block(flag)
    return False


def _api_note_fail(flag: str, *, threshold: int = 3, cooldown_s: float = 90) -> None:
    n = int(st.session_state.get(f"{flag}_n") or 0) + 1
    st.session_state[f"{flag}_n"] = n
    if n >= int(threshold):
        st.session_state[flag] = True
        st.session_state[f"{flag}_until"] = time.time() + float(cooldown_s)


def _api_note_ok(flag: str) -> None:
    _api_clear_soft_block(flag)


class _LookupTransientError(RuntimeError):
    """캐시에 넣지 말 일시 오류 (타임아웃·빈 본문)."""


# --- 공장등록(팩토리온) 공공데이터 — tab2 기업정보 보강용 ---
FACTORY_KEY_FILE = os.path.join(CACHE_DIR, "factory_api_key.txt")
FACTORY_API_PROD_URL = (
    "https://apis.data.go.kr/B550624/fctryRegistInfo/getFctryPrdctnService_v2"
)
FACTORY_API_LAND_URL = (
    "https://apis.data.go.kr/B550624/fctryRegistLndpclInfo/getFctryLndpclService"
)


def _load_factory_api_key():
    """Secrets → 로컬 파일 → session 순. 사이드바(DART)와 분리."""
    try:
        secrets = getattr(st, "secrets", None)
        if secrets is not None:
            for k in (
                "FACTORY_API_KEY",
                "DATA_GO_KR_SERVICE_KEY",
                "factory_api_key",
            ):
                try:
                    v = secrets.get(k) if hasattr(secrets, "get") else secrets[k]
                except Exception:
                    v = None
                if v and str(v).strip():
                    return str(v).strip()
    except Exception:
        pass
    try:
        if os.path.exists(FACTORY_KEY_FILE):
            with open(FACTORY_KEY_FILE, "r", encoding="utf-8") as f:
                v = f.read().strip()
                if v:
                    return v
    except Exception:
        pass
    return str(st.session_state.get("_factory_api_key") or "").strip()


def _persist_factory_api_key(key):
    key = str(key or "").strip()
    if not key:
        return
    st.session_state["_factory_api_key"] = key
    try:
        with open(FACTORY_KEY_FILE, "w", encoding="utf-8") as f:
            f.write(key)
    except Exception:
        pass


def _fmt_factory_area(val):
    """면적 표시 — 정수만."""
    if val is None or str(val).strip() in ("", "None", "nan"):
        return ""
    try:
        s = str(val).replace(",", "").strip()
        return f"{int(round(float(s))):,}㎡"
    except Exception:
        return str(val).strip()


def _fmt_factory_date(val):
    s = re.sub(r"\D", "", str(val or ""))
    if len(s) >= 8:
        return f"{s[:4]}-{s[4:6]}-{s[6:8]}"
    return str(val or "").strip()


def _factory_extract_items(payload):
    """공공데이터 JSON/XML-ish dict → item list."""
    if payload is None:
        return [], "응답 없음"
    if not isinstance(payload, dict):
        return [], "응답 형식 오류"

    # gateway error envelope
    gw = payload.get("OpenAPI_ServiceResponse") or {}
    if isinstance(gw, dict) and gw.get("cmmMsgHeader"):
        hdr = gw.get("cmmMsgHeader") or {}
        msg = hdr.get("returnAuthMsg") or hdr.get("errMsg") or "API 게이트웨이 오류"
        return [], str(msg)

    resp = payload.get("response") if isinstance(payload.get("response"), dict) else payload
    header = resp.get("header") if isinstance(resp, dict) else None
    body = resp.get("body") if isinstance(resp, dict) else None
    if isinstance(header, dict):
        code = str(header.get("resultCode") or "")
        if code and code not in ("00", "0", "000"):
            return [], str(header.get("resultMsg") or f"오류코드 {code}")
    if not isinstance(body, dict):
        return [], "데이터 없음"
    items = body.get("items")
    if items is None or items == "" or items == {}:
        return [], ""
    if isinstance(items, dict):
        item = items.get("item")
    else:
        item = items
    if item is None:
        return [], ""
    if isinstance(item, list):
        return [x for x in item if isinstance(x, dict)], ""
    if isinstance(item, dict):
        return [item], ""
    return [], "항목 파싱 실패"


def _factory_parse_response_text(text):
    """JSON 우선, 실패 시 XML → dict. 빈 본문은 안내 메시지로 반환."""
    raw = (text or "").strip()
    if not raw:
        return {
            "OpenAPI_ServiceResponse": {
                "cmmMsgHeader": {
                    "errMsg": "EMPTY_BODY",
                    "returnAuthMsg": (
                        "API 응답이 비어 있습니다. "
                        "일반 인증키·활용신청(승인)을 확인하세요."
                    ),
                }
            }
        }
    if raw[0] in "{[":
        try:
            return json.loads(raw)
        except Exception as e:
            return {
                "OpenAPI_ServiceResponse": {
                    "cmmMsgHeader": {
                        "errMsg": "JSON_PARSE_FAIL",
                        "returnAuthMsg": f"JSON 파싱 실패: {e}",
                    }
                }
            }
    if raw[0] == "<" or raw.lstrip().startswith("<?xml"):
        low = raw[:80].lower()
        if "<html" in low or "<!doctype" in low:
            snippet = re.sub(r"\s+", " ", raw)[:160]
            return {
                "OpenAPI_ServiceResponse": {
                    "cmmMsgHeader": {
                        "errMsg": "HTML_BODY",
                        "returnAuthMsg": f"HTML 응답(키/URL 확인): {snippet}",
                    }
                }
            }
        try:
            import xml.etree.ElementTree as ET

            root = ET.fromstring(raw)

            def _xml_to_obj(el):
                children = list(el)
                if not children:
                    return (el.text or "").strip()
                grouped = {}
                for ch in children:
                    grouped.setdefault(ch.tag, []).append(_xml_to_obj(ch))
                out = {}
                for tag, vals in grouped.items():
                    out[tag] = vals[0] if len(vals) == 1 else vals
                return out

            return {root.tag: _xml_to_obj(root)}
        except Exception as e:
            return {
                "OpenAPI_ServiceResponse": {
                    "cmmMsgHeader": {
                        "errMsg": "XML_PARSE_FAIL",
                        "returnAuthMsg": f"XML 파싱 실패: {e}",
                    }
                }
            }
    snippet = re.sub(r"\s+", " ", raw)[:160]
    return {
        "OpenAPI_ServiceResponse": {
            "cmmMsgHeader": {
                "errMsg": "NON_JSON_BODY",
                "returnAuthMsg": f"JSON/XML이 아닌 응답: {snippet}",
            }
        }
    }


def _factory_is_auth_error(err):
    s = str(err or "")
    return any(
        x in s
        for x in (
            "SERVICE_KEY",
            "등록되지 않은 서비스키",
            "UNAUTHORIZED",
            "인증키",
            "INVALID_SERVICE_KEY",
        )
    )


def _factory_http_get(url, api_key, extra_params, timeout=10):
    """data.go.kr 호출. 짧은 타임아웃·1회 실패로 세션을 영구 차단하지 않음."""
    if _api_should_skip("factory_is_blocked"):
        return {
            "OpenAPI_ServiceResponse": {
                "cmmMsgHeader": {
                    "errMsg": "COOLDOWN",
                    "returnAuthMsg": "공장등록 서버가 잠시 응답이 없습니다. 「다시 조회」를 눌러 주세요.",
                }
            }
        }

    raw_key = str(api_key or "").strip()
    decoded = urllib.parse.unquote(raw_key)
    encoded = urllib.parse.quote(decoded, safe="")

    base_extra = {}
    for k, v in (extra_params or {}).items():
        if v is not None and str(v).strip() != "":
            base_extra[k] = str(v).strip()

    attempts = [("params", decoded)]
    if encoded != decoded:
        attempts.append(("raw", encoded))
    if "%" in raw_key and raw_key not in (encoded, decoded):
        attempts.append(("raw", raw_key))

    headers = {
        "User-Agent": "Mozilla/5.0 (compatible; office-dashboard/1.0)",
        "Accept": "application/json, application/xml, text/xml, */*",
    }
    last_payload = None
    last_auth_err = ""
    last_net_err = ""
    for mode, key in attempts:
        for resp_type in ("json", "xml"):
            q = {"pageNo": "1", "numOfRows": "20", "type": resp_type}
            q.update(base_extra)
            for try_i in range(2):
                try:
                    if mode == "params":
                        params = dict(q)
                        params["serviceKey"] = key
                        r = requests.get(url, params=params, headers=headers, timeout=timeout)
                    else:
                        qs = urllib.parse.urlencode(q, doseq=True)
                        r = requests.get(
                            f"{url}?serviceKey={key}&{qs}",
                            headers=headers,
                            timeout=timeout,
                        )
                    payload = _factory_parse_response_text(r.text)
                    last_payload = payload
                    items, err = _factory_extract_items(payload)
                    if items or not err:
                        _api_note_ok("factory_is_blocked")
                        return payload
                    if _factory_is_auth_error(err):
                        last_auth_err = err
                        break
                    if _factory_err_is_transient(err) and try_i == 0:
                        time.sleep(0.4)
                        continue
                    break
                except Exception as e:
                    last_net_err = str(e)
                    err_str = last_net_err.lower()
                    retryable = any(
                        x in err_str
                        for x in ("timeout", "timed out", "connection", "max retries", "reset")
                    )
                    if retryable and try_i == 0:
                        time.sleep(0.5)
                        continue
                    if retryable:
                        _api_note_fail("factory_is_blocked", threshold=3, cooldown_s=90)
                        last_payload = {
                            "OpenAPI_ServiceResponse": {
                                "cmmMsgHeader": {
                                    "errMsg": "TIMEOUT",
                                    "returnAuthMsg": (
                                        "공장등록 서버 응답이 느립니다. "
                                        "잠시 후 「다시 조회」를 눌러 주세요."
                                    ),
                                }
                            }
                        }
                    else:
                        last_payload = {
                            "OpenAPI_ServiceResponse": {
                                "cmmMsgHeader": {
                                    "errMsg": "REQUEST_FAIL",
                                    "returnAuthMsg": last_net_err,
                                }
                            }
                        }
                    break
            if last_auth_err:
                break

    if last_auth_err:
        return {
            "OpenAPI_ServiceResponse": {
                "cmmMsgHeader": {
                    "errMsg": "SERVICE_KEY_ERROR",
                    "returnAuthMsg": f"등록되지 않은 서비스키 (원문: {last_auth_err})",
                }
            }
        }
    return last_payload or {
        "OpenAPI_ServiceResponse": {
            "cmmMsgHeader": {
                "errMsg": "NO_RESPONSE",
                "returnAuthMsg": last_net_err or "공장등록 API 응답을 받지 못했습니다.",
            }
        }
    }


def _factory_pick_best(items, loc_tokens, company_names):
    """주소 토큰 우선, 없으면 상호 유사도로 1건 선택. 주소 있는데 0점이면 거부."""
    if not items:
        return None, 0
    name_cores = []
    for n in company_names or []:
        core = re.sub(
            r"주식회사|㈜|\(주\)|유한회사|\(유\)|\s+",
            "",
            str(n or ""),
        )
        if core:
            name_cores.append(core)

    best = None
    best_score = -1
    for it in items:
        if not isinstance(it, dict):
            continue
        adres = str(it.get("rnAdres") or it.get("adres") or "")
        loc_score = _score_text_vs_loc_tokens(adres, loc_tokens)
        nm = str(it.get("cmpnyNm") or "")
        nm_core = re.sub(
            r"주식회사|㈜|\(주\)|유한회사|\(유\)|\s+",
            "",
            nm,
        )
        name_hit = 1 if any(c and (c in nm_core or nm_core in c) for c in name_cores) else 0
        score = loc_score * 10 + name_hit
        if score > best_score:
            best_score = score
            best = it
    if loc_tokens and best is not None:
        adres = str(best.get("rnAdres") or best.get("adres") or "")
        if _score_text_vs_loc_tokens(adres, loc_tokens) <= 0:
            return None, 0
    return best, best_score


def _factory_row_to_info(prod_row, land_row=None):
    row = dict(prod_row or {})
    if isinstance(land_row, dict):
        for k, v in land_row.items():
            if v is not None and str(v).strip() != "":
                row[k] = v
    area_land = _fmt_factory_area(row.get("fctryLndpclAr"))
    area_bldg = _fmt_factory_area(row.get("fctryDongBuldAr"))
    return {
        "ok": True,
        "company": str(row.get("cmpnyNm") or "").strip(),
        "ceo": str(row.get("rprsntvNm") or "").strip(),
        "address": str(row.get("rnAdres") or row.get("adres") or "").strip(),
        "industry": str(row.get("indutyNm") or "").strip(),
        "product": str(row.get("mainProductCn") or "").strip(),
        "land_area": area_land,
        "bldg_area": area_bldg,
        "zone": str(row.get("spfcSeCodeNm") or "").strip(),
        "admin": str(row.get("cvplChrgOrgnztNm") or "").strip(),
        "reg_date": _fmt_factory_date(row.get("frstFctryRegistDe")),
        "tel": str(row.get("cmpnyTelno") or "").strip(),
        "fax": str(row.get("cmpnyFxnum") or "").strip(),
        "homepage": str(row.get("hmpadr") or "").strip(),
        "employees": str(row.get("allEmplyCo") or "").strip(),
        "complex": str(row.get("irsttNm") or "").strip(),
        "manage_no": str(row.get("fctryManageNo") or "").strip(),
        "source": "한국산업단지공단 공장등록(팩토리온)",
        "source_url": "https://www.data.go.kr/data/15087611/openapi.do",
        "error": "",
    }


@st.cache_data(ttl=86400, show_spinner=False)
def fetch_factory_registry(company_name, address=None, api_key=None, _cache_v=5):
    """공장등록 생산정보+필지정보 조회. 상호+주소로 동명 오매칭 방지."""
    empty = {
        "ok": False,
        "company": "",
        "ceo": "",
        "address": "",
        "industry": "",
        "product": "",
        "land_area": "",
        "bldg_area": "",
        "zone": "",
        "admin": "",
        "reg_date": "",
        "tel": "",
        "fax": "",
        "homepage": "",
        "employees": "",
        "complex": "",
        "manage_no": "",
        "source": "한국산업단지공단 공장등록(팩토리온)",
        "source_url": "https://www.data.go.kr/data/15087611/openapi.do",
        "error": "",
    }
    key = str(api_key or "").strip()
    if not key:
        empty["error"] = "공장등록 API 키가 없습니다. (공공데이터포털 인증키)"
        return empty

    candidates = _company_name_candidates(company_name)
    loc_tokens = _loc_tokens_from_address(address)
    adres_hint = " ".join(loc_tokens[:2]).strip() if loc_tokens else ""

    def _search(url, names, with_adres=True):
        last_err = ""
        found = []
        for name in names:
            params = {"cmpnyNm": name}
            if with_adres and adres_hint:
                params["adres"] = adres_hint
            payload = _factory_http_get(url, key, params)
            items, err = _factory_extract_items(payload)
            if err and not items:
                last_err = err
                if _factory_err_is_fatal(err):
                    return [], err, True
                continue
            if items:
                found = items
                break
        return found, last_err, False

    # 1) 회사명(+지역) → 2) 회사명만 (지역 파라미터 때문에 0건 나는 경우 완화)
    prod_items, last_err, fatal = _search(
        FACTORY_API_PROD_URL, candidates[:5], with_adres=True
    )
    if fatal:
        empty["error"] = last_err
        return empty
    if not prod_items:
        prod_items, last_err2, fatal = _search(
            FACTORY_API_PROD_URL, candidates[:5], with_adres=False
        )
        last_err = last_err2 or last_err
        if fatal:
            empty["error"] = last_err
            return empty

    if not prod_items:
        land_items, last_err3, fatal = _search(
            FACTORY_API_LAND_URL, candidates[:4], with_adres=True
        )
        if fatal:
            empty["error"] = last_err3
            return empty
        if not land_items:
            land_items, last_err4, fatal = _search(
                FACTORY_API_LAND_URL, candidates[:4], with_adres=False
            )
            last_err3 = last_err4 or last_err3
            if fatal:
                empty["error"] = last_err3
                return empty
        best, _ = _factory_pick_best(land_items, loc_tokens, candidates)
        if best:
            return _factory_row_to_info(best, best)
        empty["error"] = (
            last_err
            or last_err3
            or (
                f"『{candidates[0] if candidates else company_name}』 "
                "공장등록 정보가 없습니다. "
                "(미등록·500㎡ 미만·상호 불일치 가능)"
            )
        )
        if _factory_err_is_transient(empty["error"]):
            raise _LookupTransientError(empty["error"])
        return empty

    best_prod, score = _factory_pick_best(prod_items, loc_tokens, candidates)
    # 주소 토큰 전부 거절됐을 때: 상호만 정확히 맞는 1건이면 허용
    if not best_prod and prod_items and loc_tokens:
        name_only = []
        for it in prod_items:
            nm = re.sub(
                r"주식회사|㈜|\(주\)|유한회사|\(유\)|\s+",
                "",
                str(it.get("cmpnyNm") or ""),
            )
            if any(
                c
                and (
                    c
                    == nm
                    or c in nm
                    or nm in c
                )
                for c in [
                    re.sub(
                        r"주식회사|㈜|\(주\)|유한회사|\(유\)|\s+",
                        "",
                        str(x or ""),
                    )
                    for x in candidates
                ]
            ):
                name_only.append(it)
        if len(name_only) == 1:
            best_prod = name_only[0]
        elif name_only:
            best_prod, _ = _factory_pick_best(name_only, [], candidates)

    if not best_prod:
        empty["error"] = "주소가 맞는 공장등록 정보가 없습니다. (동명 오매칭 방지)"
        return empty

    land_row = None
    manage_no = str(best_prod.get("fctryManageNo") or "").strip()
    land_params = {"cmpnyNm": best_prod.get("cmpnyNm") or candidates[0]}
    if manage_no:
        land_params["fctryManageNo"] = manage_no
    land_payload = _factory_http_get(FACTORY_API_LAND_URL, key, land_params)
    land_items, _ = _factory_extract_items(land_payload)
    if not land_items and not manage_no:
        land_payload = _factory_http_get(
            FACTORY_API_LAND_URL,
            key,
            {"cmpnyNm": best_prod.get("cmpnyNm") or candidates[0]},
        )
        land_items, _ = _factory_extract_items(land_payload)
    if land_items:
        if manage_no:
            for it in land_items:
                if str(it.get("fctryManageNo") or "").strip() == manage_no:
                    land_row = it
                    break
        if land_row is None:
            land_row, _ = _factory_pick_best(land_items, loc_tokens, candidates)

    return _factory_row_to_info(best_prod, land_row)


def _dart_pick_corp_by_address(dart, name, loc_tokens, max_check=2):
    """동명 법인 중 주소(adres)가 거래처 주소와 맞는 항목 우선 선택."""
    if _api_should_skip("dart_is_blocked"):
        return None, 0
        
    def _check_timeout(e):
        err_str = str(e).lower()
        if any(x in err_str for x in ("timeout", "timed out", "connection", "max retries")):
            _api_note_fail("dart_is_blocked", threshold=3, cooldown_s=90)
            return True
        return False

    rows = []
    try:
        if hasattr(dart, "company_by_name"):
            rows = _dart_corp_rows(dart.company_by_name(name))
    except Exception as e:
        if _check_timeout(e): return None, 0
        rows = []

    # corp_codes 보조 검색
    if len(rows) < 2 and hasattr(dart, "corp_codes") and dart.corp_codes is not None:
        try:
            cc = dart.corp_codes
            hit = cc[cc["corp_name"].astype(str).str.contains(re.escape(str(name)), na=False)]
            for _, r in hit.head(max_check).iterrows():
                d = r.to_dict()
                if d.get("corp_code") and not any(
                    str(x.get("corp_code")) == str(d.get("corp_code")) for x in rows
                ):
                    rows.append(d)
        except Exception:
            pass

    if _api_should_skip("dart_is_blocked"):
        return None, 0

    if not rows:
        code = None
        try:
            if hasattr(dart, "find_corp_code"):
                code = dart.find_corp_code(name)
        except Exception as e:
            if _check_timeout(e): return None, 0
            code = None
        if code:
            rows = [{"corp_code": str(code), "corp_name": name}]

    best = None
    best_score = -1
    for row in rows[:max_check]:
        if _api_should_skip("dart_is_blocked"):
            break
        code = str(row.get("corp_code") or "").strip()
        ci = row
        if code:
            try:
                fetched = dart.company(code)
                if isinstance(fetched, dict) and str(fetched.get("status", "000")) in ("000", "0", ""):
                    ci = fetched
            except Exception as e:
                if _check_timeout(e): break
        if not isinstance(ci, dict):
            continue
        if str(ci.get("status", "000")) not in ("000", "0", "", "None"):
            if ci.get("status") is not None and str(ci.get("status")) not in ("000", "0", ""):
                continue
        adres = str(ci.get("adres") or ci.get("address") or "")
        score = _score_text_vs_loc_tokens(adres, loc_tokens)
        if not loc_tokens and best is None:
            score = 0
        if score > best_score:
            best_score = score
            best = ci
            
    if loc_tokens and best_score <= 0:
        return None, 0
    return best, best_score


def _fmt_dart_amount(val):
    try:
        n = int(str(val).replace(",", "").replace(" ", ""))
        return f"{n:,} 원"
    except Exception:
        s = str(val).strip()
        return s if s else "정보 없음"


def _pick_fin_account(fin_state, exact_names, contains_names=None):
    if fin_state is None or fin_state.empty or "account_nm" not in fin_state.columns:
        return None
    acc = fin_state["account_nm"].astype(str)
    for nm in exact_names:
        rows = fin_state[acc == nm]
        if not rows.empty:
            return rows.iloc[0]
    for nm in contains_names or []:
        rows = fin_state[acc.str.contains(nm, na=False)]
        if not rows.empty:
            return rows.iloc[0]
    return None


def _prepare_opendart_corp_codes_cache(max_age_days=14):
    """OpenDartReader 일별 corpCode pickle 재다운로드 완화.
    최근 캐시가 있으면 오늘 파일명으로 재사용해 초기화만 빠르게(내용은 동일)."""
    docs = "docs_cache"
    try:
        os.makedirs(docs, exist_ok=True)
    except Exception:
        return
    today = datetime.date.today().strftime("%Y%m%d")
    today_path = os.path.join(docs, f"opendartreader_corp_codes_{today}.pkl")
    try:
        if os.path.exists(today_path) and os.path.getsize(today_path) > 1000:
            return
    except Exception:
        pass
    newest = None
    newest_mtime = 0.0
    for fp in glob.glob(os.path.join(docs, "opendartreader_corp_codes_*.pkl")):
        try:
            mt = os.path.getmtime(fp)
            if mt > newest_mtime and os.path.getsize(fp) > 1000:
                newest_mtime = mt
                newest = fp
        except Exception:
            continue
    if not newest:
        return
    age_days = (time.time() - newest_mtime) / 86400.0
    if age_days <= float(max_age_days):
        try:
            shutil.copy2(newest, today_path)
        except Exception:
            pass


@st.cache_resource(show_spinner="DART 법인목록 준비 중…")
def _make_opendart_reader(dart_api_key: str):
    """성공한 Reader만 캐시. 실패는 예외로 올려 None을 캐시하지 않음."""
    _prepare_opendart_corp_codes_cache(max_age_days=14)
    return OpenDartReader(str(dart_api_key).strip())


def get_opendart_reader(dart_api_key):
    """OpenDartReader 재사용. 1회 실패로 세션을 영구 차단하지 않음."""
    key = str(dart_api_key or "").strip()
    if not key or OpenDartReader is None or _api_should_skip("dart_is_blocked"):
        return None

    import socket
    old_timeout = socket.getdefaulttimeout()
    socket.setdefaulttimeout(20.0)
    last_err = None
    try:
        for try_i in range(2):
            try:
                reader = _make_opendart_reader(key)
                _api_note_ok("dart_is_blocked")
                return reader
            except Exception as e:
                last_err = e
                try:
                    _make_opendart_reader.clear()
                except Exception:
                    pass
                if try_i == 0:
                    time.sleep(0.6)
                    continue
                st.session_state["_opendart_last_error"] = str(e)
                _api_note_fail("dart_is_blocked", threshold=3, cooldown_s=90)
                return None
        return None
    finally:
        socket.setdefaulttimeout(old_timeout)
        if last_err and st.session_state.get("_opendart_last_error") is None:
            st.session_state["_opendart_last_error"] = str(last_err)


def _opendart_rest_json(endpoint: str, params: dict, timeout: float = 12):
    """OpenDART REST. Reader가 실패해도 재무/개요를 직접 가져온다."""
    r = requests.get(
        f"https://opendart.fss.or.kr/api/{endpoint}",
        params=params,
        timeout=timeout,
        headers={"User-Agent": "Mozilla/5.0 (compatible; office-dashboard/1.0)"},
    )
    if r.status_code != 200 or not str(r.text or "").strip():
        raise TimeoutError(f"DART empty HTTP {r.status_code}")
    return r.json()


def _opendart_finstate_rest(api_key: str, corp_code: str, year: int):
    key = str(api_key or "").strip()
    code = str(corp_code or "").strip()
    if not key or not code:
        return None
    for reprt in ("11011", "11012", "11013"):
        try:
            data = _opendart_rest_json(
                "fnlttSinglAcnt.json",
                {
                    "crtfc_key": key,
                    "corp_code": code,
                    "bsns_year": str(year),
                    "reprt_code": reprt,
                },
            )
        except Exception:
            continue
        if str(data.get("status") or "") == "000" and data.get("list"):
            try:
                return pd.DataFrame(data["list"])
            except Exception:
                return None
    return None


def _opendart_company_rest(api_key: str, corp_code: str):
    key = str(api_key or "").strip()
    code = str(corp_code or "").strip()
    if not key or not code:
        return None
    try:
        data = _opendart_rest_json(
            "company.json",
            {"crtfc_key": key, "corp_code": code},
        )
    except Exception:
        return None
    if str(data.get("status") or "") in ("000", "0", ""):
        return data
    return None


@st.cache_data(show_spinner=False, max_entries=100)
def get_company_info_hybrid(company_name, dart_api_key=None, address=None, _cache_v=11):
    """기업정보 조회. DART 1회 실패로 세션을 영구 차단하지 않음."""
    import socket
    
    import re
    clean_name = re.sub(r'\(.*?\)|\[.*?\]|주식회사|수식회사|㈜|\(주\)|주\)', '', str(company_name)).strip()
    if not clean_name:
        clean_name = str(company_name)
    candidates = [clean_name]
    loc_tokens = _loc_tokens_from_address(address)
    loc_hint = " ".join(loc_tokens[:3]).strip()

    info = {
        "ceo": "정보 없음", "industry": "정보 없음", "revenue": "정보 없음", "profit": "정보 없음",
        "clean_name": clean_name, "matched_name": "", "corp_code": "", "source": "정보 없음",
        "dart_error": "", "dart_ready": bool(dart_api_key) and OpenDartReader is not None,
        "lookup_hint": f"{clean_name} {loc_hint}".strip(),
    }
    dart_success = False

    if _api_should_skip("dart_is_blocked"):
        info["dart_error"] = "DART 서버가 잠시 응답이 없습니다. 「다시 조회」를 눌러 주세요."
    elif not dart_api_key:
        info["dart_error"] = "사이드바에 DART API 키가 없습니다."
    elif OpenDartReader is None:
        info["dart_error"] = ""
    else:
        old_timeout = socket.getdefaulttimeout()
        socket.setdefaulttimeout(10.0)
        try:
            dart = get_opendart_reader(dart_api_key)
            if dart is None:
                info["dart_error"] = f"DART 연결 실패: {st.session_state.get('_opendart_last_error')}"
            else:
                corp_code = None
                matched = None
                corp_info = None

                def _is_timeout(e):
                    err_str = str(e).lower()
                    if any(
                        x in err_str
                        for x in ("timeout", "timed out", "connection", "max retries")
                    ):
                        _api_note_fail("dart_is_blocked", threshold=3, cooldown_s=90)
                        return True
                    return False

                # 1. 빠르고 가벼운 로컬 캐시에서 먼저 상호를 뒤져서 확실한 법인코드를 확보!
                for name in candidates:
                    if _api_should_skip("dart_is_blocked"):
                        break
                    try:
                        picked, score = _dart_pick_corp_by_address(dart, name, loc_tokens)
                        if picked and picked.get("corp_code"):
                            corp_info = picked
                            corp_code = str(picked.get("corp_code")).strip()
                            matched = str(picked.get("corp_name") or name)
                            break
                    except Exception as e:
                        if _is_timeout(e): break

                # [핵심 2] DART에 없는 회사면 10번씩 삽질(API 호출)하지 않고 즉시 네이버로 0.1초 만에 탈출!
                if not corp_code:
                    info["dart_error"] = "DART 미등록 기업 (빠른 네이버 조회로 전환)"
                else:
                    if isinstance(corp_info, dict):
                        if corp_info.get("ceo_nm"): info["ceo"] = corp_info["ceo_nm"]
                        if corp_info.get("induty_nm"): info["industry"] = corp_info.get("induty_nm") or "정보 없음"
                        info["matched_name"] = corp_info.get("corp_name") or corp_info.get("stock_name") or matched
                        info["corp_code"] = corp_code

                    if not _api_should_skip("dart_is_blocked"):
                        this_year = datetime.date.today().year
                        fin_state = None
                        fin_year_used = None
                        # 재무제표는 최근 3년만, 헛고생 없이 딱 찾은 법인코드로만 찌르기
                        for yr in [this_year - 1, this_year - 2, this_year - 3]:
                            try:
                                fs = dart.finstate(corp_code, yr)
                                if fs is not None and not getattr(fs, "empty", True):
                                    fin_state = fs
                                    fin_year_used = yr
                                    break
                            except Exception as e:
                                if _is_timeout(e):
                                    break
                        if fin_state is None:
                            for yr in [this_year - 1, this_year - 2, this_year - 3]:
                                fs = _opendart_finstate_rest(dart_api_key, corp_code, yr)
                                if fs is not None and not getattr(fs, "empty", True):
                                    fin_state = fs
                                    fin_year_used = yr
                                    break

                        if fin_state is not None:
                            sales_row = _pick_fin_account(fin_state, exact_names=["매출액", "수익(매출액)", "영업수익"], contains_names=["매출액"])
                            profit_row = _pick_fin_account(fin_state, exact_names=["영업이익", "영업이익(손실)"], contains_names=["영업이익"])
                            if sales_row is not None and "thstrm_amount" in sales_row.index:
                                info["revenue"] = _fmt_dart_amount(sales_row["thstrm_amount"])
                            if profit_row is not None and "thstrm_amount" in profit_row.index:
                                info["profit"] = _fmt_dart_amount(profit_row["thstrm_amount"])
                            
                            if info["revenue"] != "정보 없음" or info["profit"] != "정보 없음":
                                info["source"] = f"금융감독원 DART ({fin_year_used})"
                                dart_success = True
                            else:
                                info["source"] = "금융감독원 DART 기업개요"
                                info["dart_error"] = "재무제표 내 매출액/영업이익을 찾을 수 없습니다."
                        else:
                            info["source"] = "금융감독원 DART 기업개요"
                            info["dart_error"] = "최근 3년 내 구조화된 OpenAPI 재무제표가 없습니다."
                            
        except Exception as e:
            info["dart_error"] = str(e)
        finally:
            socket.setdefaulttimeout(old_timeout)

    # --- 네이버 검색 로직 그대로 유지 ---
    need_naver = (
        not dart_success
        or info["revenue"] == "정보 없음"
        or info["ceo"] == "정보 없음"
        or info["profit"] == "정보 없음"
    )
    
    if need_naver and not st.session_state.get("scraping_is_blocked"):
        naver_hit = False
        dart_matched = bool(info.get("matched_name") or info.get("corp_code"))
        name_limit = 2 if dart_matched else 4
        naver_queries = []
        for name in candidates[:name_limit]:
            if loc_hint:
                naver_queries.append(f"{name} {loc_hint} 기업정보")
            naver_queries.append(f"{name} 기업정보")
        
        ordered_q = []
        _seen_q = set()
        for q in naver_queries:
            if q not in _seen_q:
                _seen_q.add(q)
                ordered_q.append(q)
        
        headers = {
            "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        }
        
        for q in ordered_q:
            if st.session_state.get("scraping_is_blocked"): break
            try:
                url = "https://search.naver.com/search.naver?query=" + urllib.parse.quote(q)
                response = requests.get(url, headers=headers, timeout=1.5)
                if response.status_code != 200: continue
                soup = BeautifulSoup(response.text, "html.parser")
                texts = list(soup.stripped_strings)
                head_blob = " ".join(texts[:100])
                if loc_tokens and loc_hint and loc_hint.split()[0] in q:
                    if not any(t in head_blob for t in loc_tokens[:3]): continue
                for i, text in enumerate(texts):
                    if text in ["대표자", "대표자명"] and info["ceo"] == "정보 없음" and i + 1 < len(texts):
                        info["ceo"] = texts[i + 1]
                        naver_hit = True
                    elif text in ["업종", "산업(업종)"] and info["industry"] == "정보 없음" and i + 1 < len(texts):
                        info["industry"] = texts[i + 1]
                        naver_hit = True
                    elif text in ["매출액"] and info["revenue"] == "정보 없음" and i + 1 < len(texts):
                        info["revenue"] = texts[i + 1]
                        naver_hit = True
                    elif text in ["영업이익"] and info["profit"] == "정보 없음" and i + 1 < len(texts):
                        info["profit"] = texts[i + 1]
                        naver_hit = True
                
                if info["ceo"] != "정보 없음" and info["revenue"] != "정보 없음" and info["profit"] != "정보 없음":
                    naver_hit = True
                    
                if naver_hit:
                    if not dart_success:
                        info["source"] = "네이버 기업정보 요약" + (f" ({loc_hint})" if loc_hint else "")
                    elif info["revenue"] != "정보 없음" and "DART" not in str(info["source"]):
                        info["source"] = f"{info['source']} + 네이버"
                    break
            except Exception as e:
                if "timeout" in str(e).lower() or "connection" in str(e).lower():
                    st.session_state.scraping_is_blocked = True
                    break

    if not dart_success or info["industry"] == "정보 없음":
        try:
            job = enrich_company_from_job_portals(company_name, address=address, _cache_v=4)
            if job.get("industry") and info["industry"] == "정보 없음":
                info["industry"] = job["industry"]
            if job.get("source") and not dart_success:
                src = str(info.get("source") or "")
                if src in ("", "정보 없음"):
                    info["source"] = job["source"]
                elif job["source"] not in src:
                    info["source"] = f"{src} + {job['source']}"
            info["job_links"] = job.get("links") or {}
        except Exception:
            pass

    return info



@st.cache_data(show_spinner=False, max_entries=50)
def list_dart_audit_reports(corp_key, dart_api_key, years_back=4, _cache_v=1):
    """DART 외부감사(감사보고서) 목록 → [{name, date, rcept_no, url}, ...]"""
    if not corp_key or not dart_api_key or OpenDartReader is None:
        return []
    try:
        dart = get_opendart_reader(dart_api_key)
        if dart is None:
            return []
        end = datetime.date.today()
        start = datetime.date(end.year - int(years_back), 1, 1)
        # F = 외부감사관련
        used_kind_f = True
        df = dart.list(
            str(corp_key),
            start=start.strftime("%Y-%m-%d"),
            end=end.strftime("%Y-%m-%d"),
            kind="F",
            final=True,
        )
        if df is None or getattr(df, "empty", True):
            used_kind_f = False
            df = dart.list(
                str(corp_key),
                start=start.strftime("%Y-%m-%d"),
                end=end.strftime("%Y-%m-%d"),
                final=True,
            )
        if df is None or getattr(df, "empty", True):
            return []
        out = []
        for _, row in df.iterrows():
            nm = str(row.get("report_nm") or "")
            if not used_kind_f and "감사" not in nm:
                continue
            rcp = str(row.get("rcept_no") or row.get("rcp_no") or "").strip()
            if not rcp:
                continue
            out.append(
                {
                    "name": nm or "감사보고서",
                    "date": str(row.get("rcept_dt") or ""),
                    "rcept_no": rcp,
                    "url": f"https://dart.fss.or.kr/dsaf001/main.do?rcpNo={rcp}",
                }
            )
        out.sort(key=lambda x: x.get("date") or "", reverse=True)
        return out[:15]
    except Exception:
        return []


def _dart_fetch_url_html(url, timeout=10):
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        )
    }
    try:
        for u in (url, str(url).replace("http://", "https://")):
            r = requests.get(u, headers=headers, timeout=timeout)
            if r.status_code == 200 and len(r.text) > 200:
                return r.text
    except Exception:
        return ""
    return ""


def _parse_audit_note_company_overview(html_doc):
    """주석 '1. 회사의 개요' ~ 주요 주주 지분율까지만 구조화 추출."""
    out = {
        "overview_intro": "",
        "hq": "",
        "business": "",
        "ceo_note": "",
        "shareholders": [],
        "overview_ok": False,
    }
    if not html_doc:
        return out
    soup = BeautifulSoup(str(html_doc), "html.parser")
    text = soup.get_text("\n", strip=True)
    m = re.search(
        r"(?:^|\n)\s*(?:1\.\s*)?회사의\s*개요\s*\n([\s\S]+?)"
        r"(?=\n\s*2\.\s*중요한\s*회계|\n\s*2\.\s*회계|\n\s*2\.\s)",
        text,
    )
    if not m:
        m = re.search(r"회사의\s*개요\s*\n([\s\S]{80,1200})", text)
    if not m:
        return out
    block = m.group(1).strip()
    # 지분율 표 이후 회계방침이 섞이면 자름
    block = re.split(r"\n\s*2\.\s*", block, maxsplit=1)[0].strip()
    intro = re.split(r"\n\s*\(1\)", block, maxsplit=1)[0].strip()
    out["overview_intro"] = re.sub(r"\s+", " ", intro)[:400]
    for pat, key in (
        (r"\(1\)\s*본사\s*및\s*공장\s*소재지\s*[:：]\s*(.+)", "hq"),
        (r"\(2\)\s*주요\s*사업\s*내용\s*[:：]\s*(.+)", "business"),
        (r"\(3\)\s*대표이사\s*[:：]\s*(.+)", "ceo_note"),
    ):
        mm = re.search(pat, block)
        if mm:
            out[key] = re.sub(r"\s+", " ", mm.group(1)).strip()[:200]

    # HTML 표 우선
    for table in soup.find_all("table"):
        tplain = table.get_text(" ", strip=True)
        if "지분율" not in tplain and "주주" not in tplain:
            continue
        rows = []
        for tr in table.find_all("tr"):
            cells = [c.get_text(" ", strip=True) for c in tr.find_all(["td", "th"])]
            cells = [c for c in cells if c]
            if cells:
                rows.append(cells)
        data_rows = [r for r in rows if len(r) >= 5 and not re.search(r"주주명|소유주식", r[0])]
        for r in data_rows:
            name = r[0]
            if name in ("합계", "계"):
                continue
            out["shareholders"].append(
                {
                    "주주명": name,
                    "당기주식수": r[1] if len(r) > 1 else "",
                    "당기지분율": (r[2] + "%") if len(r) > 2 and r[2] and "%" not in r[2] else (r[2] if len(r) > 2 else ""),
                    "전기주식수": r[3] if len(r) > 3 else "",
                    "전기지분율": (r[4] + "%") if len(r) > 4 and r[4] and "%" not in r[4] else (r[4] if len(r) > 4 else ""),
                }
            )
        if out["shareholders"]:
            break

    # 텍스트 fallback (표 파싱 실패 시)
    if not out["shareholders"]:
        for sm in re.finditer(
            r"([가-힣A-Za-z0-9·\s]{2,40})\n([\d,]+)\n([\d.]+)\n([\d,]+)\n([\d.]+)",
            block,
        ):
            name = sm.group(1).strip()
            if name in ("합계", "계", "주주명") or "소유" in name:
                continue
            out["shareholders"].append(
                {
                    "주주명": name,
                    "당기주식수": sm.group(2),
                    "당기지분율": sm.group(3) + "%",
                    "전기주식수": sm.group(4),
                    "전기지분율": sm.group(5) + "%",
                }
            )

    out["overview_ok"] = bool(
        out["hq"] or out["business"] or out["ceo_note"] or out["shareholders"]
    )
    return out


def _extract_going_concern_issue(text):
    """독립된 감사인 보고서에서 '계속기업 관련 중요한 불확실성' 중점 이슈만 축약."""
    if not text:
        return "", False
    text_n = re.sub(r"[ \t]+", " ", text)
    m = re.search(
        r"계속기업\s*관련\s*중요한\s*불확실성\s*(.+?)"
        r"(?=재무제표에\s*대한\s*경영진|지배기구는\s*회사|"
        r"재무제표감사에\s*대한\s*감사인|이사의\s*책임|"
        r"감사인의\s*책임|핵심\s*감사|강조\s*사항|\Z)",
        text_n,
        flags=re.S,
    )
    if not m:
        m = re.search(
            r"(계속기업으로서의\s*존속능력에\s*유의적\s*의문을\s*제기.{20,500})",
            text_n,
        )
        if not m:
            return "", False
        block = m.group(1)
    else:
        block = m.group(1)
    block = re.sub(r"\s+", " ", block).strip()
    # 의견 비변형 문구는 이슈 뒤에 짧게 남김
    flag = True
    # 핵심 문장만: 유동성·존속·주석 언급 위주
    sents = re.split(r"(?<=다\.)\s+", block)
    keep = []
    for s in sents:
        s = s.strip()
        if not s:
            continue
        if re.search(
            r"유동부채|유동자산|존속|불확실|주석\s*\d+|자금|차입|손실|자본잠식|의문",
            s,
        ):
            keep.append(s)
        elif re.search(r"의견은\s*이\s*사항으로부터\s*영향을\s*받지", s):
            keep.append(s)
    issue = " ".join(keep) if keep else block
    if len(issue) > 480:
        issue = issue[:479] + "…"
    return issue, flag


@st.cache_data(show_spinner=False, max_entries=30)
def parse_dart_audit_report_summary(rcept_no, dart_api_key, _cache_v=5):
    """감사보고서에서 (1) 독립된 감사인 의견·계속기업 이슈
    (2) 주석 '회사의 개요'~지분율을 함께 추출한다."""
    empty = {
        "opinion": "확인 불가",
        "opinion_note": "본문에서 감사의견을 찾지 못했습니다.",
        "opinion_summary": "",
        "kam": "확인 불가",
        "going_concern": "확인 불가",
        "going_concern_issue": "",
        "going_concern_flag": False,
        "emphasis": "확인 불가",
        "revenue": "",
        "profit": "",
        "chapter": "",
        "overview_intro": "",
        "hq": "",
        "business": "",
        "ceo_note": "",
        "shareholders": [],
        "overview_ok": False,
    }
    if not rcept_no or not dart_api_key or OpenDartReader is None:
        return empty

    def _html_to_text(html_doc):
        return BeautifulSoup(str(html_doc), "html.parser").get_text("\n", strip=True)

    def _fetch_url(url):
        return _dart_fetch_url_html(url, timeout=10)

    try:
        dart = get_opendart_reader(dart_api_key)
        if dart is None:
            return empty
        chapter_title = ""
        text = ""

        # 1) 하위문서 중 '독립된 감사인…' / '감사의견' 챕터 우선
        try:
            subs = dart.sub_docs(str(rcept_no), match="독립된 감사인의 감사보고서")
            if subs is not None and not getattr(subs, "empty", True):
                # 제목 우선순위
                prefer = [
                    "독립된 감사인의 감사보고서",
                    "감사인의 보고서",
                    "감사보고서",
                ]
                chosen = None
                for pref in prefer:
                    hit = subs[subs["title"].astype(str).str.contains(pref, na=False)]
                    if not hit.empty:
                        chosen = hit.iloc[0]
                        break
                if chosen is None:
                    chosen = subs.iloc[0]
                chapter_title = str(chosen.get("title") or "")
                html_body = _fetch_url(str(chosen.get("url") or ""))
                if html_body:
                    text = _html_to_text(html_body)
        except Exception:
            pass

        # 2) 실패 시 전체 document
        if len(text) < 80:
            doc = dart.document(str(rcept_no))
            if doc:
                text = _html_to_text(doc)
                chapter_title = chapter_title or "감사보고서(전체)"

        if len(text) < 40:
            return empty

        text_one = re.sub(r"[ \t]+", " ", text)
        result = dict(empty)
        result["chapter"] = chapter_title or "독립된 감사인의 감사보고서"

        # —— 감사의견 문단 축약 (섹션 제목 이후)
        opinion_block = ""
        m_op_sec = re.search(
            r"(?:^|\n)\s*감사\s*의견\s*\n(.+?)(?=\n\s*감사의견\s*근거|\n\s*감사의견근거|"
            r"\n\s*핵심\s*감사|\n\s*계속기업|\n\s*강조\s*사항|\n\s*재무제표에\s*대한|"
            r"\n\s*이사의\s*책임|\n\s*감사인의\s*책임|\Z)",
            text,
            flags=re.S,
        )
        if m_op_sec:
            opinion_block = re.sub(r"\s+", " ", m_op_sec.group(1)).strip()
        else:
            # 챕터 전체에서 의견 문장만 추출
            m2 = re.search(
                r"(우리의\s*의견으로는.{20,500}?입니다\.)",
                text_one,
            )
            if m2:
                opinion_block = m2.group(1).strip()

        if opinion_block:
            # 너무 길면 앞 280자
            result["opinion_summary"] = (
                opinion_block[:279] + "…" if len(opinion_block) > 280 else opinion_block
            )

        # —— 의견 유형 판별 (문구·관용표현)
        # 주의: '적정의견' 단어가 없어도 "공정하게 표시하고 있습니다" = 대개 적정
        if re.search(r"의견\s*거절|거절\s*의견|의견을\s*거절", text_one):
            result["opinion"] = "의견거절"
            result["opinion_note"] = "자료 부족 등으로 판단을 내릴 수 없음 (위험 높음)"
        elif re.search(r"부적정\s*의견|부적정의견|부적정\s*의견을\s*표명", text_one):
            result["opinion"] = "부적정의견"
            result["opinion_note"] = "재무제표가 왜곡되었을 가능성 (매우 위험)"
        elif re.search(r"한정\s*의견|한정의견|한정\s*의견을\s*표명", text_one):
            result["opinion"] = "한정의견"
            result["opinion_note"] = "일부에만 이슈 — 주의 필요"
        elif re.search(
            r"적정\s*의견|적정의견|의견[:：]\s*적정|"
            r"우리의\s*의견으로는.{0,120}공정하게\s*표시|"
            r"중요성의\s*관점에서\s*공정하게\s*표시하고\s*있습니다",
            text_one,
        ):
            result["opinion"] = "적정의견"
            result["opinion_note"] = "기준에 맞게 작성됨 (가장 양호)"
        elif opinion_block:
            result["opinion"] = "의견 문단 확인"
            result["opinion_note"] = "유형 키워드는 약하나 감사의견 문단은 존재합니다."

        def _snip_after(patterns, max_chars=320):
            for p in patterns:
                m = re.search(p, text_one, flags=re.IGNORECASE)
                if not m:
                    continue
                snip = text_one[m.end() : m.end() + max_chars].strip()
                snip = re.sub(r"\s+", " ", snip)
                snip = re.split(
                    r"(?=핵심감사|강조사항|계속기업|재무제표|주석|독립된|감사인|이사의\s*책임|감사의견\s*근거)",
                    snip,
                    maxsplit=1,
                )[0].strip()
                if len(snip) > 20:
                    return (snip[: max_chars - 1] + "…") if len(snip) > max_chars else snip
            return ""

        kam = _snip_after(
            [
                r"핵심\s*감사\s*사항\s*[:：]?",
                r"Key\s*Audit\s*Matters?\s*[:：]?",
                r"핵심감사사항",
            ]
        )
        result["kam"] = kam or (
            "본문에 ‘핵심감사사항’ 문구가 없거나 추출되지 않았습니다."
            if not re.search(r"핵심\s*감사", text_one)
            else "핵심감사사항 제목은 있으나 상세 문단 추출에 실패했습니다."
        )

        gc_issue, gc_flag = _extract_going_concern_issue(text)
        result["going_concern_flag"] = bool(gc_flag)
        result["going_concern_issue"] = gc_issue
        if gc_flag and gc_issue:
            result["going_concern"] = "⚠️ 계속기업 관련 중요한 불확실성 언급"
        else:
            result["going_concern"] = "계속기업 불확실성 관련 문구를 찾지 못함"

        emp = _snip_after([r"강조\s*사항\s*[:：]?", r"강조사항"])
        if emp:
            result["emphasis"] = emp
        elif re.search(r"강조\s*사항", text_one):
            result["emphasis"] = "강조사항 제목은 있으나 상세 문단 추출에 실패했습니다."
        else:
            result["emphasis"] = "강조사항 문구를 찾지 못함"

        # 손익계산서 하위문서에서 매출/영업이익 보강
        try:
            subs_pl = dart.sub_docs(str(rcept_no), match="손익계산서")
            if subs_pl is not None and not getattr(subs_pl, "empty", True):
                hit = subs_pl[subs_pl["title"].astype(str).str.contains("손익", na=False)]
                row = hit.iloc[0] if not hit.empty else subs_pl.iloc[0]
                pl_html = _fetch_url(str(row.get("url") or ""))
                pl_text = _html_to_text(pl_html) if pl_html else ""
                pl_one = re.sub(r"\s+", " ", pl_text)
                for label, key in (("매출액", "revenue"), ("영업이익", "profit")):
                    if result.get(key):
                        continue
                    m = re.search(
                        rf"{label}\s*[:：]?\s*\(?\s*([-]?[\d,]+)\s*\)?",
                        pl_one,
                    )
                    if m:
                        raw = m.group(1).replace(",", "")
                        try:
                            result[key] = f"{int(raw):,} 원"
                        except Exception:
                            result[key] = m.group(1)
        except Exception:
            pass

        if not result.get("revenue") or not result.get("profit"):
            for label, key in (("매출액", "revenue"), ("영업이익", "profit")):
                if result.get(key):
                    continue
                m = re.search(
                    rf"{label}\s*[:：]?\s*\(?\s*([-]?[\d,]+)\s*\)?",
                    text_one,
                )
                if m:
                    raw = m.group(1).replace(",", "")
                    try:
                        result[key] = f"{int(raw):,} 원"
                    except Exception:
                        result[key] = m.group(1)

        # 주석: 1. 회사의 개요 ~ 지분율
        try:
            note_html = ""
            subs_note = dart.sub_docs(str(rcept_no), match="주석")
            if subs_note is not None and not getattr(subs_note, "empty", True):
                hit_n = subs_note[
                    subs_note["title"].astype(str).str.contains("주석", na=False)
                ]
                nrow = hit_n.iloc[0] if not hit_n.empty else subs_note.iloc[0]
                note_html = _fetch_url(str(nrow.get("url") or ""))
            if note_html:
                ov = _parse_audit_note_company_overview(note_html)
                result.update(ov)
        except Exception:
            pass

        return result
    except Exception as e:
        empty["opinion_note"] = f"본문 파싱 오류: {e}"
        return empty


# 하위 호환 별칭
def try_parse_dart_audit_finance(rcept_no, dart_api_key, _cache_v=1):
    s = parse_dart_audit_report_summary(rcept_no, dart_api_key)
    return {k: s[k] for k in ("revenue", "profit") if s.get(k)}


def _job_portal_query(company_name, address=None):
    """상호 + 주소(시/군/구·읍면동)로 채용포털 검색어 구성."""
    name = str(company_name or "").strip()
    name = re.sub(r"\(.*?\)|\[.*?\]", "", name).strip()
    name = re.sub(r"주식회사|㈜|\(주\)", "", name).strip() or str(company_name or "").strip()
    tokens = _loc_tokens_from_address(address)
    # 시/군/구 + 읍/면 정도만 (너무 길면 검색 노이즈)
    loc_parts = []
    for t in tokens:
        if t.endswith(("시", "군", "구")) and t not in loc_parts:
            loc_parts.append(t)
        elif t.endswith(("읍", "면")) and len(loc_parts) < 2 and t not in loc_parts:
            loc_parts.append(t)
    loc = " ".join(loc_parts[:2])
    q = f"{name} {loc}".strip() if loc else name
    return name, loc, q


def build_job_portal_links(company_name, address=None):
    """사람인·워크넷(고용24)·잡코리아 검색 링크. (상호+주소 병합)"""
    name, loc, q = _job_portal_query(company_name, address)
    qe = urllib.parse.quote(q)
    ne = urllib.parse.quote(name)
    return {
        "query": q,
        "name": name,
        "loc": loc,
        "saramin": f"https://www.saramin.co.kr/zf_user/search?searchType=search&searchword={qe}",
        "saramin_company": (
            f"https://www.saramin.co.kr/zf_user/search/company?searchword={qe}"
        ),
        "worknet": (
            f"https://www.work.go.kr/consltJobCarpa/srch/jobInfoSrch/srchWantedInfo.do"
            f"?searchKeyword={qe}"
        ),
        "work24": f"https://www.work24.go.kr/cm/c/c0100/c0101/companySearch.do?keyword={qe}",
        "jobkorea": f"https://www.jobkorea.co.kr/Search/?stext={qe}",
        "naver_map": f"https://map.naver.com/p/search/{urllib.parse.quote(q)}",
    }


@st.cache_data(show_spinner=False, max_entries=40)
def enrich_company_from_job_portals(company_name, address=None, _cache_v=4):
    """사람인/네이버 기업개요 스크래핑 (해외망 무한로딩 방지 1.5초 컷 패치)"""
    links = build_job_portal_links(company_name, address)
    out = {
        "links": links, "snippets": [], "industry": "", "size": "", 
        "summary": "", "source": "", "note": ""
    }
    
    # [핵심 패치 2] 한 번 차단된 걸 감지하면 사람인도 미련 없이 패스
    if st.session_state.get("scraping_is_blocked"):
        out["note"] = "해외망 차단으로 사람인/네이버 스크래핑 생략"
        return out

    headers = {
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Accept-Language": "ko-KR,ko;q=0.9",
    }
    loc_tokens = _loc_tokens_from_address(address)
    saramin_urls = [links["saramin_company"]]
    if links.get("loc"):
        ne = urllib.parse.quote(links.get("name") or company_name)
        saramin_urls.append(f"https://www.saramin.co.kr/zf_user/search/company?searchword={ne}")
    
    try:
        for s_url in saramin_urls:
            if st.session_state.get("scraping_is_blocked"): break
            try:
                r = requests.get(s_url, headers=headers, timeout=1.5) # 1.5초 컷!
                if r.status_code != 200 or len(r.text) <= 500: continue
                soup = BeautifulSoup(r.text, "html.parser")
                texts = [t.strip() for t in soup.stripped_strings if t and len(t.strip()) > 1]
                head_blob = " ".join(texts[:120])
                if loc_tokens and links.get("loc") and links["loc"].split()[0] in urllib.parse.unquote(s_url.split("searchword=")[-1]):
                    if not any(t in head_blob for t in loc_tokens[:3]): continue
                for i, t in enumerate(texts):
                    if t in ("업종", "산업") and i + 1 < len(texts) and not out["industry"]:
                        cand = texts[i + 1]
                        if cand not in ("업종", "산업", "기업형태") and len(cand) < 40: out["industry"] = cand
                    if t in ("사원수", "직원수", "기업규모") and i + 1 < len(texts) and not out["size"]:
                        cand = texts[i + 1]
                        if len(cand) < 30: out["size"] = cand
                name_key = links.get("name") or ""
                for t in texts:
                    if name_key and name_key in t and 20 < len(t) < 180:
                        out["snippets"].append(t)
                        break
                if out["industry"] or out["size"] or out["snippets"]:
                    out["source"] = "사람인 기업검색(자동추출)"
                    out["summary"] = " · ".join(x for x in [out.get("industry"), out.get("size")] if x)
                    break
            except Exception as e:
                if "timeout" in str(e).lower() or "connection" in str(e).lower():
                    st.session_state.scraping_is_blocked = True
                    break
    except Exception as e:
        out["note"] = f"사람인 추출 실패: {e}"

    if not out["summary"] and not st.session_state.get("scraping_is_blocked"):
        try:
            q = links["query"] + " 기업"
            url = f"https://search.naver.com/search.naver?query={urllib.parse.quote(q)}"
            r = requests.get(url, headers=headers, timeout=1.5)
            if r.status_code == 200:
                soup = BeautifulSoup(r.text, "html.parser")
                texts = list(soup.stripped_strings)
                for i, t in enumerate(texts):
                    if t in ("업종", "산업(업종)") and i + 1 < len(texts) and not out["industry"]:
                        out["industry"] = texts[i + 1]
                    if t in ("사원수", "직원수") and i + 1 < len(texts) and not out["size"]:
                        out["size"] = texts[i + 1]
                if out["industry"] or out["size"]:
                    out["source"] = (out["source"] + " + " if out["source"] else "") + "네이버요약"
                    out["summary"] = " · ".join(x for x in [out.get("industry"), out.get("size")] if x)
        except Exception as e:
            if "timeout" in str(e).lower() or "connection" in str(e).lower():
                st.session_state.scraping_is_blocked = True

    if not out["source"]: out["note"] = out.get("note") or "검색 링크로만 제공합니다."
    return out

# ==========================================
# ★ 카카오 지오코딩 API ★
# ==========================================
@st.cache_data(show_spinner=False, max_entries=5000)
def get_lat_lon_kakao(company_name, address, rest_api_key):
    headers = {"Authorization": f"KakaoAK {rest_api_key}"}
    
    clean_addr = ""
    if address and address != "등록된 주소 정보가 없습니다.":
        clean_addr = re.sub(r'\(.*?\)|\[.*?\]', '', str(address))
        clean_addr = clean_addr.split(',')[0].strip()
        
    temp_name = re.sub(r'\(주\)|\(유\)|\(합\)|주식회사|㈜', '', str(company_name))
    match = re.search(r'\((.*?)\)', temp_name)
    
    clean_name = ""
    if match:
        clean_name = match.group(1).strip()
    else:
        clean_name = re.sub(r'^[zZ]', '', temp_name).strip()
    if clean_addr:
        try:
            res = requests.get("https://dapi.kakao.com/v2/local/search/address.json", headers=headers, params={"query": clean_addr}, timeout=3)
            if res.status_code == 200 and res.json().get('documents'):
                return float(res.json()['documents'][0]['y']), float(res.json()['documents'][0]['x'])
        except: pass
        
        try:
            res = requests.get("https://dapi.kakao.com/v2/local/search/keyword.json", headers=headers, params={"query": clean_addr}, timeout=3)
            if res.status_code == 200 and res.json().get('documents'):
                return float(res.json()['documents'][0]['y']), float(res.json()['documents'][0]['x'])
        except: pass
        
    if clean_name:
        try:
            res = requests.get("https://dapi.kakao.com/v2/local/search/keyword.json", headers=headers, params={"query": clean_name}, timeout=3)
            if res.status_code == 200 and res.json().get('documents'):
                return float(res.json()['documents'][0]['y']), float(res.json()['documents'][0]['x'])
        except: pass
        
    if company_name:
        try:
            res = requests.get("https://dapi.kakao.com/v2/local/search/keyword.json", headers=headers, params={"query": str(company_name)}, timeout=3)
            if res.status_code == 200 and res.json().get('documents'):
                return float(res.json()['documents'][0]['y']), float(res.json()['documents'][0]['x'])
        except: pass
    return None, None


# Tab6 전용: 프로세스 재시작 후에도 좌표 API를 다시 치지 않도록 디스크에 저장
KAKAO_GEOCODE_CACHE_PATH = os.path.join(CACHE_DIR, "kakao_geocode_cache.json")


def _kakao_geocode_disk_key(company_name, address):
    return f"{str(company_name).strip()}||{str(address or '').strip()}"


def _load_kakao_geocode_disk():
    path = KAKAO_GEOCODE_CACHE_PATH
    if not os.path.exists(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_kakao_geocode_disk(cache_dict):
    try:
        os.makedirs(CACHE_DIR, exist_ok=True)
        with open(KAKAO_GEOCODE_CACHE_PATH, "w", encoding="utf-8") as f:
            json.dump(cache_dict, f, ensure_ascii=False)
    except Exception:
        pass


def get_lat_lon_kakao_disk(company_name, address, rest_api_key, disk_cache, dirty_flag):
    """디스크 캐시 우선 → 없으면 Kakao API(@st.cache_data) 호출."""
    key = _kakao_geocode_disk_key(company_name, address)
    if key in disk_cache:
        hit = disk_cache[key]
        if not hit or hit.get("lat") is None or hit.get("lon") is None:
            return None, None
        try:
            return float(hit["lat"]), float(hit["lon"])
        except Exception:
            return None, None
    lat, lon = get_lat_lon_kakao(company_name, address, rest_api_key)
    disk_cache[key] = {"lat": lat, "lon": lon}
    dirty_flag[0] = True
    return lat, lon


def _tab6_clients_in_box(rows, south, west, north, east):
    """지도 네모(남·서·북·동) 안의 업체. 담당자·거래처·주소."""
    try:
        s, w, n, e = float(south), float(west), float(north), float(east)
    except (TypeError, ValueError):
        return []
    if s > n:
        s, n = n, s
    if w > e:
        w, e = e, w
    out = []
    for r in rows or []:
        if not isinstance(r, dict):
            continue
        try:
            lat = float(r.get("lat"))
            lon = float(r.get("lon"))
        except (TypeError, ValueError):
            continue
        if s <= lat <= n and w <= lon <= e:
            out.append(
                {
                    "담당자": str(r.get("staff") or r.get("담당자") or ""),
                    "거래처": str(r.get("name") or r.get("거래처") or ""),
                    "주소": str(r.get("addr") or r.get("주소") or ""),
                }
            )
    out.sort(key=lambda x: (x["담당자"], x["거래처"]))
    return out


def _tab6_toggle_box_mode() -> None:
    st.session_state["tab6_box_mode"] = not bool(st.session_state.get("tab6_box_mode"))
    st.session_state["show_map"] = True


def _tab6_box_select_html(center_lat, center_lon, zoom, tiles_js, pts):
    """드래그 선택 지도. iframe Leaflet + 마우스/펜슬/손가락 네모."""
    pts_json = json.dumps(pts, ensure_ascii=False)
    return f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no"/>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css"/>
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<style>
  html, body {{
    margin:0; padding:0; background:#fff;
    font-family:system-ui,-apple-system,sans-serif;
    touch-action: none; overscroll-behavior: none;
    -webkit-user-select: none; user-select: none;
  }}
  img, .leaflet-container img, .leaflet-tile, .leaflet-tile-container img, .leaflet-layer img {{
    max-width: none !important; max-height: none !important;
  }}
  #map {{
    width:100%; height:600px; cursor:crosshair;
    touch-action: none; -ms-touch-action: none;
    -webkit-user-select: none; user-select: none;
    -webkit-touch-callout: none;
  }}
  #t6-list {{ padding:12px 14px 16px; -webkit-overflow-scrolling: touch; }}
  #t6-list h3 {{ margin:0 0 8px; font-size:16px; font-weight:600; color:#1E3A8A; }}
  #t6-list table {{ width:100%; border-collapse:collapse; font-size:13px; }}
  #t6-list th, #t6-list td {{
    border-bottom:1px solid #e8eaed; padding:6px 8px; text-align:left; vertical-align:top;
  }}
  #t6-list th {{ color:#5f6368; font-weight:600; }}
  .t6-empty {{ color:#80868b; font-size:13px; }}
  .t6-nav {{
    display:flex; align-items:flex-start; gap:6px;
    margin-left:10px; margin-top:10px;
    pointer-events:auto;
  }}
  .t6-zoom, .t6-pad {{
    background:#fff; border:1px solid #c6c6c6; border-radius:6px;
    box-shadow:0 1px 5px rgba(0,0,0,.25); overflow:hidden;
  }}
  .t6-zoom {{ display:flex; flex-direction:column; }}
  .t6-pad {{ display:flex; flex-direction:column; align-items:center; padding:2px; }}
  .t6-pad-mid {{ display:flex; }}
  .t6-btn {{
    width:32px; height:32px; line-height:32px; padding:0; margin:0;
    border:0; background:#fff; color:#333; font-size:16px; font-weight:700;
    text-align:center; cursor:pointer; touch-action:manipulation;
    -webkit-user-select:none; user-select:none;
  }}
  .t6-zoom .t6-btn + .t6-btn {{ border-top:1px solid #ccc; }}
  .t6-btn:hover, .t6-btn:active {{ background:#f4f4f4; }}
  @media (hover: none) and (pointer: coarse) {{
    .t6-btn {{ width:40px; height:40px; line-height:40px; font-size:18px; }}
  }}
</style></head>
<body>
<div id="map"></div>
<div id="t6-list"><div class="t6-empty">마우스·애플펜슬·손가락으로 네모를 그리면 담당자·거래처·주소가 여기에 나옵니다.</div></div>
<script>
(function() {{
  var map = L.map("map", {{
    zoomControl: false, boxZoom: false, dragging: false,
    tap: false, touchZoom: false, doubleClickZoom: false,
    scrollWheelZoom: true, keyboard: false
  }}).setView(
    [{float(center_lat)}, {float(center_lon)}], {int(zoom)}
  );
  {tiles_js}
  var Nav = L.Control.extend({{
    options: {{ position: "topleft" }},
    onAdd: function() {{
      var box = L.DomUtil.create("div", "t6-nav");
      box.innerHTML =
        '<div class="t6-zoom">'
        + '<button type="button" class="t6-btn" data-act="zi" title="확대">+</button>'
        + '<button type="button" class="t6-btn" data-act="zo" title="축소">−</button>'
        + '</div>'
        + '<div class="t6-pad">'
        + '<button type="button" class="t6-btn" data-act="n" title="위">↑</button>'
        + '<div class="t6-pad-mid">'
        + '<button type="button" class="t6-btn" data-act="w" title="왼쪽">←</button>'
        + '<button type="button" class="t6-btn" data-act="e" title="오른쪽">→</button>'
        + '</div>'
        + '<button type="button" class="t6-btn" data-act="s" title="아래">↓</button>'
        + '</div>';
      L.DomEvent.disableClickPropagation(box);
      L.DomEvent.disableScrollPropagation(box);
      function run(act) {{
        if (act === "zi") {{ map.zoomIn(); return; }}
        if (act === "zo") {{ map.zoomOut(); return; }}
        var size = map.getSize();
        var stepX = Math.max(80, size.x * 0.35);
        var stepY = Math.max(80, size.y * 0.35);
        if (act === "n") map.panBy([0, -stepY]);
        else if (act === "s") map.panBy([0, stepY]);
        else if (act === "w") map.panBy([-stepX, 0]);
        else if (act === "e") map.panBy([stepX, 0]);
      }}
      var lastAct = 0;
      function go(ev) {{
        var btn = ev.target && ev.target.closest ? ev.target.closest("[data-act]") : null;
        if (!btn) return;
        ev.preventDefault();
        ev.stopPropagation();
        var now = Date.now();
        if (now - lastAct < 220) return;
        lastAct = now;
        run(btn.getAttribute("data-act"));
      }}
      box.addEventListener("pointerdown", function(ev) {{ ev.preventDefault(); ev.stopPropagation(); }});
      box.addEventListener("pointerup", go);
      box.addEventListener("touchend", go);
      box.addEventListener("click", go);
      return box;
    }}
  }});
  map.addControl(new Nav());
  var pts = {pts_json};
  var markers = [];
  pts.forEach(function(p) {{
    var m = L.circleMarker([p.lat, p.lon], {{
      radius: 8, color: "#ffffff", weight: 1.5, fillColor: p.color, fillOpacity: 0.95
    }});
    m.bindPopup("<b>" + (p.name||"") + "</b><br/>담당자: " + (p.staff||"") + "<br/>" + (p.addr||""));
    m.addTo(map);
    markers.push(m);
  }});
  var start = null, rect = null, drawing = false, activeId = null, usedPointer = false;
  function esc(s) {{
    return String(s||"").replace(/[&<>"']/g, function(c) {{
      return {{"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}}[c];
    }});
  }}
  function renderRows(rows) {{
    var el = document.getElementById("t6-list");
    if (!rows.length) {{
      el.innerHTML = "<div class='t6-empty'>선택한 네모 안에 업체가 없습니다.</div>";
      return;
    }}
    var html = "<h3>영역 안 업체 " + rows.length + "곳</h3><table><thead><tr>"
      + "<th>담당자</th><th>거래처</th><th>주소</th></tr></thead><tbody>";
    rows.forEach(function(r) {{
      html += "<tr><td>" + esc(r.staff) + "</td><td>" + esc(r.name) + "</td><td>" + esc(r.addr) + "</td></tr>";
    }});
    html += "</tbody></table>";
    el.innerHTML = html;
  }}
  function finish(ll) {{
    if (!start || !ll) {{ start = null; return; }}
    var b = L.latLngBounds(start, ll);
    start = null;
    if (Math.abs(b.getNorth()-b.getSouth()) < 1e-7 && Math.abs(b.getEast()-b.getWest()) < 1e-7) return;
    var south=b.getSouth(), west=b.getWest(), north=b.getNorth(), east=b.getEast();
    var rows = [];
    pts.forEach(function(p, i) {{
      var on = p.lat>=south && p.lat<=north && p.lon>=west && p.lon<=east;
      markers[i].setStyle({{ weight: on ? 3 : 1.5, color: on ? "#1a73e8" : "#ffffff", radius: on ? 10 : 8 }});
      if (on) rows.push({{staff:p.staff||"", name:p.name||"", addr:p.addr||""}});
    }});
    rows.sort(function(a,b) {{
      return (String(a.staff)+String(a.name)).localeCompare(String(b.staff)+String(b.name), "ko");
    }});
    renderRows(rows);
  }}
  var el = map.getContainer();
  function posToLL(x, y) {{
    var r = el.getBoundingClientRect();
    return map.containerPointToLatLng(L.point(x - r.left, y - r.top));
  }}
  function fromPtr(ev) {{ return posToLL(ev.clientX, ev.clientY); }}
  function fromTouch(ev) {{
    var t = (ev.touches && ev.touches[0]) || (ev.changedTouches && ev.changedTouches[0]);
    return t ? posToLL(t.clientX, t.clientY) : null;
  }}
  function begin(ll) {{
    if (!ll) return;
    drawing = true;
    start = ll;
    if (rect) {{ try {{ map.removeLayer(rect); }} catch (e0) {{}} }}
    rect = L.rectangle([start, start], {{
      color:"#1a73e8", weight:1.5, fillColor:"#1a73e8", fillOpacity:0.12
    }}).addTo(map);
  }}
  function move(ll) {{
    if (!drawing || !start || !rect || !ll) return;
    rect.setBounds(L.latLngBounds(start, ll));
  }}
  function end(ll) {{
    if (!drawing) return;
    drawing = false;
    activeId = null;
    finish(ll || (rect ? rect.getBounds().getNorthEast() : null));
  }}
  function onNav(ev) {{
    var t = ev.target;
    return !!(t && t.closest && t.closest(".t6-nav"));
  }}
  el.addEventListener("pointerdown", function(ev) {{
    if (onNav(ev)) return;
    if (ev.isPrimary === false) return;
    if (ev.pointerType === "mouse" && ev.button !== 0) return;
    ev.preventDefault();
    ev.stopPropagation();
    usedPointer = true;
    activeId = ev.pointerId;
    try {{ el.setPointerCapture(ev.pointerId); }} catch (e1) {{}}
    begin(fromPtr(ev));
  }}, {{passive:false}});
  el.addEventListener("pointermove", function(ev) {{
    if (!drawing) return;
    if (activeId != null && ev.pointerId !== activeId) return;
    ev.preventDefault();
    move(fromPtr(ev));
  }}, {{passive:false}});
  function ptrEnd(ev) {{
    if (!drawing) return;
    if (activeId != null && ev.pointerId !== activeId) return;
    ev.preventDefault();
    try {{ el.releasePointerCapture(ev.pointerId); }} catch (e2) {{}}
    end(fromPtr(ev));
  }}
  el.addEventListener("pointerup", ptrEnd, {{passive:false}});
  el.addEventListener("pointercancel", ptrEnd, {{passive:false}});
  el.addEventListener("touchstart", function(ev) {{
    if (onNav(ev) || usedPointer || drawing) return;
    ev.preventDefault();
    ev.stopPropagation();
    begin(fromTouch(ev));
  }}, {{passive:false}});
  el.addEventListener("touchmove", function(ev) {{
    if (usedPointer || !drawing) return;
    ev.preventDefault();
    move(fromTouch(ev));
  }}, {{passive:false}});
  el.addEventListener("touchend", function(ev) {{
    if (usedPointer || !drawing) return;
    ev.preventDefault();
    end(fromTouch(ev));
  }}, {{passive:false}});
  setTimeout(function() {{ try {{ map.invalidateSize(); }} catch (e3) {{}} }}, 200);
}})();
</script>
</body></html>"""


KAKAO_REST_API_KEY = "21a8c4d7312051598c2e05dba0b9c0c7"
@st.cache_data(show_spinner=False, max_entries=2000)
def kakao_place_search(query, rest_api_key=None, size=15):
    """주소·상호·명칭 통합검색 → 후보 목록.
    반환: [{lat, lon, label, place_name, address}, ...]
    """
    key = rest_api_key or KAKAO_REST_API_KEY
    q = str(query or "").strip()
    if not q:
        return []
    headers = {"Authorization": f"KakaoAK {key}"}
    cands = []
    seen = set()

    def _add(lat, lon, label, place_name="", address=""):
        try:
            lat_f, lon_f = float(lat), float(lon)
        except Exception:
            return
        sig = (round(lat_f, 5), round(lon_f, 5), str(label).strip())
        if sig in seen:
            return
        seen.add(sig)
        cands.append(
            {
                "lat": lat_f,
                "lon": lon_f,
                "label": str(label).strip() or q,
                "place_name": str(place_name or "").strip(),
                "address": str(address or "").strip(),
            }
        )

    # 1) 키워드(장소명·상호·지점)
    try:
        res = requests.get(
            "https://dapi.kakao.com/v2/local/search/keyword.json",
            headers=headers,
            params={"query": q, "size": min(int(size or 15), 15)},
            timeout=5,
        )
        if res.status_code == 200:
            for doc in res.json().get("documents") or []:
                place = str(doc.get("place_name") or "").strip()
                road = str(doc.get("road_address_name") or "").strip()
                jibun = str(doc.get("address_name") or "").strip()
                addr = road or jibun
                label = f"{place} · {addr}" if place and addr else (place or addr or q)
                _add(doc.get("y"), doc.get("x"), label, place, addr)
    except Exception:
        pass
    # 2) 주소 검색 (키워드에 없을 때 보강)
    try:
        res = requests.get(
            "https://dapi.kakao.com/v2/local/search/address.json",
            headers=headers,
            params={"query": q},
            timeout=5,
        )
        if res.status_code == 200:
            for doc in res.json().get("documents") or []:
                addr = doc.get("address_name") or q
                if doc.get("road_address"):
                    addr = doc["road_address"].get("address_name") or addr
                elif doc.get("address"):
                    addr = doc["address"].get("address_name") or addr
                _add(doc.get("y"), doc.get("x"), addr, "", addr)
    except Exception:
        pass
    return cands
def geocode_address_kakao(address, rest_api_key=None):
    """주소·상호·명칭 통합검색 → (lat, lon, 표기주소). 후보 1순위 사용."""
    cands = kakao_place_search(address, rest_api_key=rest_api_key, size=10)
    if not cands:
        return None, None, ""
    c0 = cands[0]
    return c0["lat"], c0["lon"], c0["label"]
def haversine_km(lat1, lon1, lat2, lon2):
    """두 좌표 직선거리(km) — Haversine."""
    r = 6371.0
    p1, p2 = np.radians(lat1), np.radians(lat2)
    dphi = np.radians(lat2 - lat1)
    dlmb = np.radians(lon2 - lon1)
    a = np.sin(dphi / 2) ** 2 + np.cos(p1) * np.cos(p2) * np.sin(dlmb / 2) ** 2
    return float(2 * r * np.arcsin(np.sqrt(a)))
# 한국도로공사 차종: 20톤 벌크로리 ≈ 5종(특수). 길찾기 API 통행료는 보통 1종(승용).
# 실무 근사 배수(1종 대비): 3종 1.5 / 4종 2.0 / 5종 2.5
TOLL_CLASS_5_MULT = 2.5
def _toll_for_bulk20t(toll_class1_won):
    """1종 통행료 → 20톤 벌크(5종) 편도 통행료(원, 10원 단위)."""
    raw = float(toll_class1_won or 0) * TOLL_CLASS_5_MULT
    return float(int(round(raw / 10.0) * 10))
@st.cache_data(show_spinner=False, max_entries=2000)
def kakao_route_from_coords(o_lat, o_lon, d_lat, d_lon, o_label, d_label, rest_api_key=None, _route_v=4):
    """좌표 기준 자동차 거리(km) + 통행료(원, 편도)."""
    _ = _route_v
    key = rest_api_key or KAKAO_REST_API_KEY
    o_label = str(o_label or "출발")
    d_label = str(d_label or "도착")
    try:
        o_lat, o_lon = float(o_lat), float(o_lon)
        d_lat, d_lon = float(d_lat), float(d_lon)
    except Exception:
        return {
            "ok": False, "km": 0.0, "toll": 0.0, "toll_class1": 0.0, "method": "",
            "origin_label": o_label, "dest_label": d_label,
            "message": "좌표가 올바르지 않습니다.",
        }
    try:
        headers = {"Authorization": f"KakaoAK {key}", "Content-Type": "application/json"}
        res = requests.get(
            "https://apis-navi.kakaomobility.com/v1/directions",
            headers=headers,
            params={
                "origin": f"{o_lon},{o_lat}",
                "destination": f"{d_lon},{d_lat}",
                "priority": "RECOMMEND",
                "car_hipass": "true",
            },
            timeout=8,
        )
        if res.status_code == 200:
            routes = res.json().get("routes") or []
            if routes:
                summary = routes[0].get("summary") or {}
                dist_m = float(summary.get("distance") or 0)
                fare = summary.get("fare") or {}
                toll_c1 = float(fare.get("toll") or 0)
                toll_5 = _toll_for_bulk20t(toll_c1)
                if dist_m > 0:
                    msg = (
                        f"카카오 길찾기 {dist_m/1000.0:.1f}km  ·  "
                        f"통행료 1종 {toll_c1:,.0f}원 → 20톤벌크(5종×{TOLL_CLASS_5_MULT:g}) {toll_5:,.0f}원/편도"
                    )
                    return {
                        "ok": True,
                        "km": dist_m / 1000.0,
                        "toll": toll_5,
                        "toll_class1": toll_c1,
                        "method": "kakao_mobility",
                        "origin_label": o_label,
                        "dest_label": d_label,
                        "message": msg,
                    }
    except Exception:
        pass
    straight = haversine_km(o_lat, o_lon, d_lat, d_lon)
    road_km = straight * 1.3
    return {
        "ok": True,
        "km": road_km,
        "toll": 0.0,
        "toll_class1": 0.0,
        "method": "haversine_x1.3",
        "origin_label": o_label,
        "dest_label": d_label,
        "message": (
            f"길찾기 API 미사용/실패 → 직선 {straight:.1f}km × 1.3 = 도로근사 {road_km:.1f}km  ·  "
            f"통행료는 수동 입력"
        ),
    }
@st.cache_data(show_spinner=False, max_entries=2000)
def kakao_route_distance_km(origin_addr, dest_addr, rest_api_key=None, _route_v=4):
    """출발·도착(주소/상호/명칭) → 자동차 거리(km) + 통행료(원, 편도)."""
    _ = _route_v
    key = rest_api_key or KAKAO_REST_API_KEY
    o_lat, o_lon, o_label = geocode_address_kakao(origin_addr, key)
    d_lat, d_lon, d_label = geocode_address_kakao(dest_addr, key)
    if o_lat is None or d_lat is None:
        return {
            "ok": False,
            "km": 0.0,
            "toll": 0.0,
            "toll_class1": 0.0,
            "method": "",
            "origin_label": o_label or str(origin_addr),
            "dest_label": d_label or str(dest_addr),
            "message": "출발/도착을 찾지 못했습니다. 주소·상호·명칭을 확인해 주세요.",
        }
    return kakao_route_from_coords(
        o_lat, o_lon, d_lat, d_lon, o_label, d_label, rest_api_key=key, _route_v=_route_v
    )
def _parse_ton_number(token):
    """톤수 숫자 토큰 → float. '4.9'/'4,9' 지원."""
    t = str(token or "").strip().replace(",", ".")
    t = re.sub(r"[^0-9.]", "", t)
    if not t or t == ".":
        return 0.0
    try:
        return float(t)
    except Exception:
        return 0.0
# 액화가스 내용적(L) → kg 환산 밀도 (대략값, 액화 기준 kg/L)
GAS_DENSITY_KG_PER_L = {
    "질소": 0.808,    # LN2
    "알곤": 1.395,    # LAr
    "산소": 1.141,    # LOX
    "탄산": 1.101,    # LCO2
    "수소": 0.0708,   # LH2
    "헬륨": 0.125,    # LHe
}
# 액화 kg → 기체 Nm³ 환산 (0℃, 1atm 대략값)
GAS_NM3_PER_KG = {
    "질소": 0.7996,
    "알곤": 0.5605,
    "산소": 0.6998,
    "탄산": 0.5090,
    "수소": 11.126,
    "헬륨": 5.596,
}
GAS_OPTIONS = list(GAS_DENSITY_KG_PER_L.keys())
def liters_to_tank_kg(liters, gas_name):
    """내용적(L) × 가스밀도 → 탱크 용량(kg)."""
    dens = float(GAS_DENSITY_KG_PER_L.get(str(gas_name), 0.808) or 0.808)
    return float(liters or 0) * dens
def tank_kg_to_nm3(tank_kg, gas_name):
    """탱크 용량(kg) → 기체 환산(Nm³)."""
    factor = float(GAS_NM3_PER_KG.get(str(gas_name), 0.0) or 0.0)
    return float(tank_kg or 0) * factor
def tank_liters_to_nm3(liters, gas_name):
    """내용적(L) → 기체 환산(Nm³) = L × 밀도 × Nm³/kg."""
    return tank_kg_to_nm3(liters_to_tank_kg(liters, gas_name), gas_name)
def nm3_per_h_to_kg_per_h(nm3_h, gas_name):
    """시간당 루베(Nm³/h) → kg/h."""
    factor = float(GAS_NM3_PER_KG.get(str(gas_name), 0.0) or 0.0)
    if factor <= 0:
        return 0.0
    return float(nm3_h or 0) / factor
def kg_per_h_to_nm3_per_h(kg_h, gas_name):
    """시간당 kg/h → 루베(Nm³/h)."""
    factor = float(GAS_NM3_PER_KG.get(str(gas_name), 0.0) or 0.0)
    return float(kg_h or 0) * factor
def gas_conversion_rows(liters, tank_kg, selected_gas):
    """선택 가스·전 가스 기체환산 표용 rows."""
    rows = []
    for g in GAS_OPTIONS:
        dens = GAS_DENSITY_KG_PER_L[g]
        nm3_per_kg = GAS_NM3_PER_KG[g]
        # 동일 내용적(L) 기준 비교 + 현재 탱크 kg 기준(선택 가스)도 표기
        kg_from_l = float(liters or 0) * dens
        nm3_from_l = kg_from_l * nm3_per_kg
        nm3_from_kg = float(tank_kg or 0) * nm3_per_kg if g == selected_gas else None
        rows.append(
            {
                "가스": g + (" ★" if g == selected_gas else ""),
                "밀도(kg/L)": dens,
                "Nm³/kg": nm3_per_kg,
                "내용적 기준 kg": round(kg_from_l, 1),
                "내용적 기준 Nm³": round(nm3_from_l, 1),
                "현재탱크 Nm³": round(nm3_from_kg, 1) if nm3_from_kg is not None else "—",
            }
        )
    return rows
def compute_tank_usage_cycle(
    tank_kg, hourly_usage_kg, operating_hours, fill_ratio=0.8, days_per_month=30.0
):
    """시간당 사용량·가동시간 → 탱크 사용주기.
    충전기준 = 탱크kg × 80% 소모 시 충전.
    사용주기(일) = 충전기준 ÷ (시간당사용량 × 일가동시간)
    월 사용량 = 일사용량 × 월가동일수
    """
    tank = float(tank_kg or 0)
    hourly = float(hourly_usage_kg or 0)
    hours = float(operating_hours or 0)
    days_m = max(0.0, float(days_per_month or 0))
    ratio = float(fill_ratio or 0) or 0.8
    charge_kg = tank * ratio
    daily_kg = hourly * hours
    monthly_kg = daily_kg * days_m
    if hourly <= 0 or charge_kg <= 0:
        return {
            "ok": False,
            "charge_kg": charge_kg,
            "daily_kg": daily_kg,
            "monthly_kg": monthly_kg,
            "days_per_month": days_m,
            "cycle_days": 0.0,
            "cycle_hours": 0.0,
            "fills_per_month": 0.0,
            "message": "시간당 사용량과 탱크 용량을 입력하세요.",
        }
    cycle_hours = charge_kg / hourly  # 가동시간 누적 기준
    cycle_days = (charge_kg / daily_kg) if daily_kg > 0 else 0.0
    fills_per_month = (days_m / cycle_days) if cycle_days > 0 else 0.0
    return {
        "ok": True,
        "charge_kg": charge_kg,
        "daily_kg": daily_kg,
        "monthly_kg": monthly_kg,
        "days_per_month": days_m,
        "cycle_days": cycle_days,
        "cycle_hours": cycle_hours,
        "fills_per_month": fills_per_month,
        "message": (
            f"충전기준 {charge_kg:,.0f}kg(탱크×{ratio*100:.0f}%) ÷ "
            f"일사용 {daily_kg:,.0f}kg = 사용주기 {cycle_days:,.0f}일"
        ),
    }
def parse_tank_capacity_kg(tank_value):
    """TANK 용량 → kg.
    - 숫자만 입력: kg로 그대로 사용 (예: 4900)
    - 구형식(4.9t, 35T*2 등): 톤→kg 환산 (하위호환)
    """
    if isinstance(tank_value, (int, float)) and not isinstance(tank_value, bool):
        return float(tank_value) if float(tank_value) > 0 else 0.0
    s = str(tank_value or "").strip()
    if not s:
        return 0.0
    for ch in ("，", "·", "．", "･", "。"):
        s = s.replace(ch, ".")
    s_norm = s.replace(",", ".")
    # 숫자만 → kg
    if re.fullmatch(r"\d+(?:\.\d+)?", s_norm):
        return float(s_norm)
    # 구형식: 톤 표기 → kg
    unit = r"(?:TON|톤|T|t)"
    pairs = re.findall(
        rf"(?<![0-9.])(\d+(?:[.,]\d+)?)\s*{unit}\s*[*xX×]\s*(\d+(?:[.,]\d+)?)",
        s,
    )
    if pairs:
        tons = sum(_parse_ton_number(a) * _parse_ton_number(b) for a, b in pairs)
        return float(tons * 1000.0)
    singles = re.findall(rf"(?<![0-9.])(\d+(?:[.,]\d+)?)\s*{unit}\b", s)
    if singles:
        tons = sum(_parse_ton_number(a) for a in singles)
        return float(tons * 1000.0)
    return 0.0
def compute_roundtrips_from_tank(monthly_usage_kg, tank_value, fill_ratio=0.8):
    """왕복횟수 = ceil(월평균공급량 ÷ (탱크용량kg × 0.8)).
    탱크(kg)의 80%가 소모되었을 때 1회 충전(왕복).
    """
    import math
    tank_kg = parse_tank_capacity_kg(tank_value)
    ratio = float(fill_ratio or 0) or 0.8
    charge_kg = tank_kg * ratio
    monthly = float(monthly_usage_kg or 0)
    if charge_kg <= 0:
        return {
            "ok": False,
            "roundtrips": 0.0,
            "roundtrips_exact": 0.0,
            "tank_tons": 0.0,
            "tank_kg": tank_kg,
            "usable_kg": 0.0,
            "fill_ratio": ratio,
            "message": "TANK 용량(kg)을 숫자로 입력하세요. 예: 4900",
        }
    exact = (monthly / charge_kg) if monthly > 0 else 0.0
    trips = int(math.ceil(exact - 1e-12)) if exact > 0 else 0
    return {
        "ok": True,
        "roundtrips": float(trips),
        "roundtrips_exact": exact,
        "tank_tons": tank_kg / 1000.0,
        "tank_kg": tank_kg,
        "usable_kg": charge_kg,
        "fill_ratio": ratio,
        "message": (
            f"탱크 {tank_kg:,.0f}kg의 {ratio*100:.0f}% 소모 시 충전 "
            f"= {charge_kg:,.0f}kg/회 → 월공급 {monthly:,.0f}kg ÷ 충전량 = {trips}회 "
            f"(정확 {exact:.2f}, 올림)"
        ),
    }
def profit_int_comma_input(label, *, key, value=0, help=None):
    """정수 입력 + 천단위 콤마 표시 (소수점 없음). Tab9 투자비 전용."""
    txt_key = f"{key}__comma"
    try:
        init_n = int(round(float(value or 0)))
    except Exception:
        init_n = 0
    if key not in st.session_state:
        st.session_state[key] = init_n
    if txt_key not in st.session_state:
        st.session_state[txt_key] = f"{int(st.session_state[key]):,}"

    def _sync():
        raw = str(st.session_state.get(txt_key, "") or "")
        digits = re.sub(r"[^\d]", "", raw)
        n = int(digits) if digits else 0
        st.session_state[key] = n
        st.session_state[txt_key] = f"{n:,}"

    st.text_input(label, key=txt_key, on_change=_sync, help=help)
    # 화면에 남아 있는 미커밋 값도 숫자로 해석
    raw_now = str(st.session_state.get(txt_key, "") or "")
    digits_now = re.sub(r"[^\d]", "", raw_now)
    if digits_now:
        st.session_state[key] = int(digits_now)
    return float(st.session_state.get(key, 0) or 0)
def compute_logistics_unit_cost(
    distance_km,
    fuel_price_per_l,
    fuel_efficiency_km_per_l,
    toll_fee=0.0,
    round_trips=1.0,
    load_kg=1.0,
):
    """표준 탱크로리 물류비(원/kg) 산식.
    연료비(편도) = 거리(km) × 유류비(원/L) ÷ 연비(km/L)
    편도비용 = 연료비 + 통행료
    왕복총비용 = 편도비용 × 왕복횟수
    물류비(원/kg) = 왕복총비용 ÷ 공급량(kg)
    (엑셀 P18과 동일: (KM×유류비/연비+통행료)×왕복÷KG)
    """
    eff = float(fuel_efficiency_km_per_l or 0) or 1.0
    kg = float(load_kg or 0) or 1.0
    fuel_one_way = float(distance_km or 0) * float(fuel_price_per_l or 0) / eff
    one_way = fuel_one_way + float(toll_fee or 0)
    total = one_way * float(round_trips or 0)
    per_kg = total / kg
    return {
        "fuel_one_way": fuel_one_way,
        "one_way_cost": one_way,
        "round_trip_cost": total,
        "per_kg": per_kg,
    }
DIESEL_PRICE_FILE = os.path.join(CACHE_DIR, "diesel_market_price.json")
def fetch_diesel_market_price():
    """전국 주유소 경유 평균가(원/L).
    소스: 네이버 금융 OIL_LO(경유) = 한국석유공사 Opinet 전국평균.
    20톤 벌크로리(경유) 물류비 산정용 시장 정가 기준.
    """
    url = "https://finance.naver.com/marketindex/oilDetail.naver?marketindexCd=OIL_LO"
    headers = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36"}
    try:
        res = requests.get(url, headers=headers, timeout=10)
        res.encoding = res.apparent_encoding or "euc-kr"
        soup = BeautifulSoup(res.text, "html.parser")
        nt = soup.select_one("p.no_today")
        price = None
        if nt:
            for b in nt.select(".blind"):
                b.decompose()
            spaced = re.sub(r"\s+", "", nt.get_text(" ", strip=True))
            num = re.search(r"([0-9]+(?:,[0-9]+)*(?:\.[0-9]+)?)", spaced)
            if num:
                price = float(num.group(1).replace(",", ""))
        if price is None or price < 500 or price > 5000:
            return {"ok": False, "price": 0.0, "asof": "", "source": "", "message": "경유 시세를 파싱하지 못했습니다."}
        asof = datetime.date.today().strftime("%Y-%m-%d")
        dm = re.search(r"(20\d{2}\.\d{2}\.\d{2})", res.text)
        if dm:
            asof = dm.group(1).replace(".", "-")
        return {
            "ok": True,
            "price": round(price, 2),
            "asof": asof,
            "source": "네이버금융·오피넷 전국 경유 평균",
            "message": f"경유 {price:,.2f} 원/L ({asof})",
        }
    except Exception as e:
        return {"ok": False, "price": 0.0, "asof": "", "source": "", "message": f"경유 시세 조회 실패: {e}"}
def load_diesel_price_cache():
    if os.path.exists(DIESEL_PRICE_FILE):
        try:
            with open(DIESEL_PRICE_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                return data
        except Exception:
            pass
    return {}
def save_diesel_price_cache(data):
    try:
        with open(DIESEL_PRICE_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
def get_diesel_price_monthly(force_refresh=False):
    """매월 시장가 자동 갱신(캐시). force_refresh면 즉시 재조회."""
    month = datetime.date.today().strftime("%Y-%m")
    cached = load_diesel_price_cache()
    if (
        not force_refresh
        and cached.get("ok")
        and cached.get("month") == month
        and float(cached.get("price") or 0) > 0
    ):
        return cached
    fetched = fetch_diesel_market_price()
    if fetched.get("ok"):
        fetched["month"] = month
        fetched["vehicle"] = "20톤 벌크로리 · 경유"
        save_diesel_price_cache(fetched)
        return fetched
    # 조회 실패 시 이전 캐시라도 사용
    if cached.get("ok") and float(cached.get("price") or 0) > 0:
        cached = dict(cached)
        cached["message"] = f"최신 조회 실패 → 캐시 사용 ({cached.get('asof','')})"
        return cached
    fetched["month"] = month
    return fetched
# ==========================================
# ★ 메모 생성 AppleScript ★
# ==========================================
def _client_note_inventory_html(client_name, df_integrated) -> str:
    inventory_html = ""
    if (
        df_integrated is not None
        and not df_integrated.empty
        and "거래처(사용처)/보관장소" in df_integrated.columns
    ):
        client_inv = df_integrated[
            df_integrated["거래처(사용처)/보관장소"]
            .astype(str)
            .str.contains(client_name, regex=False, na=False)
        ]
        if not client_inv.empty:
            inventory_html = "<h3>🛢️ 설치/보관 장비 현황 (통합 탱크 재고)</h3><ul>"
            for _, row in client_inv.iterrows():
                item = row.get("품목", "미상")
                status = row.get("사용구분", "")
                serial = row.get("일련(제조)번호", "S/N 없음")
                vol = row.get("저장부피(L)", "")
                weight = row.get("저장무게(kg)", "")

                vol_str = f"{vol}L" if pd.notna(vol) and str(vol).strip() != "" else ""
                weight_str = (
                    f"{weight}kg" if pd.notna(weight) and str(weight).strip() != "" else ""
                )
                cap_str = (
                    f" / 용량: {vol_str} {weight_str}".strip()
                    if vol_str or weight_str
                    else ""
                )

                inventory_html += (
                    f"<li><b>[{html.escape(str(item))}]</b> "
                    f"{html.escape(str(status))} "
                    f"(S/N: {html.escape(str(serial))}{html.escape(cap_str)})</li>"
                )
            inventory_html += "</ul><br>"
    return inventory_html


def _format_client_note_html(client_name, info, inventory_html="") -> str:
    search_q = info.get("lookup_hint") or info["clean_name"]
    encoded_name = urllib.parse.quote(search_q)
    title = html.escape(str(client_name))
    clean_name = html.escape(str(info["clean_name"]))
    return f"""<h1>{title}</h1>
<br>
<h3>📌 요약 기업 정보 (데이터 출처: {html.escape(str(info['source']))})</h3>
<ul>
    <li><b>대표자:</b> {html.escape(str(info['ceo']))}</li>
    <li><b>업종:</b> {html.escape(str(info['industry']))}</li>
    <li><b>매출액:</b> {html.escape(str(info['revenue']))}</li>
    <li><b>영업이익:</b> {html.escape(str(info['profit']))}</li>
</ul>
<br>
{inventory_html}
<h3>🔗 상세 정보 원클릭 검색</h3>
<ul>
    <li><a href="https://search.naver.com/search.naver?query={encoded_name} 기업정보">네이버에서 '{clean_name}' 재무정보 보기</a></li>
    <li><a href="https://www.saramin.co.kr/zf_user/search/company?searchword={encoded_name}">사람인에서 '{clean_name}' 기업/채용 검색</a></li>
    <li><a href="https://www.jobkorea.co.kr/Search/?stext={encoded_name}&tabType=corp">잡코리아에서 '{clean_name}' 기업 검색</a></li>
</ul>
<br>
<h3>📝 영업 및 특이사항</h3>
<p></p>
"""


def _format_client_note_plain(client_name, info, df_integrated=None) -> str:
    search_q = info.get("lookup_hint") or info["clean_name"]
    encoded_name = urllib.parse.quote(search_q)
    lines = [
        str(client_name),
        "",
        f"📌 요약 기업 정보 (데이터 출처: {info['source']})",
        f"- 대표자: {info['ceo']}",
        f"- 업종: {info['industry']}",
        f"- 매출액: {info['revenue']}",
        f"- 영업이익: {info['profit']}",
        "",
    ]
    if (
        df_integrated is not None
        and not df_integrated.empty
        and "거래처(사용처)/보관장소" in df_integrated.columns
    ):
        client_inv = df_integrated[
            df_integrated["거래처(사용처)/보관장소"]
            .astype(str)
            .str.contains(client_name, regex=False, na=False)
        ]
        if not client_inv.empty:
            lines.append("🛢️ 설치/보관 장비 현황 (통합 탱크 재고)")
            for _, row in client_inv.iterrows():
                item = row.get("품목", "미상")
                status = row.get("사용구분", "")
                serial = row.get("일련(제조)번호", "S/N 없음")
                vol = row.get("저장부피(L)", "")
                weight = row.get("저장무게(kg)", "")
                vol_str = f"{vol}L" if pd.notna(vol) and str(vol).strip() != "" else ""
                weight_str = (
                    f"{weight}kg" if pd.notna(weight) and str(weight).strip() != "" else ""
                )
                cap_str = (
                    f" / 용량: {vol_str} {weight_str}".strip()
                    if vol_str or weight_str
                    else ""
                )
                lines.append(f"- [{item}] {status} (S/N: {serial}{cap_str})")
            lines.append("")
    lines.extend(
        [
            "🔗 상세 정보 검색",
            f"- 네이버: https://search.naver.com/search.naver?query={encoded_name} 기업정보",
            f"- 사람인: https://www.saramin.co.kr/zf_user/search/company?searchword={encoded_name}",
            f"- 잡코리아: https://www.jobkorea.co.kr/Search/?stext={encoded_name}&tabType=corp",
            "",
            "📝 영업 및 특이사항",
            "",
        ]
    )
    return "\n".join(lines)


def prepare_client_note_export(
    client_name, dart_api_key, df_integrated=None, address=None
) -> tuple[str, str, str, str]:
    info = get_company_info_hybrid(client_name, dart_api_key, address=address)
    inventory_html = _client_note_inventory_html(client_name, df_integrated)
    body_html = _format_client_note_html(client_name, info, inventory_html)
    plain_text = _format_client_note_plain(client_name, info, df_integrated)
    safe_title = html.escape(str(client_name))
    full_html = (
        "<!DOCTYPE html>\n"
        '<html lang="ko"><head><meta charset="utf-8">'
        f"<title>{safe_title}</title></head>\n"
        f"<body>{body_html}</body></html>"
    )
    fname = re.sub(r'[\\/:*?"<>|]+', "_", str(client_name)).strip()[:60] or "note"
    return body_html, plain_text, full_html, f"{fname}_메모.html"


def _render_tab2_note_share_html(plain_text: str, title: str) -> None:
    js_title = json.dumps(str(title), ensure_ascii=False)
    js_text = json.dumps(str(plain_text), ensure_ascii=False)
    components.html(
        f"""
<div style="font-family:system-ui,-apple-system,sans-serif;font-size:14px;">
  <button id="tab2-copy-btn" style="width:100%;padding:10px 12px;margin-bottom:8px;cursor:pointer;border:1px solid #CBD5E1;border-radius:8px;background:#fff;">📋 클립보드에 복사</button>
  <button id="tab2-share-btn" style="width:100%;padding:10px 12px;cursor:pointer;border:1px solid #CBD5E1;border-radius:8px;background:#fff;">📤 공유 (iPad·iPhone 메모 등)</button>
  <p id="tab2-share-status" style="margin:8px 0 0;color:#64748B;font-size:12px;line-height:1.4;"></p>
</div>
<script>
const title = {js_title};
const text = {js_text};
const status = document.getElementById("tab2-share-status");
document.getElementById("tab2-copy-btn").onclick = async () => {{
  try {{
    await navigator.clipboard.writeText(text);
    status.textContent = "클립보드에 복사했습니다. 메모 앱에 붙여넣기 하세요.";
  }} catch (e) {{
    status.textContent = "복사 실패. Safari/Chrome에서 이 페이지 클립보드 권한을 확인해 주세요.";
  }}
}};
document.getElementById("tab2-share-btn").onclick = async () => {{
  if (navigator.share) {{
    try {{
      await navigator.share({{ title: title, text: text }});
      status.textContent = "공유 시트를 열었습니다. 메모를 선택하세요.";
    }} catch (e) {{
      if (!e || e.name !== "AbortError") {{
        status.textContent = "공유를 완료하지 못했습니다. 클립보드 복사를 사용해 주세요.";
      }}
    }}
  }} else {{
    status.textContent = "이 브라우저는 공유를 지원하지 않습니다. 클립보드 복사를 사용하세요.";
  }}
}};
</script>
""",
        height=130,
    )


def _build_client_note_html(client_name, dart_api_key, df_integrated=None, address=None) -> str:
    info = get_company_info_hybrid(client_name, dart_api_key, address=address)
    inventory_html = _client_note_inventory_html(client_name, df_integrated)
    return _format_client_note_html(client_name, info, inventory_html)


def _note_name_key(name: str) -> str:
    s = re.sub(r"\s+", "", str(name or "").strip().lower())
    s = re.sub(r"[.\u3002]+$", "", s)
    s = re.sub(r"주식회사|㈜|\(주\)|유한회사|\(유\)", "", s)
    return s


def _macos_notes_auth_hint(err: str) -> str:
    low = (err or "").lower()
    if (
        "not authorized" in low
        or "assistive" in low
        or "-1743" in (err or "")
        or "1002" in (err or "")
    ):
        return (
            " 시스템 설정 → 개인정보 보호 및 보안 → **자동화**에서 "
            "터미널/Cursor/Python에 **메모(Notes)** 제어를 허용해 주세요."
        )
    return ""


def _run_osascript_file(script_text: str, args: list[str], timeout: int = 60):
    script_path = ""
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            suffix=".applescript",
            prefix="dash_notes_",
            delete=False,
            encoding="utf-8",
        ) as script_file:
            script_file.write(script_text.strip())
            script_path = script_file.name
        return subprocess.run(
            ["osascript", script_path, *args],
            capture_output=True,
            text=True,
            timeout=timeout,
        )
    finally:
        if script_path:
            try:
                os.unlink(script_path)
            except Exception:
                pass


def list_macos_client_notes(force: bool = False) -> tuple[list[dict], str]:
    """메모「거래처」폴더의 노트·하위폴더 목록. (로컬 맥 전용)"""
    if not _is_local_macos():
        return [], "로컬 맥에서만 메모 목록을 읽을 수 있습니다."
    cache = st.session_state.get("_macos_notes_index")
    now = time.time()
    if (
        not force
        and isinstance(cache, dict)
        and now - float(cache.get("ts") or 0) < 300
        and cache.get("items") is not None
    ):
        return list(cache["items"]), ""

    script = """
on run
    set outLines to {}
    tell application "Notes"
        repeat with acc in accounts
            try
                set accName to name of acc
                if exists folder "거래처" of acc then
                    set parentFolder to folder "거래처" of acc
                    repeat with n in (notes of parentFolder)
                        set end of outLines to "NOTE\t" & accName & "\t" & (name of n)
                    end repeat
                    try
                        repeat with f in (folders of parentFolder)
                            set fName to name of f
                            set end of outLines to "FOLDER\t" & accName & "\t" & fName
                            repeat with n in (notes of f)
                                set end of outLines to "SUBNOTE\t" & accName & "\t" & fName & "\t" & (name of n)
                            end repeat
                        end repeat
                    end try
                end if
            end try
        end repeat
    end tell
    set AppleScript's text item delimiters to linefeed
    return outLines as text
end run
"""
    try:
        result = _run_osascript_file(script, [], timeout=90)
    except subprocess.TimeoutExpired:
        return [], "메모 목록 조회 시간 초과."
    except Exception as e:
        return [], f"메모 목록 조회 오류: {e}"
    if result.returncode != 0:
        err = (result.stderr or result.stdout or "").strip()
        return [], f"메모 목록 조회 실패: {err or '알 수 없는 오류'}.{_macos_notes_auth_hint(err)}"

    items = []
    for line in (result.stdout or "").splitlines():
        parts = line.split("\t")
        if len(parts) < 3:
            continue
        kind, acc = parts[0].strip(), parts[1].strip()
        if kind == "NOTE" and len(parts) >= 3:
            items.append({"kind": "NOTE", "account": acc, "name": parts[2].strip(), "parent": ""})
        elif kind == "FOLDER" and len(parts) >= 3:
            items.append({"kind": "FOLDER", "account": acc, "name": parts[2].strip(), "parent": ""})
        elif kind == "SUBNOTE" and len(parts) >= 4:
            items.append(
                {
                    "kind": "SUBNOTE",
                    "account": acc,
                    "parent": parts[2].strip(),
                    "name": parts[3].strip(),
                }
            )
    st.session_state["_macos_notes_index"] = {"ts": now, "items": items}
    return items, ""


def match_macos_client_note(client_name: str, items: list[dict]) -> dict | None:
    """거래처명과 같은(또는 정규화 일치) 메모 노트/폴더를 고른다."""
    raw = str(client_name or "").strip()
    if not raw or raw == "전체 거래처":
        return None
    cands = [raw]
    for c in _company_name_candidates(raw):
        if c not in cands:
            cands.append(c)
    cand_set = {c.strip() for c in cands if c and c.strip()}
    key_set = {_note_name_key(c) for c in cand_set if _note_name_key(c)}

    def _score(item: dict, mode: str) -> tuple:
        kind_rank = {"NOTE": 0, "SUBNOTE": 1, "FOLDER": 2}.get(item.get("kind"), 9)
        return (kind_rank, len(str(item.get("name") or "")), str(item.get("name") or ""))

    for mode, pred in (
        ("exact", lambda it: str(it.get("name") or "").strip() == raw),
        ("candidate", lambda it: str(it.get("name") or "").strip() in cand_set),
        ("normalized", lambda it: _note_name_key(it.get("name") or "") in key_set),
    ):
        hits = [it for it in items if pred(it)]
        if hits:
            hits.sort(key=lambda it: _score(it, mode))
            return {**hits[0], "match": mode}

    return None


def _show_macos_matched_note(match: dict) -> tuple[bool, str, str]:
    """일치한 노트를 메모 앱에서 열고 plaintext를 반환."""
    kind_raw = str(match.get("kind") or "NOTE").upper()
    mode = {"FOLDER": "folder", "SUBNOTE": "sub", "NOTE": "top"}.get(kind_raw, "top")
    name = str(match.get("name") or "")
    parent = str(match.get("parent") or "")
    script = """
on run argv
    set targetMode to item 1 of argv
    set noteName to item 2 of argv
    set parentName to item 3 of argv
    tell application "Notes"
        activate
        repeat with acc in accounts
            try
                if exists folder "거래처" of acc then
                    set parentFolder to folder "거래처" of acc
                    if targetMode is "folder" then
                        if exists folder noteName of parentFolder then
                            set sf to folder noteName of parentFolder
                            if (count of notes of sf) > 0 then
                                set oneNote to note 1 of sf
                                show oneNote
                                return plaintext of oneNote
                            end if
                        end if
                    else if targetMode is "sub" then
                        if exists folder parentName of parentFolder then
                            set sf to folder parentName of parentFolder
                            repeat with oneNote in (notes of sf)
                                if name of oneNote is noteName then
                                    show oneNote
                                    return plaintext of oneNote
                                end if
                            end repeat
                        end if
                    else
                        repeat with oneNote in (notes of parentFolder)
                            if name of oneNote is noteName then
                                show oneNote
                                return plaintext of oneNote
                            end if
                        end repeat
                    end if
                end if
            end try
        end repeat
    end tell
    return ""
end run
"""
    try:
        result = _run_osascript_file(script, [mode, name, parent], timeout=45)
    except subprocess.TimeoutExpired:
        return False, "메모 앱 응답 시간 초과.", ""
    except Exception as e:
        return False, f"메모 열기 오류: {e}", ""
    if result.returncode != 0:
        err = (result.stderr or result.stdout or "").strip()
        return False, f"메모 열기 실패: {err or '알 수 없는 오류'}.{_macos_notes_auth_hint(err)}", ""
    body = (result.stdout or "").strip()
    label = parent + "/" + name if parent else name
    return True, f"메모「거래처」에서 '{label}' 노트를 열었습니다.", body


def open_macos_notes_folder(
    client_name, dart_api_key, df_integrated=None, address=None
) -> dict:
    empty = {
        "ok": False,
        "msg": "",
        "created": False,
        "matched_name": "",
        "body": "",
        "kind": "",
    }
    if not client_name or client_name == "전체 거래처":
        empty["msg"] = "사이드바에서 특정 거래처를 선택한 뒤 다시 시도해 주세요."
        return empty

    if not _is_local_macos():
        empty["msg"] = (
            "macOS 메모 연동은 **맥에서 로컬 실행**할 때만 동작합니다. "
            "바탕화면의 **dashboard_Local** 바로가기로 실행하세요."
        )
        return empty

    items, list_err = list_macos_client_notes()
    if list_err and not items:
        empty["msg"] = list_err
        return empty

    match = match_macos_client_note(client_name, items)
    if match:
        ok, msg, body = _show_macos_matched_note(match)
        return {
            "ok": ok,
            "msg": msg,
            "created": False,
            "matched_name": str(match.get("name") or ""),
            "body": body,
            "kind": str(match.get("kind") or ""),
        }

    note_content = _build_client_note_html(
        client_name, dart_api_key, df_integrated=df_integrated, address=address
    )
    body_path = ""
    try:
        with tempfile.NamedTemporaryFile(
            mode="w", suffix=".html", prefix="dash_note_", delete=False, encoding="utf-8"
        ) as body_file:
            body_file.write(note_content.strip())
            body_path = body_file.name

        applescript = """
on run argv
    set bodyPath to item 1 of argv
    set noteName to item 2 of argv
    set noteBody to do shell script "cat " & quoted form of bodyPath

    tell application "Notes"
        activate
        set targetFolderName to "거래처"
        set targetAcc to missing value

        repeat with acc in accounts
            try
                if exists folder targetFolderName of acc then
                    set targetAcc to acc
                    exit repeat
                end if
            end try
        end repeat
        if targetAcc is missing value then
            repeat with acc in accounts
                if name of acc is "iCloud" then
                    set targetAcc to acc
                    exit repeat
                end if
            end repeat
        end if
        if targetAcc is missing value then set targetAcc to first account

        if not (exists folder targetFolderName of targetAcc) then
            make new folder at targetAcc with properties {name:targetFolderName}
        end if

        set parentFolder to folder targetFolderName of targetAcc
        set newNote to make new note at parentFolder with properties {body:noteBody}
        show newNote
        return plaintext of newNote
    end tell
end run
"""
        result = _run_osascript_file(applescript, [body_path, str(client_name)], timeout=45)
        if result.returncode == 0:
            st.session_state.pop("_macos_notes_index", None)
            return {
                "ok": True,
                "msg": f"같은 이름의 노트가 없어 '{client_name}' 노트를 새로 만들었습니다.",
                "created": True,
                "matched_name": str(client_name),
                "body": (result.stdout or "").strip(),
                "kind": "NOTE",
            }
        err = (result.stderr or result.stdout or "").strip()
        empty["msg"] = f"메모 연동 실패: {err or '알 수 없는 오류'}.{_macos_notes_auth_hint(err)}"
        return empty
    except subprocess.TimeoutExpired:
        empty["msg"] = "메모 앱 응답 시간 초과. Notes가 실행 중인지 확인해 주세요."
        return empty
    except Exception as e:
        empty["msg"] = f"메모 연동 오류: {e}"
        return empty
    finally:
        if body_path:
            try:
                os.unlink(body_path)
            except Exception:
                pass
@st.cache_data(show_spinner=False, max_entries=256)
def create_stacked_bar_chart(pivot_df, title_text="", y_suffix="", y_format=",.0f"):
    fig = go.Figure()
    sorted_years = sorted(pivot_df.columns, key=lambda x: str(x))
    
    color_map = {
        '2020': '#0052CC',
        '2021': '#4C9AFF',
        '2022': '#FF2B2B',
        '2023': '#FF9999',
        '2024': '#00B894',
        '2025': '#55E6A5',
        '2026': '#FF9F1A',
        # 월×주 비교용
        '1주': '#93C5FD',
        '2주': '#34D399',
        '3주': '#FBBF24',
        '4주': '#F472B6',
    }
    for yr in sorted_years:
        col_name = str(yr)
        color = color_map.get(col_name, None)
        fig.add_trace(
            go.Bar(
                x=pivot_df.index,
                y=pivot_df[yr],
                name=col_name,
                marker_color=color,
                hovertemplate=f"%{{x}} ({col_name}): %{{y:{y_format}}}{y_suffix}<extra></extra>"
            )
        )
    layout_args = dict(
        barmode='stack',
        xaxis=dict(title=None, tickangle=0),
        yaxis=dict(title=None, gridcolor='#E2E8F0'),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=-0.25,
            xanchor="center",
            x=0.5
        ),
        margin=dict(l=10, r=10, t=10, b=40), 
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(0,0,0,0)',
        height=420
    )
    
    if title_text:
        layout_args['title'] = dict(text=title_text, font=dict(size=14, color="#334155"))
        layout_args['margin']['t'] = 40
        
    fig.update_layout(**layout_args)
    return fig
@st.cache_data(show_spinner=False, max_entries=256)
def create_grouped_bar_chart(pivot_df, title_text="", y_suffix="", y_format=",.0f"):
    """월별 × 연도 비교용 그룹 막대그래프 (스택 아님). 블루 톤으로 통일."""
    fig = go.Figure()
    sorted_years = sorted(pivot_df.columns, key=lambda x: str(x))
    # 연도별 블루 스케일 (연한 하늘→진한 네이비) — 표 Blues 그라데이션과 톤 맞춤
    _blue_scale = [
        "#DBEAFE", "#BFDBFE", "#93C5FD", "#60A5FA",
        "#3B82F6", "#2563EB", "#1D4ED8", "#1E3A8A",
    ]
    color_map = {
        str(yr): _blue_scale[i % len(_blue_scale)]
        for i, yr in enumerate(sorted_years)
    }
    for yr in sorted_years:
        col_name = str(yr)
        fig.add_trace(
            go.Bar(
                x=pivot_df.index,
                y=pivot_df[yr],
                name=col_name,
                marker_color=color_map.get(col_name),
                hovertemplate=f"%{{x}} ({col_name}): %{{y:{y_format}}}{y_suffix}<extra></extra>",
            )
        )
    layout_args = dict(
        barmode="group",
        xaxis=dict(title=None, tickangle=0),
        yaxis=dict(title=None, gridcolor="#E2E8F0"),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=-0.25,
            xanchor="center",
            x=0.5,
        ),
        margin=dict(l=10, r=10, t=10, b=40),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        height=420,
    )
    if title_text:
        layout_args["title"] = dict(text=title_text, font=dict(size=14, color="#334155"))
        layout_args["margin"]["t"] = 40
    fig.update_layout(**layout_args)
    return fig
@st.cache_data
def cached_client_item_qty_pivot_two_years(df_client_filtered, col_keys_tuple):
    """거래처 품목×년월 출고량 — col_keys 순서 그대로 (당월→과거 역순)."""
    if df_client_filtered is None or df_client_filtered.empty:
        return pd.DataFrame()
    cols = [str(c) for c in (col_keys_tuple or ()) if c]
    if not cols:
        return pd.DataFrame()
    raw = df_client_filtered.pivot_table(
        index="품목명", columns="연도월_정렬", values="출고량", aggfunc="sum"
    ).fillna(0)
    data = {key: (raw[key] if key in raw.columns else 0) for key in cols}
    out = pd.DataFrame(data, index=raw.index)
    out = out.reindex(columns=cols, fill_value=0)
    out = out.loc[(out.fillna(0) != 0).any(axis=1)]
    return out


def _client_item_sales_pivot_two_years_compute(df_client_filtered, col_keys_tuple):
    """거래처 품목×년월 매출(만원, 부가세 별도) — col_keys 순서 (당월→과거 역순). tab2 전용."""
    if df_client_filtered is None or df_client_filtered.empty:
        return pd.DataFrame()
    cols = [str(c) for c in (col_keys_tuple or ()) if c]
    if not cols:
        return pd.DataFrame()
    raw = df_client_filtered.pivot_table(
        index="품목명", columns="연도월_정렬", values="매출액", aggfunc="sum"
    ).fillna(0)
    data = {key: (raw[key] if key in raw.columns else 0) for key in cols}
    out = pd.DataFrame(data, index=raw.index)
    out = out.reindex(columns=cols, fill_value=0) / 10000
    out = out.loc[(out.fillna(0) != 0).any(axis=1)]
    return out


@st.cache_data
def cached_client_item_sales_pivot_two_years(df_client_filtered, col_keys_tuple):
    return _client_item_sales_pivot_two_years_compute(df_client_filtered, col_keys_tuple)


@st.cache_data
def cached_get_yearly_monthly_qty_pivot(data_df, all_months, years):
    """월 × 연도 출고량 합계 (전년·당해 비교용). years 순서 유지."""
    yrs = [str(y) for y in years if y]
    # 중복 제거하되 호출 측 순서 유지
    seen = set()
    yrs_ordered = []
    for y in yrs:
        if y not in seen:
            seen.add(y)
            yrs_ordered.append(y)
    if data_df is None or data_df.empty or not yrs_ordered:
        return pd.DataFrame(0, index=all_months, columns=yrs_ordered)
    pvt = data_df.pivot_table(
        index="월", columns="연도", values="출고량", aggfunc="sum"
    ).fillna(0)
    pvt = pvt.reindex(index=all_months, fill_value=0)
    pvt = pvt.reindex(columns=yrs_ordered, fill_value=0)
    pvt.columns = [str(c) for c in pvt.columns]
    return pvt


def _tab2_year_item_share_series(df_client_filtered, cur_y):
    """당해 년평균(월평균) 매출 기준 품목 비중. DataFrame 해시 없이 호출용."""
    if df_client_filtered is None or df_client_filtered.empty or not cur_y:
        return None
    if "매출액" not in df_client_filtered.columns:
        return None
    df_cy = df_client_filtered[df_client_filtered["연도"].astype(str) == str(cur_y)]
    if df_cy.empty:
        return None
    m_pvt = df_cy.pivot_table(
        index="품목명", columns="월", values="매출액", aggfunc="sum"
    ).fillna(0)
    yr_avg = m_pvt.mean(axis=1)
    yr_avg = yr_avg[yr_avg > 0]
    if yr_avg.empty:
        return None
    return (yr_avg / yr_avg.sum() * 100).sort_values(ascending=False)


def create_item_share_hbar(share_series, title_text="당해 년평균 품목별 출고 비중"):
    """품목 비중(%) 가로 막대 — Blues 톤 (tab2 비교용)."""
    s = share_series.dropna().astype(float)
    s = s[s > 0].sort_values(ascending=True)
    if s.empty:
        return None
    colors = [
        f"rgb({int(30 + 180 * (1 - i / max(len(s) - 1, 1)))},"
        f"{int(58 + 150 * (1 - i / max(len(s) - 1, 1)))},"
        f"{int(138 + 100 * (1 - i / max(len(s) - 1, 1)))})"
        for i in range(len(s))
    ]
    fig = go.Figure(
        go.Bar(
            x=s.values,
            y=s.index.astype(str),
            orientation="h",
            marker=dict(color=colors, line=dict(width=0)),
            text=[f"{v:.1f}%" for v in s.values],
            textposition="outside",
            cliponaxis=False,
            hovertemplate="%{y}: %{x:.1f}%<extra></extra>",
        )
    )
    fig.update_layout(
        title=dict(text=title_text, font=dict(size=14, color="#1E3A8A")),
        xaxis=dict(
            title=None,
            ticksuffix="%",
            range=[0, max(s.values) * 1.25 if len(s) else 1],
            gridcolor="#E2E8F0",
            zeroline=False,
        ),
        yaxis=dict(title=None, automargin=True),
        margin=dict(l=10, r=40, t=40, b=20),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        height=max(280, 28 * len(s) + 80),
        showlegend=False,
    )
    return fig
# ==========================================
# 3. 데이터 로딩 & 메모리 캐싱 (최적화) - Error 무시(on_bad_lines) 적용
# ==========================================
_ADDR_NAME_KEYS = frozenset(
    {"거래처명", "거래처", "사업체명", "업체명", "고객명", "회사명", "사업장명", "이름"}
)
_ADDR_ADDR_KEYS = frozenset(
    {"사업장주소", "도로명주소", "상세주소", "주소", "소재지", "회사주소"}
)


def _compact_addr_header(label: str) -> str:
    t = str(label or "").strip().replace(" ", "").replace("\n", "")
    # 엑셀/CSV 잔여 특수공백
    t = t.replace("\u00a0", "").replace("\u200b", "")
    if t.lower().startswith("unnamed"):
        return ""
    return t


def _is_blank_address_value(val) -> bool:
    s = str(val or "").strip().lower()
    if not s or s in ("nan", "none", "nat", "-", "--", "- -"):
        return True
    if re.fullmatch(r"[-\s]+", s):
        return True
    return False


def _header_looks_like_code(compact: str) -> bool:
    c = str(compact or "")
    if not c:
        return True
    if c in ("사업체코드", "거래처코드", "코드", "번호", "no", "No", "NO"):
        return True
    if c.endswith("코드"):
        return True
    if c.endswith("번호") and "전화" not in c and "사업자" not in c and "팩스" not in c:
        return True
    return False


def _header_looks_like_name(compact: str) -> bool:
    if not compact or _header_looks_like_code(compact):
        return False
    if compact in _ADDR_NAME_KEYS or compact in ("이름", "회사명", "사업장명", "고객"):
        return True
    # 거래처구분·거래처유형 등은 제외
    if compact.startswith("거래처") and compact != "거래처" and compact != "거래처명":
        return False
    return False


def _header_looks_like_address(compact: str) -> bool:
    if not compact or _header_looks_like_code(compact):
        return False
    if compact in _ADDR_ADDR_KEYS:
        return True
    # 회사주소·고객주소 등. 주소구분·주소유형 제외
    if compact.endswith("주소") and "구분" not in compact and "유형" not in compact:
        return True
    return False


def _cell_looks_like_address(val) -> bool:
    s = str(val or "").strip()
    if _is_blank_address_value(s):
        return False
    if re.search(r"(시|도|군|구|로|길|읍|면|동|가)\s*\d*", s):
        return True
    if re.search(r"(특별시|광역시|특별자치)", s):
        return True
    return False


def _cell_looks_like_code(val) -> bool:
    s = str(val or "").strip()
    if not s or s.lower() in ("nan", "none"):
        return False
    return bool(re.fullmatch(r"\d{3,8}", s))


def _pick_address_book_columns(columns, sample_df: pd.DataFrame | None = None):
    """주소록/사업체원본에서 (거래처명열, 주소열)을 고른다.

    ERP·엑셀 원본은 앞열이 코드이거나 제목행이 있어 0·1열만 쓰면
    코드→상호로 매핑되어 영신방재·가스코아산(대창) 주소가 전부 안 나온다.
    """
    cols = list(columns)
    if len(cols) < 2:
        return None, None

    labels = [(_compact_addr_header(c), c) for c in cols]

    def _find_name():
        for cand in ("거래처명", "거래처", "사업체명", "업체명", "고객명", "회사명", "사업장명", "이름"):
            for compact, orig in labels:
                if compact == cand:
                    return orig
        for compact, orig in labels:
            if _header_looks_like_name(compact):
                return orig
        return None

    def _find_addr():
        for cand in ("사업장주소", "도로명주소", "상세주소", "주소", "소재지", "회사주소"):
            for compact, orig in labels:
                if compact == cand:
                    return orig
        for compact, orig in labels:
            if _header_looks_like_address(compact):
                return orig
        return None

    k_col = _find_name()
    v_col = _find_addr()
    if k_col is not None and v_col is not None and k_col != v_col:
        return k_col, v_col

    # 헤더 이름만으로 못 고르면 샘플 값으로 점수 (코드열·전화번호열 회피)
    if sample_df is not None and not sample_df.empty:
        probe = sample_df.head(80)
        best_k, best_v, best_score = None, None, -1.0
        for kc in cols:
            ks = probe[kc].astype(str)
            code_ratio = float(ks.map(_cell_looks_like_code).mean()) if len(ks) else 1.0
            if code_ratio > 0.5:
                continue
            compact_k = _compact_addr_header(kc)
            if _header_looks_like_code(compact_k) or _header_looks_like_address(compact_k):
                continue
            for vc in cols:
                if vc == kc:
                    continue
                vs = probe[vc].astype(str)
                addr_ratio = float(vs.map(_cell_looks_like_address).mean()) if len(vs) else 0.0
                if addr_ratio < 0.2:
                    continue
                score = addr_ratio * 2.0 - code_ratio
                if _header_looks_like_name(compact_k):
                    score += 0.5
                if _header_looks_like_address(_compact_addr_header(vc)):
                    score += 0.5
                if score > best_score:
                    best_score, best_k, best_v = score, kc, vc
        if best_k is not None and best_v is not None:
            return best_k, best_v

    # 단순 2열: 첫 열이 코드처럼 보이면 1·2열 사용
    c0 = _compact_addr_header(cols[0])
    if _header_looks_like_code(c0) and len(cols) >= 3:
        return cols[1], cols[2]
    return cols[0], cols[1]


def _normalize_client_name_for_address(s) -> str:
    """주소 매칭용 거래처명 정규화 (NFC·공백·법인·전각괄호)."""
    t = unicodedata.normalize("NFC", str(s or "")).strip()
    t = (
        t.replace("(주)", "")
        .replace("㈜", "")
        .replace("주식회사", "")
        .replace("(유)", "")
        .replace("（", "(")
        .replace("）", ")")
        .replace("\u00a0", "")
        .replace("\u200b", "")
    )
    return "".join(t.split())


def _find_address_header_row(df_no_header: pd.DataFrame, max_scan: int = 20) -> int | None:
    """제목행이 있는 엑셀/CSV에서 사업체명·주소 헤더 행을 찾는다."""
    if df_no_header is None or df_no_header.empty:
        return None
    limit = min(int(max_scan), len(df_no_header))
    for i in range(limit):
        cells = {
            _compact_addr_header(x)
            for x in df_no_header.iloc[i].tolist()
            if str(x).strip() and str(x).strip().lower() != "nan"
        }
        if cells & _ADDR_NAME_KEYS and cells & _ADDR_ADDR_KEYS:
            return i
    return None


def _find_address_header_in_text(text: str, max_scan: int = 30) -> int | None:
    """CSV 텍스트에서 헤더 행을 찾는다.

    제목행(열 1개) 뒤에 본문 헤더가 오면 pandas on_bad_lines=skip 이
    헤더·데이터 행을 버려 가스코아산(대창) 등이 통째로 빠진다.
    줄 단위 csv 스캔으로 헤더 위치를 먼저 잡는다.
    """
    import csv as _csv

    if not text:
        return None
    lines = text.splitlines()
    limit = min(int(max_scan), len(lines))
    for i in range(limit):
        line = lines[i]
        if not str(line).strip():
            continue
        try:
            row = next(_csv.reader([line]))
        except Exception:
            continue
        cells = {
            _compact_addr_header(x)
            for x in row
            if str(x).strip() and str(x).strip().lower() != "nan"
        }
        if cells & _ADDR_NAME_KEYS and cells & _ADDR_ADDR_KEYS:
            return i
    return None


def _decode_address_csv_text(raw: bytes) -> tuple[str | None, str | None]:
    """주소 CSV 바이트 → (text, encoding). UTF-16·cp949·utf-8 순."""
    if not raw:
        return None, None
    # UTF-16 BOM
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        for enc in ("utf-16", "utf-16-le", "utf-16-be"):
            try:
                return raw.decode(enc), enc
            except UnicodeDecodeError:
                continue
    # UTF-8 BOM
    if raw[:3] == b"\xef\xbb\xbf":
        try:
            return raw.decode("utf-8-sig"), "utf-8-sig"
        except UnicodeDecodeError:
            pass
    for enc in ("utf-8-sig", "cp949", "euc-kr", "utf-8"):
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return None, None


def _dataframe_from_address_bytes(address_bytes) -> pd.DataFrame:
    """CSV 또는 엑셀 사업체원본 → DataFrame. 헤더 행을 자동 탐색한다."""
    raw = bytes(address_bytes or b"")
    if not raw:
        return pd.DataFrame()

    # xlsx / xlsm (zip)
    if raw[:2] == b"PK":
        try:
            probe = pd.read_excel(io.BytesIO(raw), header=None, dtype=object)
        except Exception:
            return pd.DataFrame()
        hdr = _find_address_header_row(probe)
        if hdr is None:
            try:
                return pd.read_excel(io.BytesIO(raw), dtype=object)
            except Exception:
                return pd.DataFrame()
        try:
            return pd.read_excel(io.BytesIO(raw), header=hdr, dtype=object)
        except Exception:
            return pd.DataFrame()

    # 구형 xls
    if raw[:8] == b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1":
        try:
            probe = pd.read_excel(io.BytesIO(raw), header=None, dtype=object, engine="xlrd")
            hdr = _find_address_header_row(probe)
            if hdr is None:
                return pd.read_excel(io.BytesIO(raw), dtype=object, engine="xlrd")
            return pd.read_excel(io.BytesIO(raw), header=hdr, dtype=object, engine="xlrd")
        except Exception:
            return pd.DataFrame()

    # CSV — 제목행이 있어도 헤더를 줄 단위로 먼저 찾고, 그 행부터 읽는다.
    # pandas 기본 skip_blank_lines=True 면 header=N 인덱스가 빈 줄만큼 밀려
    # 데이터 행이 헤더로 잡히는 문제가 있다 → 헤더 줄부터 잘라 header=0 으로 읽는다.
    text, enc = _decode_address_csv_text(raw)
    if text is None or enc is None:
        return pd.DataFrame()
    hdr = _find_address_header_in_text(text)
    try:
        if hdr is None:
            return pd.read_csv(
                io.BytesIO(raw),
                encoding=enc,
                on_bad_lines="skip",
                engine="python",
                dtype=object,
            )
        sliced = "\n".join(text.splitlines()[hdr:])
        return pd.read_csv(
            io.StringIO(sliced),
            on_bad_lines="skip",
            engine="python",
            dtype=object,
        )
    except Exception:
        return pd.DataFrame()


def _address_dict_from_dataframe(temp_addr: pd.DataFrame) -> dict:
    if temp_addr is None or temp_addr.empty or len(temp_addr.columns) < 2:
        return {}
    k_col, v_col = _pick_address_book_columns(temp_addr.columns, temp_addr)
    if k_col is None or v_col is None:
        return {}
    out = _address_dict_from_dataframe_forced(temp_addr, k_col, v_col)

    # 코드→상호로 잘못 잡히면(키가 숫자·값이 주소가 아님) 내용 점수로 다시 고른다
    if out:
        addr_vals = sum(1 for v in out.values() if _cell_looks_like_address(v))
        if addr_vals < max(1, int(len(out) * 0.25)):
            # 이름 헤더 매칭을 무시하고 샘플 점수만 쓰도록 임시로 헤더를 Unnamed 취급하지 않음
            scored_k, scored_v = None, None
            probe = temp_addr.head(80)
            best = -1.0
            for kc in temp_addr.columns:
                ks = probe[kc].astype(str)
                if float(ks.map(_cell_looks_like_code).mean()) > 0.5:
                    continue
                if _header_looks_like_address(_compact_addr_header(kc)):
                    continue
                for vc in temp_addr.columns:
                    if vc == kc:
                        continue
                    ar = float(probe[vc].astype(str).map(_cell_looks_like_address).mean())
                    if ar < 0.25:
                        continue
                    if ar > best:
                        best, scored_k, scored_v = ar, kc, vc
            if scored_k and scored_v and (scored_k, scored_v) != (k_col, v_col):
                alt = _address_dict_from_dataframe_forced(temp_addr, scored_k, scored_v)
                if len(alt) >= max(3, len(out) // 2):
                    return alt
    return out


def _address_dict_from_dataframe_forced(temp_addr: pd.DataFrame, k_col, v_col) -> dict:
    work = temp_addr.dropna(subset=[k_col]).copy()
    out = {}
    for k, v in zip(
        work[k_col].astype(str).map(lambda x: unicodedata.normalize("NFC", x).strip()),
        work[v_col].astype(str).str.strip(),
    ):
        if not k or k.lower() in ("nan", "none") or _cell_looks_like_code(k):
            continue
        if _is_blank_address_value(v):
            continue
        # 전화·팩스 열을 주소로 오인한 경우 제외
        if re.fullmatch(r"[\d\-+()\s]{7,}", v):
            continue
        out.setdefault(k, v)
    return out


@st.cache_data(show_spinner="주소록을 읽어오는 중입니다...")
def load_address_file(address_bytes):
    """거래처 주소록 CSV(uproad/주소.csv) 로드.

    제목행·빈 열·코드열이 있어도 사업체명→주소로 맞춘다.
    """
    if not address_bytes:
        return {}
    try:
        df = _dataframe_from_address_bytes(address_bytes)
        return _address_dict_from_dataframe(df)
    except Exception:
        return {}


def resolve_client_address(client_name, addr_dict):
    """거래처명 → 주소. 정확 일치 후 공백/법인표기·NFC 완화 매칭."""
    if not client_name or client_name == "전체 거래처" or not addr_dict:
        return None
    name = unicodedata.normalize("NFC", str(client_name)).strip()
    # 보이지 않는 제어문자 제거 (복붙·엑셀 잔여)
    name = "".join(
        ch for ch in name if unicodedata.category(ch) not in ("Cf", "Cc")
    ).strip()
    if name in addr_dict:
        return addr_dict[name]
    n = _normalize_client_name_for_address(name)
    if not n:
        return None
    # 정규화 키 인덱스
    norm_hits = []
    for k, v in addr_dict.items():
        kn = _normalize_client_name_for_address(k)
        if kn == n:
            return v
        if kn and (n in kn or kn in n) and len(n) >= 2:
            norm_hits.append((k, v, kn))
    # 유일 부분일치만 허용 (영신방재 ↔ 영신방재주식회사 등)
    if len(norm_hits) == 1:
        return norm_hits[0][1]
    if len(norm_hits) > 1:
        # 더 짧은 쪽·완전 포함 우선
        exactish = [h for h in norm_hits if h[2] == n or h[2].startswith(n) or n.startswith(h[2])]
        if len(exactish) == 1:
            return exactish[0][1]
        exactish.sort(key=lambda h: abs(len(h[2]) - len(n)))
        if exactish and abs(len(exactish[0][2]) - len(n)) <= 2:
            return exactish[0][1]
    return None


def clear_address_runtime_caches() -> None:
    """주소록 파싱 캐시를 버려 새로 올린/불러온 CSV가 바로 반영되게 한다."""
    try:
        load_address_file.clear()
    except Exception:
        pass


def merge_address_dicts(*dicts) -> dict:
    """여러 주소록을 합친다. 앞에 있는 출처가 우선, 비어 있는 키만 뒤로 채운다."""
    out = {}
    for d in dicts:
        if not d:
            continue
        for k, v in d.items():
            key = unicodedata.normalize("NFC", str(k or "")).strip()
            val = str(v or "").strip()
            if not key or not val or val.lower() in ("nan", "none"):
                continue
            if key not in out:
                out[key] = val
    return out


def _read_address_bytes_from_path(path: str):
    if not path or not os.path.isfile(path):
        return None
    try:
        with open(path, "rb") as f:
            raw = f.read()
        return raw or None
    except OSError:
        return None


def _normalized_address_csv_bytes(addr_map: dict) -> bytes:
    """파싱된 주소 dict → 표준 거래처,주소 CSV (utf-8-sig)."""
    buf = io.StringIO()
    buf.write("거래처,주소\n")
    for k, v in (addr_map or {}).items():
        key = str(k or "").replace('"', '""').strip()
        val = str(v or "").replace('"', '""').strip()
        if not key or _is_blank_address_value(val):
            continue
        buf.write(f'"{key}","{val}"\n')
    return buf.getvalue().encode("utf-8-sig")


def _list_local_address_source_paths(cache_dir: str = CACHE_DIR) -> list:
    """캐시·uproad·폴더에서 주소/사업체 원본 후보 경로."""
    names = (
        "주소.csv",
        "주소.xlsx",
        "주소.xls",
        "사업체.csv",
        "사업체.xlsx",
        "사업체목록.xlsx",
        "거래처주소.csv",
        "거래처주소.xlsx",
    )
    out = []
    seen = set()

    def _add(path: str):
        if not path or not os.path.isfile(path):
            return
        ap = os.path.abspath(path)
        if ap in seen:
            return
        seen.add(ap)
        out.append(ap)

    if cache_dir:
        for n in ("address.csv", "address.xlsx", "address.xls"):
            _add(os.path.join(cache_dir, n))
    try:
        from drive_autoload import resolve_local_uproad_dir as _addr_uproad

        up = _addr_uproad()
        if up and os.path.isdir(up):
            for n in names:
                _add(os.path.join(up, n))
            # uproad 안 이름에 '주소'·'사업체' 들어간 xlsx/csv 추가
            try:
                for fn in os.listdir(up):
                    low = fn.lower()
                    if not (low.endswith(".csv") or low.endswith(".xlsx") or low.endswith(".xls")):
                        continue
                    if ("주소" in fn) or ("사업체" in fn) or ("address" in low):
                        _add(os.path.join(up, fn))
            except OSError:
                pass
    except Exception:
        pass
    for n in names:
        _add(n)
    return out


def load_merged_address_dict(primary_bytes, cache_dir: str = CACHE_DIR) -> dict:
    """캐시 주소록 + 로컬 uproad 사업체/주소 원본을 합쳐 누락을 채운다.

    원본 엑셀에 가스코아산(대창) 주소가 있으면 CSV 캐시가 비어도 채운다.
    """
    parts = []
    if primary_bytes:
        parts.append(load_address_file(primary_bytes))
    for path in _list_local_address_source_paths(cache_dir):
        raw = _read_address_bytes_from_path(path)
        if not raw or raw == primary_bytes:
            continue
        parts.append(load_address_file(raw))
    return merge_address_dicts(*parts)


_TAB2_EXTRA_SITES_FILE = os.path.join(CACHE_DIR, "client_extra_sites.json")


def _tab2_load_extra_sites() -> dict:
    """거래처별 추가 사업장. {부모거래처: [{name, addr}, ...]} — tab2·tab6 전용."""
    path = _TAB2_EXTRA_SITES_FILE
    try:
        if not os.path.isfile(path):
            return {}
        with open(path, encoding="utf-8") as f:
            raw = json.load(f)
    except Exception:
        return {}
    if not isinstance(raw, dict):
        return {}
    out = {}
    for parent, rows in raw.items():
        p = str(parent or "").strip()
        if not p or not isinstance(rows, list):
            continue
        cleaned = []
        seen = set()
        for r in rows:
            if not isinstance(r, dict):
                continue
            name = str(r.get("name") or "").strip()
            addr = str(r.get("addr") or r.get("주소") or "").strip()
            if not name or not addr or name in seen:
                continue
            seen.add(name)
            cleaned.append({"name": name, "addr": addr})
        if cleaned:
            out[p] = cleaned
    return out


def _tab2_save_extra_sites(data: dict) -> None:
    os.makedirs(os.path.dirname(_TAB2_EXTRA_SITES_FILE) or ".", exist_ok=True)
    with open(_TAB2_EXTRA_SITES_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def _tab2_extra_sites_for(parent: str) -> list:
    p = str(parent or "").strip()
    if not p or p == "전체 거래처":
        return []
    return list(_tab2_load_extra_sites().get(p) or [])


def _tab2_add_extra_site(parent: str, name: str, addr: str) -> str:
    p = str(parent or "").strip()
    n = str(name or "").strip()
    a = str(addr or "").strip()
    if not p or p == "전체 거래처":
        return "거래처를 먼저 선택하세요."
    if not n:
        return "사업장 이름을 입력하세요. 예: 라쿨1사업장"
    if not a:
        return "주소를 입력하세요."
    data = _tab2_load_extra_sites()
    rows = list(data.get(p) or [])
    for i, r in enumerate(rows):
        if r.get("name") == n:
            rows[i] = {"name": n, "addr": a}
            break
    else:
        rows.append({"name": n, "addr": a})
    data[p] = rows
    _tab2_save_extra_sites(data)
    return ""


def _tab2_delete_extra_site(parent: str, name: str) -> None:
    p = str(parent or "").strip()
    n = str(name or "").strip()
    data = _tab2_load_extra_sites()
    rows = [r for r in (data.get(p) or []) if r.get("name") != n]
    if rows:
        data[p] = rows
    else:
        data.pop(p, None)
    _tab2_save_extra_sites(data)


def _tab2_apply_extra_site(parent: str) -> None:
    name = str(st.session_state.get(f"tab2_xname_{parent}") or "").strip()
    addr = str(st.session_state.get(f"tab2_xaddr_{parent}") or "").strip()
    err = _tab2_add_extra_site(parent, name, addr)
    st.session_state["tab2_xmsg"] = err or "추가 주소를 적용했습니다. 카카오맵에서 조회하면 핀이 생깁니다."
    st.session_state["tab2_xerr"] = bool(err)
    if not err:
        st.session_state[f"tab2_xname_{parent}"] = ""
        st.session_state[f"tab2_xaddr_{parent}"] = ""


def _tab2_on_delete_extra_site(parent: str, name: str) -> None:
    _tab2_delete_extra_site(parent, name)
    st.session_state["tab2_xmsg"] = "추가 주소를 지웠습니다."
    st.session_state["tab2_xerr"] = False


def _tab2_toggle_corp_info() -> None:
    st.session_state.show_corp_info = not bool(st.session_state.get("show_corp_info"))


def _tab2_refresh_corp() -> None:
    get_company_info_hybrid.clear()
    list_dart_audit_reports.clear()
    parse_dart_audit_report_summary.clear()
    try:
        fetch_factory_registry.clear()
    except Exception:
        pass
    try:
        _make_opendart_reader.clear()
    except Exception:
        pass
    st.session_state.pop("_opendart_last_error", None)
    st.session_state.pop("_tab2_corp_memo", None)
    st.session_state.pop("_tab2_factory_memo", None)
    st.session_state.pop("_tab2_force_audit_parse", None)
    _api_clear_soft_block("dart_is_blocked", "factory_is_blocked")


def _tab2_force_audit_parse() -> None:
    st.session_state["_tab2_force_audit_parse"] = True


def _tab2_extra_widget_key(prefix: str, parent: str, name: str) -> str:
    h = hashlib.md5(f"{parent}::{name}".encode("utf-8")).hexdigest()[:12]
    return f"{prefix}_{h}"


def _tab2_extra_del_btn_css() -> None:
    """추가 주소 옆 × — 항상 보이게·눌러지게 (거래처분석·카카오맵만)."""
    st.markdown(
        """
        <style>
        div[class*="st-key-tab2_xdel_"] button,
        div[class*="st-key-tab6_xdel_"] button {
            min-width: 2rem !important;
            width: 2rem !important;
            height: 2rem !important;
            padding: 0 !important;
            background: #FFFFFF !important;
            color: #B91C1C !important;
            border: 1px solid #FECACA !important;
            border-radius: 8px !important;
            font-size: 1.05rem !important;
            font-weight: 800 !important;
            opacity: 1 !important;
            pointer-events: auto !important;
            cursor: pointer !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _tab2_extra_site_row(parent: str, name: str, addr: str, *, key_prefix: str) -> None:
    """추가 사업장 한 줄 — 카카오맵 버튼 폭 안에서 주소 옆 ×."""
    lab, btn = st.columns([4.0, 0.7], gap="small")
    with lab:
        st.markdown(
            f"<div class='tab2-kakao-addr' style='color:#1E3A8A;margin-top:6px;'>"
            f"📍 {html.escape(name)} · {html.escape(addr)}</div>",
            unsafe_allow_html=True,
        )
    with btn:
        st.button(
            "×",
            key=_tab2_extra_widget_key(key_prefix, parent, name),
            help="이 추가 주소를 삭제합니다.",
            disabled=False,
            on_click=_tab2_on_delete_extra_site,
            args=(parent, name),
        )


def _tab6_extra_site_options() -> list[str]:
    names = []
    for sites in _tab2_load_extra_sites().values():
        for s in sites:
            if s.get("name"):
                names.append(str(s["name"]))
    return names


@st.fragment
def _render_tab6_addr_book(addr_dict) -> None:
    """카카오맵 선택 주소록. × 삭제는 이 칸만 rerun하고 지도 지오코딩은 안 돌린다."""
    selected = [str(x) for x in (st.session_state.get("map_client_multiselect") or []) if str(x).strip()]
    if not selected:
        return
    _tab2_extra_del_btn_css()
    shown = set()
    for sc in selected:
        raw_a = resolve_client_address(sc, addr_dict)
        clean_a = raw_a if raw_a else "등록된 주소 정보가 없습니다."
        st.markdown(
            f"<div style='background-color:#F1F5F9;padding:8px 12px;border-radius:6px;"
            f"border:1px solid #CBD5E1;margin-top:5px;font-size:13px;color:#334155;'>"
            f"📍 <b>{html.escape(str(sc))}:</b> {html.escape(str(clean_a))}</div>",
            unsafe_allow_html=True,
        )
        for xs in _tab2_extra_sites_for(sc):
            _tab2_extra_site_row(sc, xs["name"], xs["addr"], key_prefix="tab6_xdel")
            shown.add(xs["name"])
    for parent, rows in _tab2_load_extra_sites().items():
        for xs in rows:
            if xs["name"] in selected and xs["name"] not in shown:
                _tab2_extra_site_row(parent, xs["name"], xs["addr"], key_prefix="tab6_xdel")


@st.fragment
def _render_tab2_extra_addr_box(selected_client: str) -> None:
    """거래처분석 — 기본 주소 아래 추가 사업장. 적용·삭제는 이 칸만 rerun."""
    parent = str(selected_client or "").strip()
    if not parent or parent == "전체 거래처":
        return
    st.markdown(
        "<style>.st-key-tab2_extra_box{max-width:100%!important;overflow:hidden;}</style>",
        unsafe_allow_html=True,
    )
    with st.container(key="tab2_extra_box"):
        sites = _tab2_extra_sites_for(parent)
        if sites:
            _tab2_extra_del_btn_css()
            for s in sites:
                _tab2_extra_site_row(parent, s["name"], s["addr"], key_prefix="tab2_xdel")
        _tab2_extra_addr_inputs(parent)


def _tab2_extra_addr_inputs(parent: str) -> None:
    st.text_input(
        "추가 사업장 이름",
        key=f"tab2_xname_{parent}",
        placeholder=f"예: {parent}1사업장",
        label_visibility="collapsed",
    )
    st.text_input(
        "추가 주소",
        key=f"tab2_xaddr_{parent}",
        placeholder="추가할 주소를 입력하세요",
        label_visibility="collapsed",
    )
    st.button(
        "주소 적용",
        key=f"tab2_xapply_{parent}",
        width="stretch",
        type="primary",
        on_click=_tab2_apply_extra_site,
        args=(parent,),
        help="이름과 주소를 저장합니다. 카카오맵 조회 시 핀이 추가됩니다.",
    )
    msg = st.session_state.pop("tab2_xmsg", None)
    if msg:
        (st.warning if st.session_state.pop("tab2_xerr", False) else st.caption)(msg)


def _tab6_extra_map_rows(parent_staff: dict, selected_clients, visible_parents=None) -> list[dict]:
    """선택(또는 부모)에 해당하는 추가 사업장. 담당자는 부모 거래처를 따른다."""
    want = {str(x).strip() for x in (selected_clients or []) if str(x).strip()}
    vis = None if visible_parents is None else {str(x) for x in visible_parents}
    rows = []
    for parent, sites in _tab2_load_extra_sites().items():
        staff = str(parent_staff.get(parent) or "미지정")
        for s in sites:
            name, addr = str(s.get("name") or ""), str(s.get("addr") or "")
            if not name or not addr:
                continue
            if want:
                if parent not in want and name not in want:
                    continue
            elif vis is not None and parent not in vis:
                continue
            elif vis is None and parent not in parent_staff:
                continue
            rows.append({"거래처": name, "담당자": staff, "주소": addr, "parent": parent})
    return rows


_DASH_VAT_INCL = 1.1


def _dash_vat_mode() -> str:
    """전 탭 공통. exclusive=부가세 별도, inclusive=부가세 포함."""
    m = st.session_state.get("dash_vat_mode")
    if m not in ("exclusive", "inclusive"):
        st.session_state["dash_vat_mode"] = "exclusive"
        return "exclusive"
    return m


def _dash_vat_lbl() -> str:
    return "부가세 포함" if _dash_vat_mode() == "inclusive" else "부가세 별도"


def _set_dash_vat_mode(mode: str) -> None:
    """버튼 on_click. 위젯 그리기 전에 모드를 바꿔야 같은 턴에 금액이 바뀐다."""
    if mode in ("exclusive", "inclusive"):
        st.session_state["dash_vat_mode"] = mode


def _sales_vat_mult() -> float:
    """매출 탭(매출액=별도). 포함일 때만 1.1."""
    return _DASH_VAT_INCL if _dash_vat_mode() == "inclusive" else 1.0


def _scale_sales_money(val, skip_cols=()):
    """이미 계산된 별도 금액(원/만원)에 포함 배수만 곱한다. 피벗 재계산 없음."""
    m = _sales_vat_mult()
    if m == 1.0 or val is None:
        return val
    skip = set(skip_cols or ())
    if isinstance(val, pd.DataFrame):
        out = val.copy()
        for c in out.columns:
            if c in skip or c in ("거래처", "구분", "품목명", "담당자", "업종", "순번", "최근매출일", "담당자지정"):
                continue
            if pd.api.types.is_numeric_dtype(out[c]):
                out[c] = out[c] * m
        return out
    if isinstance(val, pd.Series):
        if pd.api.types.is_numeric_dtype(val):
            return val * m
        return val
    try:
        return float(val) * m
    except (TypeError, ValueError):
        return val


def _debt_apply_vat_mode(df, mode: str):
    """채권.csv 숫자는 ERP 합계액(부가세 포함).

    exclusive(부가세 별도)=÷1.1 → 매출액, inclusive(부가세 포함)=원본 → 합계액.
    """
    if df is None or getattr(df, "empty", True):
        return df
    out = df.copy()
    nums = [c for c in out.columns if c not in ("거래처", "구분")]
    if not nums:
        return out
    if str(mode) != "inclusive":
        for c in nums:
            out[c] = pd.to_numeric(out[c], errors="coerce") / 1.1
    return out


def _dash_vat_chip_css() -> None:
    """카카오맵 탭 업데이트 배지와 동일: 13px · padding 6px 12px · 높이 32px."""
    st.markdown(
        """
        <style>
        div[class*="_vat_col"] [data-testid="stVerticalBlock"] { gap: 0 !important; }
        div[class*="_vat_row"] {
          display: flex !important;
          justify-content: flex-end !important;
          align-items: center !important;
          width: 100% !important;
        }
        div[class*="_vat_row"] [data-testid="stHorizontalBlock"] {
          justify-content: flex-end !important;
          align-items: center !important;
          gap: 6px !important;
          flex-wrap: nowrap !important;
          width: 100% !important;
        }
        div[class*="_vat_row"] [data-testid="stHorizontalBlock"] > div,
        div[class*="_vat_row"] [data-testid="column"],
        div[class*="_vat_row"] [data-testid="stElementContainer"],
        div[class*="_vat_row"] [data-testid="element-container"],
        div[class*="_vat_row"] [data-testid="stButton"] {
          width: auto !important;
          flex: 0 0 auto !important;
          display: flex !important;
          align-items: center !important;
          margin: 0 !important;
          padding: 0 !important;
          min-height: 32px !important;
        }
        div[class*="st-key-"][class*="_vat_ex"] button,
        div[class*="st-key-"][class*="_vat_in"] button,
        div[class*="_vat_ex"] button,
        div[class*="_vat_in"] button,
        div[class*="_vat_ex"] [data-testid="stBaseButton-primary"],
        div[class*="_vat_ex"] [data-testid="stBaseButton-secondary"],
        div[class*="_vat_in"] [data-testid="stBaseButton-primary"],
        div[class*="_vat_in"] [data-testid="stBaseButton-secondary"] {
          box-sizing: border-box !important;
          --min-height: 32px !important;
          min-height: 32px !important;
          height: 32px !important;
          max-height: 32px !important;
          min-width: 0 !important;
          padding: 6px 12px !important;
          border-radius: 8px !important;
          border: 1px solid #CBD5E1 !important;
          box-shadow: 0 1px 2px rgba(0,0,0,0.05) !important;
          font-size: 13px !important;
          font-weight: 600 !important;
          line-height: 18px !important;
          margin: 0 !important;
        }
        div[class*="_vat_ex"] button p,
        div[class*="_vat_in"] button p,
        div[class*="_vat_ex"] button span,
        div[class*="_vat_in"] button span,
        div[class*="_vat_ex"] button div,
        div[class*="_vat_in"] button div {
          font-size: 13px !important;
          font-weight: 600 !important;
          line-height: 18px !important;
          margin: 0 !important;
        }
        .dash-vat-upd-badge {
          display: inline-flex !important;
          align-items: center !important;
          box-sizing: border-box !important;
          height: 32px !important;
          padding: 6px 12px !important;
          border-radius: 8px !important;
          border: 1px solid #CBD5E1 !important;
          background: #FFFFFF !important;
          color: #475569 !important;
          font-size: 13px !important;
          font-weight: 600 !important;
          line-height: 18px !important;
          box-shadow: 0 1px 2px rgba(0,0,0,0.05) !important;
          white-space: nowrap !important;
        }
        div[class*="_vat_ex"] [data-testid="stBaseButton-secondary"],
        div[class*="_vat_in"] [data-testid="stBaseButton-secondary"] {
          background: #FFFFFF !important;
          color: #475569 !important;
        }
        div[class*="_vat_ex"] [data-testid="stBaseButton-primary"],
        div[class*="_vat_in"] [data-testid="stBaseButton-primary"] {
          background: #E11D48 !important;
          color: #FFFFFF !important;
          border-color: #E11D48 !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _render_vat_chips(update_str, prefix: str) -> str:
    """부가세 별도/포함 + 업데이트 칩. on_click으로 모드를 먼저 저장한다."""
    _dash_vat_chip_css()
    mode = _dash_vat_mode()
    with st.container(key=f"{prefix}_vat_col"):
        with st.container(
            horizontal=True,
            gap="small",
            vertical_alignment="center",
            key=f"{prefix}_vat_row",
        ):
            st.button(
                "부가세 별도",
                key=f"{prefix}_vat_ex",
                type="primary" if mode == "exclusive" else "secondary",
                width="content",
                on_click=_set_dash_vat_mode,
                args=("exclusive",),
            )
            st.button(
                "부가세 포함",
                key=f"{prefix}_vat_in",
                type="primary" if mode == "inclusive" else "secondary",
                width="content",
                on_click=_set_dash_vat_mode,
                args=("inclusive",),
            )
            st.markdown(
                "<span class='dash-vat-upd-badge'>"
                f"⏱️ 데이터 업데이트: {html.escape(str(update_str))}</span>",
                unsafe_allow_html=True,
            )
    return _dash_vat_mode()


def _drop_debt_noise_rows(df):
    """ERP 내보내기 푸터·합계 행을 제거 (거래처/채권 데이터 오염 방지)."""
    if df.empty or "거래처" not in df.columns:
        return df
    client_raw = df["거래처"].astype(str).str.strip()
    gubun_raw = (
        df["구분"].astype(str).str.strip()
        if "구분" in df.columns
        else pd.Series("", index=df.index)
    )
    noise = (
        client_raw.str.match(r"^\d{4}-\d{2}-\d{2}\s", na=False)
        | gubun_raw.str.contains(r"총매출|총수금|합계|소계", case=False, na=False)
        | client_raw.isin(["", "nan", "None", "NaN"])
    )
    return df.loc[~noise].copy()

# 거래처명이 비어 있는 매출 행용 고정 키 (CSV 저장·재로드 시 NaN으로 깨지지 않음)
EMPTY_CLIENT_LABEL = "(거래처명 없음)"


def _is_valid_client_name(name) -> bool:
    """실거래처명 여부. 빈칸/NaN 마커는 False (이후 EMPTY_CLIENT_LABEL로 치환)."""
    if name is None or (isinstance(name, float) and pd.isna(name)):
        return False
    s = str(name).strip()
    if not s:
        return False
    if s == EMPTY_CLIENT_LABEL:
        return True
    return s.lower() not in {"nan", "none", "nat", "null"}


def _is_mappable_client_name(name) -> bool:
    """담당자 수동 매핑에 쓸 수 있는 거래처명(빈칸·미지정 표기 제외)."""
    if name is None or (isinstance(name, float) and pd.isna(name)):
        return False
    s = str(name).strip()
    if s == EMPTY_CLIENT_LABEL:
        return True
    if not _is_valid_client_name(name):
        return False
    return s not in {"미지정", "-", ".", "없음"} and s.lower() not in {"nan", "none"}


def _normalize_manual_client_key(name) -> str | None:
    """수동 매핑 CSV 키 정규화. 빈/NaN 키 → EMPTY_CLIENT_LABEL."""
    if name is None or (isinstance(name, float) and pd.isna(name)):
        return EMPTY_CLIENT_LABEL
    s = str(name).strip()
    if not s or s.lower() in {"nan", "none", "nat", "null"}:
        return EMPTY_CLIENT_LABEL
    if _is_mappable_client_name(s):
        return s
    return None


def _drop_sales_noise_rows(df):
    """매출 CSV 하단 타임스탬프·이월미수 행 제거(실거래처·빈거래처 매출 무손실)."""
    if df.empty:
        return df
    noise = pd.Series(False, index=df.index)
    if "거래처" in df.columns:
        noise |= df["거래처"].astype(str).str.match(r"^\d{4}-\d{2}-\d{2}\s", na=False)
    if "품목명" in df.columns:
        noise |= df["품목명"].astype(str).str.contains(r"이월\s*미수|\[이월", na=False)
    return df.loc[~noise].copy()
_INVALID_INDUSTRY_STAFF = frozenset(
    {
        "",
        "nan",
        "none",
        "nat",
        "미지정",
        "담당자없음",
        "지정안함",
        "없음",
        "거래종료",
    }
)

# 업종별 상세분석 — 대납·충전소(대납) 계열을 「충전소」로 통합
_INDUSTRY_MERGE_TO_CHARGING = frozenset(
    {
        "대납처",
        "충전소(대납)",
        "충전소대납",
    }
)


def _normalize_industry_label(label) -> str:
    s = str(label or "").strip()
    if s in _INDUSTRY_MERGE_TO_CHARGING:
        return "충전소"
    return s


def _read_industry_csv_bytes(industry_bytes):
    """업체대분류 CSV → DataFrame (encoding 시도)."""
    if not industry_bytes:
        return None
    for enc in ["utf-8-sig", "cp949", "euc-kr", "utf-8"]:
        try:
            temp_ind = pd.read_csv(
                io.BytesIO(industry_bytes),
                encoding=enc,
                on_bad_lines="skip",
                engine="python",
            )
            temp_ind.columns = temp_ind.columns.astype(str).str.strip()
            return temp_ind
        except UnicodeDecodeError:
            continue
        except Exception:
            return None
    return None


@st.cache_data(show_spinner="업종 분류 데이터를 읽어오는 중입니다...")
def load_industry_file(industry_bytes):
    if not industry_bytes:
        return {}
    try:
        temp_ind = _read_industry_csv_bytes(industry_bytes)
        if temp_ind is None or temp_ind.empty:
            return {}
        c_client = next((c for c in temp_ind.columns if "거래처" in c or "상호" in c), None)
        c_ind = next((c for c in temp_ind.columns if "분류" in c or "업종" in c), None)
        if c_client and c_ind:
            temp_ind = temp_ind.dropna(subset=[c_client, c_ind])
            return temp_ind.astype(str).set_index(c_client)[c_ind].to_dict()
    except Exception:
        pass
    return {}


@st.cache_data(show_spinner=False)
def load_industry_staff_map(industry_bytes):
    """업체대분류 CSV의 영업담당자 → {거래처: 담당자}.

    월별 매출(202607 등)에 담당자 열이 없어도 '담당거래처'가 담당자 필터에 잡히도록 함.
    예: 포엠주식회사 → 김혁수
    """
    if not industry_bytes:
        return {}
    try:
        temp_ind = _read_industry_csv_bytes(industry_bytes)
        if temp_ind is None or temp_ind.empty:
            return {}
        c_client = next((c for c in temp_ind.columns if "거래처" in c or "상호" in c), None)
        c_staff = next(
            (
                c
                for c in temp_ind.columns
                if any(k in c for k in ("영업담당", "담당자", "영업사원"))
            ),
            None,
        )
        if not c_client or not c_staff:
            return {}
        out = {}
        for _, row in temp_ind.iterrows():
            client = str(row.get(c_client, "")).strip()
            staff = str(row.get(c_staff, "")).strip() if pd.notna(row.get(c_staff)) else ""
            if not client or client in ("nan", "None"):
                continue
            if not staff or staff.lower() in _INVALID_INDUSTRY_STAFF:
                continue
            out[client] = staff
            # 끝점 없는 표기도 같이 매칭
            bare = client.rstrip(".")
            if bare and bare not in out:
                out[bare] = staff
        return out
    except Exception:
        return {}


def _apply_industry_staff_mapping(df, staff_map: dict | None):
    """매출에서 담당자를 못 찾은(미지정) 행만 업체대분류 영업담당자로 채움. 기존 지정·수동매핑은 보존."""
    if df is None or df.empty or not staff_map:
        return df if df is not None else pd.DataFrame()
    if "거래처" not in df.columns:
        return df
    out = df.copy()
    if "담당자" not in out.columns:
        out["담당자"] = "미지정"
    out["담당자"] = out["담당자"].fillna("미지정").astype(str).str.strip()
    mask = out["담당자"].isin(
        ["미지정", "", "nan", "None", "NaN", "담당자없음", "지정안함", "없음"]
    )
    if not mask.any():
        return out
    mapped = out.loc[mask, "거래처"].astype(str).str.strip().map(staff_map)
    if "거래처_원본" in out.columns:
        mapped_orig = (
            out.loc[mask, "거래처_원본"].astype(str).str.strip().map(staff_map)
        )
        mapped = mapped.where(mapped.notna(), mapped_orig)
    fill_mask = mapped.notna() & mapped.astype(str).str.strip().ne("")
    if fill_mask.any():
        idx = mapped.index[fill_mask]
        out.loc[idx, "담당자"] = mapped.loc[idx].astype(str).str.strip()
    return out
def dedupe_debt_client_gubun(df):
    """동일 거래처·구분은 1행만 유지. 월 합계 절댓값이 큰 행 우선."""
    if df is None or df.empty:
        return df if df is not None else pd.DataFrame()
    if "거래처" not in df.columns or "구분" not in df.columns:
        return df
    out = df.copy()
    out["거래처"] = out["거래처"].astype(str).str.strip()
    out["구분"] = out["구분"].astype(str).str.strip()
    month_cols = [c for c in out.columns if c not in ("거래처", "구분")]
    if month_cols:
        out["_abs_sum"] = out[month_cols].apply(pd.to_numeric, errors="coerce").fillna(0).abs().sum(axis=1)
        out = out.sort_values(["거래처", "구분", "_abs_sum"], ascending=[True, True, False])
        out = out.drop_duplicates(subset=["거래처", "구분"], keep="first")
        out = out.drop(columns=["_abs_sum"])
    else:
        out = out.drop_duplicates(subset=["거래처", "구분"], keep="first")
    return out.reset_index(drop=True)
@st.cache_data(show_spinner=False)
def load_debt_file(debt_bytes):
    if not debt_bytes:
        return pd.DataFrame()
    try:
        for enc in ["utf-8-sig", "cp949", "euc-kr", "utf-8"]:
            try:
                df_direct = pd.read_csv(io.BytesIO(debt_bytes), encoding=enc, on_bad_lines='skip', engine='python')
                df_direct.columns = df_direct.columns.astype(str).str.strip()
                
                # ★ 채권 CSV 파일에 잘못 생성된 빈 껍데기 열(Unnamed) 무조건 제거
                df_direct = df_direct.loc[:, ~df_direct.columns.str.contains('^Unnamed')]
                
                if "거래처" in df_direct.columns and "구분" in df_direct.columns:
                    df_direct = _drop_debt_noise_rows(df_direct)
                    # 💡 거래처 이름 공백 제거로 누락 데이터 완벽 방지
                    df_direct["거래처"] = df_direct["거래처"].replace("", np.nan).ffill().astype(str).str.strip()
                    
                    def map_gubun(val):
                        val_clean = re.sub(r'[^가-힣a-zA-Z0-9]', '', str(val))
                        
                        if not val_clean or val_clean == 'nan': 
                            return "매출"
                            
                        if any(k in val_clean for k in ["이월", "전월", "기초"]): return "이월"
                        if any(k in val_clean for k in ["익월", "다음", "차월"]): return "익월"
                        if any(k in val_clean for k in ["잔액", "미수", "현재", "기말", "잔금"]): return "잔액"
                        if any(k in val_clean for k in ["수금", "입금", "결제", "회수", "대변", "감소"]): return "수금"
                        
                        return "매출"
                    df_direct["구분"] = df_direct["구분"].apply(map_gubun)
                    valid_types = ["익월", "이월", "매출", "수금", "잔액"]
                    df_filtered = df_direct[df_direct["구분"].isin(valid_types)].copy()
                    
                    if not df_filtered.empty:
                        month_cols = [c for c in df_filtered.columns if c not in ["거래처", "구분"]]
                        for m_col in month_cols:
                            df_filtered[m_col] = (
                                pd.to_numeric(
                                    df_filtered[m_col].astype(str).str.replace(r"[^\d.-]", "", regex=True),
                                    errors="coerce"
                                ).fillna(0)
                            )
                        return dedupe_debt_client_gubun(df_filtered)
                break
            except UnicodeDecodeError:
                continue
    except Exception:
        pass
    return pd.DataFrame()


def debt_bytes_fingerprint(debt_bytes) -> str:
    """채권 원본 바이트 지문. 행 수가 같아도 금액이 바뀌면 달라진다."""
    if not debt_bytes:
        return ""
    return hashlib.sha256(bytes(debt_bytes)).hexdigest()


def debt_frame_fingerprint(df) -> tuple:
    """필터 세션표가 옛 데이터를 재사용하지 않도록 내용 지문."""
    if df is None or getattr(df, "empty", True):
        return ("empty",)
    month_cols = [c for c in df.columns if c not in ("거래처", "구분")]
    try:
        if month_cols:
            total = float(
                df[month_cols].apply(pd.to_numeric, errors="coerce").fillna(0).to_numpy().sum()
            )
        else:
            total = 0.0
    except Exception:
        total = 0.0
    n_clients = int(df["거래처"].nunique()) if "거래처" in df.columns else 0
    return (int(len(df)), n_clients, tuple(str(c) for c in month_cols), round(total, 2))


def persist_debt_bytes(debt_bytes, cache_path: str, folder_csv: str = "채권.csv") -> bool:
    """업로드 바이트를 캐시(+폴더 채권.csv)에 원자적 기록. Drive보다 이 파일이 진실.

    잠긴 최신본보다 예전 채권은 쓰지 않는다. 더 최신이면 잠금을 올리고 적용한다.
    """
    if not debt_bytes or not cache_path:
        return False
    parent = os.path.dirname(cache_path) or "."
    try:
        os.makedirs(parent, exist_ok=True)
    except OSError:
        pass
    if write_bytes_if_newer is not None:
        wrote, reason = write_bytes_if_newer(
            parent, "debt.csv", debt_bytes, kind="debt", name="채권.csv"
        )
        if reason == "blocked_older":
            return False
        if reason == "write_failed":
            return False
    else:
        tmp = cache_path + ".uploading"
        try:
            with open(tmp, "wb") as f:
                f.write(debt_bytes)
            os.replace(tmp, cache_path)
        except Exception:
            try:
                with open(cache_path, "wb") as f:
                    f.write(debt_bytes)
            except Exception:
                return False
            try:
                if os.path.exists(tmp):
                    os.remove(tmp)
            except Exception:
                pass
    try:
        with open(folder_csv, "wb") as f:
            f.write(debt_bytes)
    except Exception:
        pass
    # 로컬 uproad/채권.csv 도 같이 맞춤 — 「불러오기」가 Drive 옛본으로 되돌리지 않게
    try:
        from drive_autoload import resolve_local_uproad_dir as _debt_uproad_dir

        _up = _debt_uproad_dir()
        if _up and os.path.isdir(_up):
            _up_debt = os.path.join(_up, "채권.csv")
            with open(_up_debt, "wb") as f:
                f.write(debt_bytes)
    except Exception:
        pass
    sha = debt_bytes_fingerprint(debt_bytes)
    if write_debt_upload_stamp is not None:
        try:
            write_debt_upload_stamp(parent, sha)
        except Exception:
            pass
    return True


def clear_debt_runtime_caches(session=None) -> None:
    """파싱·스타일·화면 세션표를 버려 새 채권이 바로 보이게 한다."""
    for fn in (
        load_debt_file,
        apply_debt_style_fast,
        compute_debt_status_by_client,
        compute_debt_od_meta_from_raw,
    ):
        try:
            fn.clear()
        except Exception:
            pass
    if session is None:
        try:
            session = st.session_state
        except Exception:
            session = None
    if session is None:
        return
    # _dash_debt_staff_sig 도 반드시 제거.
    # 표만 지우고 sig를 남기면, 업로드 후 같은 내용으로 「불러오기」할 때
    # 재구성이 건너뛰어져 staff/filtered 가 빈표 → 채권관리 빈화면이 된다.
    for key in (
        "_dash_debt_staff_sig",
        "_dash_debt_filter_sig",
        "_dash_staff_debt_df",
        "_dash_filtered_debt_df",
        "debt_od_filters",
    ):
        try:
            session.pop(key, None)
        except Exception:
            pass


def resolve_cached_debt_bytes(cache_path: str, folder_csv: str = "채권.csv"):
    """업로드 없을 때: 캐시(debt.csv)만 진실. 다른 채권*.csv 최신 mtime에 끌려가지 않음."""
    if cache_path and os.path.isfile(cache_path):
        try:
            with open(cache_path, "rb") as f:
                return f.read(), f"캐시:{os.path.basename(cache_path)}"
        except OSError:
            pass
    if folder_csv and os.path.isfile(folder_csv):
        try:
            with open(folder_csv, "rb") as f:
                raw = f.read()
            if raw and persist_debt_bytes(raw, cache_path, folder_csv):
                return raw, f"폴더:{folder_csv}"
            return raw, f"폴더:{folder_csv}"
        except OSError:
            pass
    return None, "없음"
def _parse_sales_filename_year_month(file_name: str):
    """파일명에서 (연도YYYY, 월MM|None) 추출. 2026.csv / 202608.csv / 202607.csv."""
    base = os.path.basename(str(file_name or ""))
    m = re.match(r"^(20\d{2})(\d{2})?(?:\.csv)?$", base, flags=re.IGNORECASE)
    if m:
        return m.group(1), m.group(2)
    m2 = re.search(r"(20\d{2})(\d{2})?", base)
    if m2:
        return m2.group(1), m2.group(2)
    return None, None


def _dedupe_sales_file_meta(file_meta):
    """매출 CSV 중복 제거.

    - 같은 연도·같은 용량(복사본: 2026.csv + 202607.csv) → 하나만
    - 같은 연도에 월별(YYYYMM)이 있으면 연간(YYYY.csv) 제외
    """
    if not file_meta:
        return file_meta
    rows = []
    for item in file_meta:
        try:
            name, path = item[0], item[1]
        except Exception:
            continue
        y, mm = _parse_sales_filename_year_month(name)
        try:
            sz = int(item[3]) if len(item) > 3 else int(os.path.getsize(path))
        except Exception:
            sz = 0
        try:
            mt = int(item[2]) if len(item) > 2 else 0
        except Exception:
            mt = 0
        rows.append(
            {"name": name, "item": item, "y": y, "mm": mm, "sz": sz, "mt": mt}
        )

    drop = set()
    # 1) 동일 연도+용량 → 월별명·최신 mtime 우선 1개
    winners = {}
    for r in rows:
        if not r["y"] or r["sz"] <= 0:
            continue
        key = (r["y"], r["sz"])
        prev = winners.get(key)
        if prev is None:
            winners[key] = r
            continue
        score = (1 if r["mm"] else 0, r["mt"], len(r["name"]))
        pscore = (1 if prev["mm"] else 0, prev["mt"], len(prev["name"]))
        if score >= pscore:
            winners[key] = r
    for r in rows:
        if not r["y"] or r["sz"] <= 0:
            continue
        key = (r["y"], r["sz"])
        w = winners.get(key)
        if w is not None and r["name"] != w["name"]:
            drop.add(r["name"])

    # 2) 같은 연도에 월별(YYYYMM)이 있으면 연간(YYYY.csv) 제외 — 용량 달라도 2배 집계 방지
    by_y = {}
    for r in rows:
        if r["name"] in drop or not r["y"]:
            continue
        by_y.setdefault(r["y"], []).append(r)
    for y, grp in by_y.items():
        annuals = [r for r in grp if not r["mm"]]
        monthlies = [r for r in grp if r["mm"]]
        if not annuals or not monthlies:
            continue
        for a in annuals:
            drop.add(a["name"])

    out = [r["item"] for r in rows if r["name"] not in drop]
    return out


# 비고(종속 거래처) → 개별 검색용 거래처명 (예: 태광산업가스 + 영신쿼츠 → 태광산업가스(영신쿼츠))
_REMARK_SUBCLIENT_SKIP_RE = re.compile(
    r"이관|변경|출고|회수|반납|정리|차액|으로|부터|까지|취소|오류|수정|"
    r"미검|공병|대납|직접|고객사|용기|고압|일반으로|합계|이월|"
    r"거래분|전자어음|입금|반품|상계|가수|물품대|임대료|실린더|벌크|본사|"
    r"여수|운반|운임|수수료|보증|회수"
)
_REMARK_QTY_RE = re.compile(r"\d[\d,]*\s*(?:kg|KG|톤|t|T|L|리터)\b")
_REMARK_GAS_ONLY_RE = re.compile(
    r"^(?:O2|N2|AR|CO2|AIR|He|HE|LO2|LN2|LPG)(?:\s*[,/·+]?\s*(?:O2|N2|AR|CO2|AIR|He|HE|LO2|LN2|LPG|\d[\d,]*\s*(?:kg|L)?))*\s*$",
    re.I,
)


def _is_remark_subclient_note(note):
    """비고가 실거래처(종속처)명인지 — kg·거래분·가스목록·업무메모 제외."""
    s = str(note or "").strip()
    if not s or s.lower() in ("nan", "none", "-", "없음"):
        return False
    if _REMARK_SUBCLIENT_SKIP_RE.search(s):
        return False
    if _REMARK_QTY_RE.search(s):
        return False
    if _REMARK_GAS_ONLY_RE.match(s):
        return False
    if len(s) < 2:
        return False
    # 순수 숫자·날짜·기호만
    if re.fullmatch(r"[\d\s./\-~,]+", s):
        return False
    # 날짜+이름 (예: 12/8 권기훈) — 연구원이력 메모로 보고 제외
    if re.match(r"^\d{1,2}/\d{1,2}\b", s):
        return False
    return True


def _remark_parent_base_name(client_name):
    """부모 거래처 표시용 베이스 (끝 점 제거). 이미 괄호형이면 None(중첩 분리 안 함)."""
    s = str(client_name or "").strip()
    if not s or s.lower() in ("nan", "none"):
        return None
    # ERP에 이미 가스코아산(대창) 형태면 비고로 한 번 더 쪼개지 않음
    if re.search(r"\([^)]+\)\s*$", s):
        return None
    base = s.rstrip(".").strip()
    return base or None


def expand_remark_subclients(df):
    """모든 거래처: 비고가 종속처명이면 '부모(비고)'로 분리해 상단 거래처 검색 가능하게.

    - 거래처_원본: 분리 전 부모명 (부모 선택 시 종속 합산용)
    - 비고 없거나 메모성 비고 → 원 거래처명 유지
    - 이미 '거래처(xxx)' 형태 → 추가 분리 안 함
    - 가스코아산* 행은 담당자 '가스코아산'으로 묶어 담당자 필터와 맞춤
    """
    if df is None or df.empty or "거래처" not in df.columns:
        return df if df is not None else pd.DataFrame()
    out = df.copy()
    out["거래처"] = out["거래처"].fillna("").astype(str).str.strip()
    # 원본은 최초 1회만 고정 (재호출 안전)
    if "거래처_원본" not in out.columns:
        out["거래처_원본"] = out["거래처"]
    else:
        blank_orig = out["거래처_원본"].isna() | (
            out["거래처_원본"].astype(str).str.strip() == ""
        )
        out.loc[blank_orig, "거래처_원본"] = out.loc[blank_orig, "거래처"]

    if "비고" not in out.columns:
        if "담당자" in out.columns:
            client = out["거래처"].astype(str).str.strip()
            named = client.str.match(r"^가스코아산\(.+\)$", na=False)
            unassigned = out["담당자"].astype(str).str.strip().isin(
                ["", "nan", "None", "NaN", "미지정", "담당자없음"]
            )
            out.loc[named & unassigned, "담당자"] = "가스코아산"
        return out

    client = out["거래처"]
    note = out["비고"].fillna("").astype(str).str.strip()
    base = client.map(_remark_parent_base_name)
    ok_note = note.map(_is_remark_subclient_note)
    sub_mask = base.notna() & ok_note
    if sub_mask.any():
        out.loc[sub_mask, "거래처"] = base.loc[sub_mask] + "(" + note.loc[sub_mask] + ")"

    if "담당자" in out.columns:
        client2 = out["거래처"].astype(str).str.strip()
        gasco_mask = (client2 == "가스코아산.") | client2.str.match(
            r"^가스코아산\(.+\)$", na=False
        )
        out.loc[gasco_mask, "담당자"] = "가스코아산"
    return out


def _client_parent_name_set(df):
    """거래처_원본 기준 부모명 집합 (점 유무 정규화 포함)."""
    if df is None or df.empty:
        return set()
    col = "거래처_원본" if "거래처_원본" in df.columns else "거래처"
    s = df[col].dropna().astype(str).str.strip()
    names = set(s.unique())
    names |= set(s.str.rstrip(".").unique())
    names.discard("")
    return names


def list_filter_client_options(df):
    """상단 거래처 목록: 분리된 종속명 + 부모명(전부 종속 분리돼도 부모 유지)."""
    if df is None or df.empty or "거래처" not in df.columns:
        return []
    names = set(df["거래처"].dropna().astype(str).str.strip().unique())
    if "거래처_원본" in df.columns:
        names |= set(df["거래처_원본"].dropna().astype(str).str.strip().unique())
    names.discard("")
    return sorted(names)


def _dash_series_eq(series, value):
    """문자열 컬럼 일치. strip 없이 먼저 보고, 없을 때만 strip."""
    if series is None or len(series) == 0:
        return pd.Series(False, index=series.index if series is not None else None)
    if series.dtype == object:
        hit = series.eq(value)
        if hit.any():
            return hit
    stripped = series.astype(str).str.strip()
    return stripped.eq(value)


def _filter_df_by_many_clients(df, names):
    """고른 거래처를 한 번에 합친다. 부모·종속이 겹치면 행은 한 번만."""
    if df is None or df.empty:
        return df if df is not None else pd.DataFrame()
    clean = []
    seen = set()
    for raw in names or []:
        name = str(raw or "").strip()
        if not name or name == "전체 거래처" or name in seen:
            continue
        seen.add(name)
        clean.append(name)
    if not clean:
        return df
    if len(clean) == 1:
        return filter_df_by_selected_client(df, clean[0])
    # 거래처마다 filter를 반복하면 상단 다중 선택 때 느리다 → 집합 한 번으로 맞춘다.
    want = set(clean)
    want |= {n.rstrip(".") for n in clean}
    col = df["거래처"].astype(str).str.strip()
    mask = col.isin(want) | col.str.rstrip(".").isin(want)
    if "거래처_원본" in df.columns:
        orig = df["거래처_원본"].astype(str).str.strip()
        mask = mask | orig.isin(want) | orig.str.rstrip(".").isin(want)
    if not mask.any():
        return df.iloc[0:0].copy()
    return df.loc[mask].copy()


def filter_df_by_selected_client(df, selected_client):
    """거래처 필터.

    - 비우면 전체
    - 여러 곳이면 합산(겹치는 부모·종속은 한 번)
    - 종속처(부모(비고)) 한 곳 → 해당 행만
    - 부모(거래처_원본) 한 곳 → 부모 + 모든 종속 합산(총매출)
    """
    if isinstance(selected_client, (list, tuple, set)):
        return _filter_df_by_many_clients(df, selected_client)
    if df is None or df.empty:
        return df if df is not None else pd.DataFrame()
    if not selected_client or selected_client == "전체 거래처":
        return df
    sel = str(selected_client).strip()
    sel_base = sel.rstrip(".")
    if "거래처_원본" in df.columns:
        orig = df["거래처_원본"]
        parent_mask = _dash_series_eq(orig, sel)
        if sel_base != sel:
            parent_mask = parent_mask | _dash_series_eq(orig, sel_base)
        if not parent_mask.any():
            orig_s = orig.astype(str).str.strip()
            parent_mask = orig_s.eq(sel) | orig_s.str.rstrip(".").eq(sel_base)
        if parent_mask.any():
            return df.loc[parent_mask].copy()
    return df.loc[_dash_series_eq(df["거래처"], sel)].copy()


def filter_equipment_by_branch(df, selected_branch, col: str = "지사"):
    """설비재고 지사 필터.

    `[울산]` 을 str.contains(regex)로 쓰면 문자 클래스라 `[아산]`(산)까지 걸린다.
    괄호가 있는 지사명은 정확 일치로 필터한다.
    """
    if df is None or df.empty:
        return df if df is not None else pd.DataFrame()
    if not selected_branch or selected_branch == "전체 지사" or col not in df.columns:
        return df
    want = str(selected_branch).strip()
    return df.loc[df[col].astype(str).str.strip() == want].copy()


def _parse_sales_uploaded_tuples(file_tuples):
    """매출 CSV 바이트 튜플 → DataFrame (캐시 없음, 순수 파싱)."""
    if not file_tuples:
        return pd.DataFrame()
    df_list = []
    for file_name, content in file_tuples:
        try:
            decoded_text = None
            for enc in ["utf-8-sig", "cp949", "euc-kr", "utf-8"]:
                try:
                    decoded_text = content.decode(enc)
                    break
                except UnicodeDecodeError:
                    continue
            if decoded_text is None:
                decoded_text = content.decode("utf-8", errors="replace")
            lines = [line for line in decoded_text.splitlines() if line.strip()]
            if not lines:
                continue
            header_idx = 0
            max_matches = 0
            for i, line in enumerate(lines[:30]):
                cells = re.split(r',|\t', line)
                matches = sum(1 for cell in cells if any(kw in cell for kw in ["거래처", "품목", "매출", "단가", "수량", "담당", "일자"]))
                
                if matches > max_matches:
                    max_matches = matches
                    header_idx = i
                
                if max_matches >= 3:
                    break
            df = pd.read_csv(io.StringIO("\n".join(lines[header_idx:])), on_bad_lines='skip', engine='python')
            df.columns = df.columns.astype(str).str.strip()
            cols = list(df.columns)
            def find_col(priority_keywords, exclude_keywords=[]):
                clean_cols = [c.replace(" ", "") for c in cols]
                
                for kw in priority_keywords:
                    kw_clean = kw.replace(" ", "")
                    for orig_c, clean_c in zip(cols, clean_cols):
                        if any(ex in clean_c for ex in exclude_keywords):
                            continue
                        if kw_clean == clean_c:
                            return orig_c
                            
                for kw in priority_keywords:
                    kw_clean = kw.replace(" ", "")
                    for orig_c, clean_c in zip(cols, clean_cols):
                        if any(ex in clean_c for ex in exclude_keywords):
                            continue
                        if kw_clean in clean_c:
                            return orig_c
                return None
            c_staff = find_col(["담당자", "담당자명", "영업담당", "영업사원", "담당"], ["코드", "ID", "번호"])
            c_client = find_col(["거래처", "거래처명", "상호명", "고객명", "회사명", "상호", "고객"], ["코드", "ID", "번호", "담당", "영업"])
            c_item = find_col(["품목명", "제품명", "상품명", "품목", "제품"], ["코드", "ID", "번호", "규격"])
            c_sales = find_col(["매출액", "금액", "매출"], ["일", "자", "수량", "량", "단가"])
            c_qty = find_col(["출고량", "수량", "출고"], ["액", "금액", "단가"])
            c_price = find_col(["단가", "단 가", "판매단가", "공급단가"], ["액", "금액", "수량", "량"])
            c_date = find_col(["매출일자", "매출일", "일자", "날짜", "출고일"])
            c_note = find_col(["비고", "적요", "메모", "특이사항"], ["코드", "ID"])
            rename_dict = {}
            if c_client: rename_dict[c_client] = "거래처"
            if c_item: rename_dict[c_item] = "품목명"
            if c_staff: rename_dict[c_staff] = "담당자"
            if c_sales: rename_dict[c_sales] = "매출액"
            if c_qty: rename_dict[c_qty] = "출고량"
            if c_price: rename_dict[c_price] = "단가"
            if c_date: rename_dict[c_date] = "매출일자_raw"
            if c_note: rename_dict[c_note] = "비고"
            df = df.rename(columns=rename_dict)
            df = _drop_sales_noise_rows(df)
            for req in ["거래처", "품목명", "담당자"]:
                if req not in df.columns:
                    df[req] = "미지정"
            file_year = _parse_sales_filename_year_month(file_name)[0] or "2026"
            date_col = "매출일자_raw" if "매출일자_raw" in df.columns else df.columns[0]
            df["매출일_dt"] = parse_date_series_robust(df[date_col], default_year=file_year)
            df["매출액"] = pd.to_numeric(
                df["매출액"].astype(str).str.replace(r"[^\d.-]", "", regex=True), errors="coerce"
            ).fillna(0) if "매출액" in df.columns else 0
            df["출고량"] = pd.to_numeric(
                df["출고량"].astype(str).str.replace(r"[^\d.-]", "", regex=True), errors="coerce"
            ).fillna(0) if "출고량" in df.columns else 0
            df["단가"] = pd.to_numeric(
                df["단가"].astype(str).str.replace(r"[^\d.-]", "", regex=True), errors="coerce"
            ).fillna(0) if "단가" in df.columns else 0
            df["거래처"] = df["거래처"].fillna("").astype(str).str.strip()
            df["담당자"] = df["담당자"].fillna("미지정").astype(str).str.strip()
            # 빈 거래처 → 고정 라벨(담당자 매핑·집계 가능, 매출 무손실)
            _blank_client = ~df["거래처"].map(_is_valid_client_name)
            if _blank_client.any():
                df.loc[_blank_client, "거래처"] = EMPTY_CLIENT_LABEL
            # 비고 종속처 → 개별 거래처명으로 분리 (전 거래처). 원본은 거래처_원본에 보존
            df = expand_remark_subclients(df)
            df = normalize_items_vectorized(df)
            df = df.dropna(subset=["매출일_dt"])
            df["연도"] = df["매출일_dt"].dt.year.astype(str)
            df["월"] = df["매출일_dt"].dt.strftime("%m월")
            df["연도월_정렬"] = df["연도"].astype(str).str[2:] + "년 " + df["월"].astype(str)
            if not df.empty:
                df_list.append(df)
        except Exception as e:
            st.sidebar.error(f"파일 읽기 오류 ({file_name}): {e}")
    result_df = pd.concat(df_list, ignore_index=True) if df_list else pd.DataFrame()
    # # 동일 행 중복(연간+월별 복사본 등) 제거 — 매출 2배 집계 방지
    # if not result_df.empty:
    #     subset = [
    #         c
    #         for c in ("거래처", "품목명", "매출일_dt", "매출액", "출고량", "단가", "담당자")
    #         if c in result_df.columns
    #     ]
    #     if len(subset) >= 4:
    #         result_df = result_df.drop_duplicates(subset=subset, keep="last")
    
    # ★ '미지정' 및 '담당자없음' 데이터 통합 및 최신 담당자 자동 추론 로직
    if not result_df.empty and "거래처" in result_df.columns and "담당자" in result_df.columns:
        result_df["담당자"] = result_df["담당자"].fillna("미지정").astype(str).str.strip()
        
        # '담당자없음'을 포함하여 비어있거나 누락된 표현들을 모두 '미지정'으로 통일
        invalid_staff_markers = ["", "nan", "None", "NAT", "NaN", "담당자없음", "지정안함", "없음"]
        result_df["담당자"] = result_df["담당자"].replace(invalid_staff_markers, "미지정")
        
        temp_df = result_df.dropna(subset=["매출일_dt"]).sort_values("매출일_dt")
        valid_staff_map = temp_df[~temp_df["담당자"].isin(["미지정"])].groupby("거래처")["담당자"].last().to_dict()
        
        mask_unassigned = result_df["담당자"] == "미지정"
        result_df.loc[mask_unassigned, "담당자"] = (
            result_df.loc[mask_unassigned, "거래처"]
            .map(valid_staff_map)
            .fillna("미지정")
        )
        result_df.loc[result_df["담당자"].isin(invalid_staff_markers), "담당자"] = "미지정"
    # 수동 지정 매핑 적용 (무손실 보존 · 빈 거래처 키는 EMPTY_CLIENT_LABEL로 복구)
    result_df = _apply_manual_staff_mapping(result_df)
    # ★ 거래처명 맨 앞이 z/Z → 담당자 '거래종료' (대시보드 전체 공통, 최종 확정)
    if not result_df.empty and "거래처" in result_df.columns and "담당자" in result_df.columns:
        _client_s = result_df["거래처"].astype(str).str.strip()
        mask_closed = _client_s.str.match(r"^[zZ]", na=False)
        if mask_closed.any():
            result_df.loc[mask_closed, "담당자"] = "거래종료"
    return result_df


def _apply_manual_staff_mapping(df):
    """수동 담당자 매핑을 캐시 밖에서도 강제 적용. 빈 거래처 → EMPTY_CLIENT_LABEL."""
    if df is None or df.empty or "거래처" not in df.columns:
        return df if df is not None else pd.DataFrame()
    out = df.copy()
    out["거래처"] = out["거래처"].fillna("").astype(str).str.strip()
    blank = ~out["거래처"].map(_is_valid_client_name)
    if blank.any():
        out.loc[blank, "거래처"] = EMPTY_CLIENT_LABEL
    manual_map_path = os.path.join(CACHE_DIR, "manual_staff_mapping.csv")
    if not os.path.exists(manual_map_path):
        return out
    if "담당자" not in out.columns:
        out["담당자"] = "미지정"
    try:
        manual_df = pd.read_csv(manual_map_path)
        if "거래처" not in manual_df.columns or "담당자" not in manual_df.columns:
            return out
        manual_dict = {}
        for _, mrow in manual_df.iterrows():
            ck = _normalize_manual_client_key(mrow["거래처"])
            if ck is None:
                continue
            staff = str(mrow["담당자"]).strip() if pd.notna(mrow["담당자"]) else ""
            if staff and staff not in ("nan", "None", "NaN", "미지정"):
                manual_dict[ck] = staff
        if manual_dict:
            mask_manual = out["거래처"].isin(manual_dict.keys())
            out.loc[mask_manual, "담당자"] = out.loc[mask_manual, "거래처"].map(manual_dict)
    except Exception:
        pass
    return out


@st.cache_data(show_spinner="데이터 파싱 중입니다...")
def load_uploaded_files_from_bytes(file_tuples, manual_map_token=None, parse_version=9):
    return _parse_sales_uploaded_tuples(file_tuples)


def _manual_staff_map_cache_token():
    """담당자 수동매핑 CSV 변경 시 매출 캐시를 무효화하기 위한 토큰."""
    path = os.path.join(CACHE_DIR, "manual_staff_mapping.csv")
    try:
        st_info = os.stat(path)
        return (int(st_info.st_mtime_ns), int(st_info.st_size))
    except OSError:
        return (0, 0)


@st.cache_data(show_spinner="데이터 파싱 중입니다...")
def load_uploaded_files_from_meta(file_meta, manual_map_token=None, parse_version=9):
    """파일명·경로·mtime·size만 캐시 키로 사용.
    새로고침마다 ~10MB CSV를 읽어 해싱하던 비용을 제거(파싱 결과는 동일).
    manual_map_token / parse_version: 매핑·파서 변경 시 캐시 무효화."""
    if not file_meta:
        return pd.DataFrame()
    file_tuples = []
    for item in file_meta:
        try:
            f_name, f_path = item[0], item[1]
            with open(f_path, "rb") as sf:
                file_tuples.append((f_name, sf.read()))
        except Exception:
            continue
    return _parse_sales_uploaded_tuples(file_tuples)


def _dash_pivot_cache_key(
    selected_client,
    selected_staff,
    selected_item,
    start_date,
    end_date,
    sales_meta,
    manual_token,
):
    return (
        "vat_ex_v1",
        selected_client,
        tuple(selected_staff or ()),
        tuple(selected_item or ()),
        str(start_date),
        str(end_date),
        sales_meta,
        manual_token,
    )


def _dash_base_pivot_cache_key(start_date, end_date, sales_meta, manual_token):
    """날짜·원본데이터만 바뀌는 공통 피벗 키 (담당자/거래처/품목 변경과 무관)."""
    return ("base", "vat_ex_v1", str(start_date), str(end_date), sales_meta, manual_token)


def _dash_memo(store_name, sig, factory, *, limit=24):
    """세션 메모. DataFrame을 @st.cache_data로 해시하지 않는다."""
    store = st.session_state.setdefault(store_name, {})
    if sig in store:
        val = store.pop(sig)
        store[sig] = val
        return val
    store[sig] = factory()
    extra = len(store) - int(limit)
    if extra > 0:
        for k in list(store.keys())[:extra]:
            store.pop(k, None)
    return store[sig]


# 상단 필터 rerun 시 무거운 탭 생략용 — 탭 인덱스 = st.tabs 순서
# 로컬·Cloud 공통: 업무일지·시장조사·공문·구글캘린더 포함 13탭 (방문·할일은 구글캘린더 상단으로 합침)
def _dash_cloud_merged_tabs() -> bool:
    """영업 대시보드에 업무일지·공문 포함(로컬 8501·Cloud 동일)."""
    return True


_DASH_TAB_WORKLOG, _DASH_TAB_MARKET, _DASH_TAB_LETTER, _DASH_TAB_VISIT = 9, 10, 11, 12
_DASH_TAB_MARKET_LOCAL = 9  # 하위 호환(미사용)
# 예전 필터-rerun 생략 대상(카카오맵·설비·탱크·수익성). 지금은 모든 탭을 시작부터 펼침.
_DASH_LIGHT_DEFER_TAB_IDX = frozenset({5, 6, 7, 8})
# 시장조사 — mr_v6_ 필터·캐시만 백업 (mr_dl_* 위젯 키 복원 시 download_button 오류 방지)
_DASH_MR_STATE_PREFIXES = ("mr_v6_", "_mr_ipad", "_mr_cache", "_mr_mod", "_mr_data")
_DASH_VC_STATE_PREFIXES = ("_vc_",)
_DASH_MR_WIDGET_PREFIXES = (
    "mr_dl_",
    "mr_view_",
    "mr_region_pick_",
    "mr_sup_pick_",
    "mr_complex_pick_",
    "mr_fac_q_",
    "mr_upload_",
    "mr_up_del_",
    "mr_del_",
)


def _dash_is_mr_widget_key(key: str) -> bool:
    return isinstance(key, str) and key.startswith(_DASH_MR_WIDGET_PREFIXES)


# 공문 — pi_pdf_/pi_mail_draft 등 상태만 백업 (pi_smtp_test 등 위젯 키 복원 시 button 오류 방지)
_DASH_PI_STATE_PREFIXES = (
    "pi_pdf_",
    "pi_dl_",
    "pi_mail_draft",
    "pi_sales_cache_",
    "pi_email_client",
    "pi_last_client",
    "pi_body_client",
    "pi_left_mode",
    "pi_show_dl",
    "pi_preview_meta",
    "pi_preview_force",
    "pi_bulk_force_",
    "pi_bulk_sel_",
    "pi_bulk_staff_prev",
)
_DASH_PI_WIDGET_PREFIXES = (
    "pi_dialog_",
    "pi_mail_compose_",
    "pi_mail_pick_",
    "pi_mail_all_",
    "pi_mail_upload",
    "pi_quick_",
    "pi_smtp_",
    "pi_single_",
    "pi_letter_doc_",
    "pi_letter_send_",
    "pi_letter_body_",
    "pi_body_reset",
    "pi_include_price",
    "pi_left_preview",
    "pi_left_send",
    "pi_left_summary",
    "pi_left_big",
    "pi_pdf_preview_",
    "pi_pdf_help",
    "pi_bulk_",
    "pi_global_pct",
    "pi_items_",
)


def _dash_is_pi_widget_key(key: str) -> bool:
    """메일 제목·본문은 다른 칸·다른 탭으로 가도 지우지 않는다."""
    if key in ("pi_mail_compose_subject", "pi_mail_compose_body"):
        return False
    return isinstance(key, str) and key.startswith(_DASH_PI_WIDGET_PREFIXES)


# 업무일지 — 편집 상태 + 미저장 초안 (상단 필터 rerun 후에도 유지)
_DASH_WL_STATE_PREFIXES = (
    "worklog_selected",
    "worklog_booted_",
    "wl_last_",
    "wl_saved_dates",
    "wl_print_panel",
    "wl_dialog_preview",
    "wl_pending_sync_",
    "wl_flash_",
    "wl_open_ctx_",
    "wl_cloud_status",
    "wl_view_cells_",
    "wl_left_excel_path_",
    "wl_print_cells_",
    "wl_active_cell_",
    "wl_do_delete",
    "wl_skip_sync",
    "wl_del_day",
    "wl_entries_",
    "wl_next_",
    "wl_notes_",
    "wl_lines_live_",
    "wl_clients_live_",
    "wl_remarks_live_",
    "wl_ent_t_",
    "wl_ent_c_",
    "wl_ent_r_",
    "wl_ent_lc_",
    "wl_ent_clc_",
    "wl_ent_rmc_",
    "wl_ent_gap_",
    "wl_entry_count_",
    "wl_exp_",
    "_wl_last_",
    "_wl_drive_sync",
    "_wl_dash_filter_sig",
    "_wl_boot_sync_done",
)
_DASH_WL_WIDGET_PREFIXES = (
    "wl_date_pick",
    "wl_print_btn",
    "wl_open_print",
    "wl_del_",
    "wl_focus_",
    "wl_entry_",
    "wl_client_",
    "wl_content_",
    "wl_notes_",
    "wl_ln_",
    "wl_print_",
    "wl_dialog_",
    "wl_sync_",
    "wl_special_",
    "wl_gauge_",
    "wl_month_",
    "wl_year_",
    "wl_staff_",
    "wl_filter_",
    "wl_left_excel_on_",
    "wl_mail_",
    "wl_saved_",
)
# 달력 버튼. `wl_next_` 상태 접두어가 `wl_next_month`까지 삼키면
# 필터 복원 때 버튼 값을 넣어서 StreamlitValueAssignmentNotAllowedError 가 난다.
_DASH_WL_BUTTON_KEYS = frozenset({
    "wl_next_month",
    "wl_prev_month",
    "wl_today",
})


def _dash_is_wl_widget_key(key: str) -> bool:
    if not isinstance(key, str):
        return False
    if key in _DASH_WL_BUTTON_KEYS or key.startswith("wl_day_"):
        return True
    if any(key.startswith(p) for p in _DASH_WL_STATE_PREFIXES):
        return False
    if key.startswith("wl_"):
        return True
    return key.startswith(_DASH_WL_WIDGET_PREFIXES)


_DASH_FILTER_ALL_STAFF = "전체 담당자"
_DASH_FILTER_ALL_CLIENT = "전체 거래처"
_DASH_FILTER_ALL_ITEM = "전체 품목"
_DASH_FILTER_UI_REV = "2026-09-17b"
_DASH_FILTER_STAFF_KEY = "dash_filter_staff_sb_v33"
_DASH_FILTER_CLIENT_KEY = "dash_filter_client_sb_v33"
_DASH_FILTER_ITEM_KEY = "dash_filter_item_sb_v33"
_DASH_FILTER_LEGACY_POP = (
    "dash_filter_staff_sb_new",
    "dash_filter_staff_in_v2",
    "dash_filter_staff_txt",
    "dash_filter_staff_sb_v32",
    "dash_filter_client_selectbox",
    "dash_filter_client_in_v2",
    "dash_filter_client_txt",
    "dash_filter_client_sb_v32",
    "dash_filter_items_sb_new",
    "dash_filter_item_in_v2",
    "dash_filter_item_txt",
    "dash_filter_item_sb_v32",
)


def _dash_reset_select_if_invalid(key: str, valid, all_label: str) -> None:
    """잘못된 값만 None. 이미 비어 있으면 위젯 키를 건드리지 않는다."""
    cur = st.session_state.get(key)
    if cur is None:
        return
    if cur == "" or cur == all_label:
        st.session_state[key] = None
        return
    if valid is not None and cur not in valid:
        st.session_state[key] = None


def _dash_clean_multi(raw, all_label: str) -> list[str]:
    if raw is None or raw == "" or raw == all_label:
        return []
    if isinstance(raw, str):
        name = raw.strip()
        return [] if not name or name == all_label else [name]
    if not isinstance(raw, (list, tuple)):
        return []
    out = []
    seen = set()
    for item in raw:
        name = str(item or "").strip()
        if not name or name == all_label or name in seen:
            continue
        seen.add(name)
        out.append(name)
    return out


def _dash_client_label(names) -> str:
    clean = _dash_clean_multi(names, _DASH_FILTER_ALL_CLIENT)
    if not clean:
        return _DASH_FILTER_ALL_CLIENT
    if len(clean) == 1:
        return clean[0]
    return ", ".join(clean)


def _dash_client_cache_token(names):
    """한 곳이면 기존 문자열 키. 여러 곳이면 이름 묶음."""
    clean = _dash_clean_multi(names, _DASH_FILTER_ALL_CLIENT)
    if not clean:
        return _DASH_FILTER_ALL_CLIENT
    if len(clean) == 1:
        return clean[0]
    return tuple(clean)


def _dash_coerce_multi_value(key: str, all_label: str, valid=None) -> list[str]:
    """multiselect 세션은 리스트. 예전 한 줄 선택도 리스트로 넘긴다."""
    names = _dash_clean_multi(st.session_state.get(key), all_label)
    if valid is not None:
        ok = set(valid)
        names = [n for n in names if n in ok]
    if st.session_state.get(key) != names:
        st.session_state[key] = names
    return names


def _dash_active_client_names() -> list[str]:
    return _dash_clean_multi(
        st.session_state.get("dash_filter_clients"), _DASH_FILTER_ALL_CLIENT
    )


def _dash_one_selected_client() -> str:
    names = _dash_active_client_names()
    return names[0] if len(names) == 1 else ""


def _dash_slice_debt(staff_debt_df, names):
    names = _dash_clean_multi(names, _DASH_FILTER_ALL_CLIENT)
    if staff_debt_df is None or getattr(staff_debt_df, "empty", True) or not names:
        return staff_debt_df if staff_debt_df is not None else pd.DataFrame()
    if "거래처" not in staff_debt_df.columns:
        return staff_debt_df
    if len(names) == 1:
        return staff_debt_df[staff_debt_df["거래처"] == names[0]]
    return staff_debt_df[staff_debt_df["거래처"].isin(names)]


def _dash_format_client_address(names, addr_dict) -> str:
    names = _dash_clean_multi(names, _DASH_FILTER_ALL_CLIENT)
    missing = "등록된 주소 정보가 없습니다."
    if len(names) == 1:
        raw = resolve_client_address(names[0], addr_dict)
        return str(raw) if raw else missing
    if not names:
        return missing
    parts = []
    for name in names:
        raw = resolve_client_address(name, addr_dict)
        parts.append(f"{name}: {raw if raw else '주소 없음'}")
    return " · ".join(parts)


def _dash_norm_filter_input(raw, all_label: str) -> str:
    s = str(raw or "").strip()
    if not s or s == all_label:
        return ""
    return s


def _dash_prepare_filter_widgets() -> None:
    """필터 selectbox 세션 정리 — 맨 위 '전체…' = 전체 필터."""
    slots = (
        (_DASH_FILTER_STAFF_KEY, _DASH_FILTER_ALL_STAFF, ("dash_filter_staff_sb_v33", "dash_filter_staff_sb_v32", "dash_filter_staff_txt", "dash_filter_staff_in_v2", "dash_filter_staff_sb_new")),
        (_DASH_FILTER_CLIENT_KEY, _DASH_FILTER_ALL_CLIENT, ("dash_filter_client_sb_v33", "dash_filter_client_sb_v32", "dash_filter_client_txt", "dash_filter_client_in_v2", "dash_filter_client_selectbox")),
        (_DASH_FILTER_ITEM_KEY, _DASH_FILTER_ALL_ITEM, ("dash_filter_item_sb_v33", "dash_filter_item_sb_v32", "dash_filter_item_txt", "dash_filter_item_in_v2", "dash_filter_items_sb_new")),
    )
    if st.session_state.get("_dash_filter_ui_rev") != _DASH_FILTER_UI_REV:
        keep: dict[str, str] = {}
        for cur_k, all_label, keys in slots:
            for k in keys:
                v = _dash_norm_filter_input(st.session_state.get(k), all_label)
                if v and cur_k not in keep:
                    keep[cur_k] = v
        for k in list(st.session_state.keys()):
            if isinstance(k, str) and k.startswith("dash_filter_"):
                st.session_state.pop(k, None)
        for cur_k, all_label, _ in slots:
            st.session_state[cur_k] = keep.get(cur_k) or None
        st.session_state["_dash_filter_ui_rev"] = _DASH_FILTER_UI_REV

    for k in _DASH_FILTER_LEGACY_POP:
        st.session_state.pop(k, None)


def _dash_clear_one_filter(changed_key: str) -> None:
    """지운 칸만 '전체…' — 세 칸 동시 초기화로 인한 대량 로딩 방지."""
    if changed_key == _DASH_FILTER_STAFF_KEY:
        st.session_state[_DASH_FILTER_STAFF_KEY] = None
        st.session_state["dash_filter_staff"] = []
        for k in (
            "_dash_client_opts_sig",
            "_dash_item_opts_sig",
            "_dash_client_opts_tuple",
            "_dash_item_opts_tuple",
            "_dash_staff_slice_sig",
            "_dash_staff_slice_df",
            "_dash_client_slice_sig",
            "_dash_client_slice_df",
        ):
            st.session_state.pop(k, None)
    elif changed_key == _DASH_FILTER_CLIENT_KEY:
        st.session_state[_DASH_FILTER_CLIENT_KEY] = []
        st.session_state["dash_filter_client"] = _DASH_FILTER_ALL_CLIENT
        st.session_state["dash_filter_clients"] = []
        for k in (
            "_dash_item_opts_sig",
            "_dash_item_opts_tuple",
            "_dash_client_slice_sig",
            "_dash_client_slice_df",
        ):
            st.session_state.pop(k, None)
    elif changed_key == _DASH_FILTER_ITEM_KEY:
        st.session_state[_DASH_FILTER_ITEM_KEY] = []
        st.session_state["dash_filter_items"] = []


def _dash_consume_filter_clear_cookie() -> None:
    try:
        cookies = getattr(st.context, "cookies", None)
        if not cookies:
            return
        raw = cookies.get("dash_filter_clear")
        if not raw:
            return
        key = str(raw).strip()
        if key in (
            _DASH_FILTER_STAFF_KEY,
            _DASH_FILTER_CLIENT_KEY,
            _DASH_FILTER_ITEM_KEY,
        ):
            _dash_clear_one_filter(key)
    except Exception:
        pass


def _dash_resolve_staff_filter(raw, opts: list[str]) -> list[str]:
    s = _dash_norm_filter_input(raw, _DASH_FILTER_ALL_STAFF)
    if not s:
        return []
    if s in opts:
        return [s]
    for o in opts:
        if str(o).lower() == s.lower():
            return [o]
    return [s]


def _dash_resolve_client_filter(raw, opts: list[str]) -> str:
    s = _dash_norm_filter_input(raw, _DASH_FILTER_ALL_CLIENT)
    if not s:
        return _DASH_FILTER_ALL_CLIENT
    if s in opts:
        return s
    for o in opts:
        if str(o).lower() == s.lower():
            return o
    return s


def _dash_resolve_item_filter(raw, opts: list[str]) -> list[str]:
    s = _dash_norm_filter_input(raw, _DASH_FILTER_ALL_ITEM)
    if not s:
        return []
    if s in opts:
        return [s]
    for o in opts:
        if str(o).lower() == s.lower():
            return [o]
    return [s]


def _dash_top_filter_sig_now() -> tuple:
    return (
        st.session_state.get(_DASH_FILTER_STAFF_KEY),
        st.session_state.get(_DASH_FILTER_CLIENT_KEY),
        st.session_state.get(_DASH_FILTER_ITEM_KEY),
        st.session_state.get("dash_filter_start"),
        st.session_state.get("dash_filter_end"),
    )


def _dash_on_filter_clear_rerun() -> None:
    """JS 지우기(cookie) → 숨김 버튼 1회 rerun — 값 선택 rerun 과 분리."""
    _dash_consume_filter_clear_cookie()


def _dash_on_filter_clear_staff() -> None:
    _dash_clear_one_filter(_DASH_FILTER_STAFF_KEY)


def _dash_on_filter_clear_client() -> None:
    _dash_clear_one_filter(_DASH_FILTER_CLIENT_KEY)


def _dash_on_filter_clear_item() -> None:
    _dash_clear_one_filter(_DASH_FILTER_ITEM_KEY)


_DASH_FILTER_BIND_VER = 14


def _dash_inject_filter_select_script() -> None:
    """필터 selectbox: fragment rerun마다 주입 — sticky 1회 주입만으로는 DOM 교체 후 무력화됨."""
    keys_js = json.dumps([])
    all_js = json.dumps([])
    components.html(
        f"""
        <script>
        (function () {{
          var doc = window.parent.document;
          var win = window.parent;
          var BIND_VER = {_DASH_FILTER_BIND_VER};
          var KEYS = {keys_js};
          var ALL = {all_js};
          var DATE_KEYS = ['dash_filter_start', 'dash_filter_end'];
          var ALL_KEYS = KEYS.concat(DATE_KEYS);
          var clearPending = false;
          win.__dashboardBindFilterSelectsExternal = true;
          function isDropdownOpen() {{
            try {{
              var lb = doc.querySelector('[role="listbox"]');
              if (lb && lb.offsetParent !== null) return true;
              var pop = doc.querySelector('[data-baseweb="popover"]');
              if (pop && pop.offsetParent !== null) return true;
            }} catch (e0) {{}}
            return false;
          }}
          function isAllLabel(v) {{
            return ALL.indexOf(String(v || '').trim()) >= 0;
          }}
          function isImeBusy(e, inp) {{
            try {{
              if (e && (e.isComposing || e.keyCode === 229)) return true;
            }} catch (e1) {{}}
            try {{
              if (inp && inp.dataset && inp.dataset.dashFilterComposing === '1') return true;
            }} catch (e2) {{}}
            return false;
          }}
          function findWrap(key) {{
            return doc.querySelector('[class*="st-key-' + key + '"]');
          }}
          function findInput(el) {{
            if (!el || !el.closest) return null;
            if (el.tagName === 'INPUT') {{
              for (var i = 0; i < ALL_KEYS.length; i++) {{
                if (el.closest('[class*="st-key-' + ALL_KEYS[i] + '"]')) return el;
              }}
              return null;
            }}
            for (var j = 0; j < ALL_KEYS.length; j++) {{
              var wrap = el.closest('[class*="st-key-' + ALL_KEYS[j] + '"]');
              if (!wrap) continue;
              var inp = wrap.querySelector(
                '[data-baseweb="select"] input, [data-testid="stSelectbox"] input, [data-testid="stTextInput"] input, input[role="combobox"], input'
              );
              if (inp) return inp;
            }}
            return null;
          }}
          function fieldMeta(inp) {{
            if (!inp) return null;
            var d;
            for (d = 0; d < DATE_KEYS.length; d++) {{
              if (inp.closest('[class*="st-key-' + DATE_KEYS[d] + '"]')) {{
                return {{ key: DATE_KEYS[d], allLabel: '', isDate: true }};
              }}
            }}
            for (var i = 0; i < KEYS.length; i++) {{
              if (inp.closest('[class*="st-key-' + KEYS[i] + '"]')) {{
                return {{ key: KEYS[i], allLabel: ALL[i], isDate: false }};
              }}
            }}
            return null;
          }}
          function setValueQuiet(inp, val, skipEvent) {{
            /* change 이벤트는 Streamlit rerun·IME 중단을 일으켜 보내지 않음 */
            if (!inp) return;
            try {{
              var desc = Object.getOwnPropertyDescriptor(win.HTMLInputElement.prototype, 'value');
              if (desc && desc.set) desc.set.call(inp, val);
              else inp.value = val;
            }} catch (eSet) {{
              inp.value = val;
            }}
            if (skipEvent) return;
            try {{ inp.dispatchEvent(new win.Event('input', {{ bubbles: true }})); }} catch (eIn) {{}}
          }}
          function isPlaceholder(inp, allLabel) {{
            var v = String(inp && inp.value || '').trim();
            if (!v) return false;
            if (isAllLabel(v)) return true;
            return !!(allLabel && v === String(allLabel).trim());
          }}
          function holdCleared(inp, prev) {{
            /* Baseweb이 선택값을 다시 채워도, 새 입력이 올 때까지 빈 칸 유지 */
            var wrap = null;
            try {{ wrap = inp.closest('[class*="st-key-"]'); }} catch (eW) {{}}
            var left = 30;
            function tick() {{
              var cur = (wrap && wrap.querySelector(
                '[data-baseweb="select"] input, [data-testid="stSelectbox"] input, input'
              )) || inp;
              if (!cur) return;
              if (cur.dataset.dashFilterUserTyped === '1') return;
              if (cur.dataset.dashFilterComposing === '1') return;
              var now = String(cur.value || '').trim();
              var keep = String(cur.dataset.dashFilterPrev || prev || '').trim();
              if (now && (isAllLabel(now) || now === keep)) {{
                cur.dataset.dashFilterClearingToType = '1';
                cur.dataset.dashFilterTyping = '1';
                var metaH = fieldMeta(cur);
                setValueQuiet(cur, '', !!(metaH && metaH.isDate));
                try {{
                  cur.setSelectionRange(0, String(cur.value || '').length);
                  cur.select();
                }} catch (eSel) {{}}
              }}
              left -= 1;
              if (left > 0) {{
                try {{ win.requestAnimationFrame(tick); }} catch (eR) {{
                  setTimeout(tick, 16);
                }}
              }} else {{
                setTimeout(function () {{
                  if (cur) delete cur.dataset.dashFilterClearingToType;
                }}, 400);
              }}
            }}
            try {{ win.requestAnimationFrame(tick); }} catch (eR2) {{
              setTimeout(tick, 16);
            }}
          }}
          function clearForNewInput(inp, allLabel) {{
            /* 클릭 시 김혁수·전체 거래처 등 현재 값을 비워 바로 새 검색어 입력 */
            if (!inp) return false;
            if (inp.dataset.dashFilterComposing === '1') return false;
            if (inp.dataset.dashFilterUserTyped === '1' && !String(inp.value || '').trim()) {{
              return false;
            }}
            var v = String(inp.value || '').trim();
            if (!v) return false;
            inp.dataset.dashFilterPrev = v || allLabel;
            inp.dataset.dashFilterTyping = '1';
            inp.dataset.dashFilterClearingToType = '1';
            delete inp.dataset.dashFilterUserTyped;
            var metaC = fieldMeta(inp);
            setValueQuiet(inp, '', !!(metaC && metaC.isDate));
            try {{
              inp.focus();
              inp.setSelectionRange(0, String(inp.value || '').length);
              inp.select();
            }} catch (eF) {{}}
            holdCleared(inp, v);
            return true;
          }}
          function clickClearRerunBtn(fieldKey) {{
            var map = {{
              '{_DASH_FILTER_STAFF_KEY}': '_dash_filter_clear_staff_btn',
              '{_DASH_FILTER_CLIENT_KEY}': '_dash_filter_clear_client_btn',
              '{_DASH_FILTER_ITEM_KEY}': '_dash_filter_clear_item_btn'
            }};
            var labelMap = {{
              '{_DASH_FILTER_STAFF_KEY}': '필터지우기_담당자',
              '{_DASH_FILTER_CLIENT_KEY}': '필터지우기_거래처',
              '{_DASH_FILTER_ITEM_KEY}': '필터지우기_품목'
            }};
            var k = map[fieldKey] || '_dash_filter_clear_rerun_btn';
            var btn = doc.querySelector('[class*="st-key-' + k + '"] button');
            if (btn) try {{ btn.click(); return; }} catch (e1) {{}}
            var want = labelMap[fieldKey] || '필터지우기적용';
            var buttons = doc.querySelectorAll('button');
            for (var i = 0; i < buttons.length; i++) {{
              if ((buttons[i].textContent || '').indexOf(want) >= 0) {{
                try {{ buttons[i].click(); return; }} catch (e2) {{}}
              }}
            }}
          }}
          function onFieldEmptied(fieldKey, allLabel) {{
            if (clearPending || isDropdownOpen()) return;
            clearPending = true;
            try {{
              doc.cookie = 'dash_filter_clear=' + encodeURIComponent(fieldKey) + '; path=/; max-age=15; SameSite=Lax';
            }} catch (e3) {{}}
            var w = findWrap(fieldKey);
            if (w) {{
              var inp2 = w.querySelector('[data-baseweb="select"] input, [data-testid="stSelectbox"] input, input');
              if (inp2) {{
                setValueQuiet(inp2, allLabel);
                inp2.dataset.dashFilterPrev = allLabel;
                delete inp2.dataset.dashFilterTyping;
                delete inp2.dataset.dashFilterComposing;
              }}
            }}
            clickClearRerunBtn(fieldKey);
            setTimeout(function () {{ clearPending = false; }}, 400);
          }}
          function maybeEmptied(inp) {{
            if (!inp || inp.dataset.dashFilterClearingToType) return;
            if (inp.dataset.dashFilterComposing === '1') return;
            var meta = fieldMeta(inp);
            if (!meta || meta.isDate) return;
            var v = String(inp.value || '').trim();
            var prev = String(inp.dataset.dashFilterPrev || '').trim();
            if (v) return;
            if (inp.dataset.dashFilterTyping !== '1') return;
            if (isAllLabel(prev)) return;
            if (isDropdownOpen()) return;
            onFieldEmptied(meta.key, meta.allLabel);
          }}
          function bindDirectInputs() {{
            var i, wrap, inp, meta;
            for (i = 0; i < ALL_KEYS.length; i++) {{
              wrap = findWrap(ALL_KEYS[i]);
              if (!wrap) continue;
              inp = wrap.querySelector(
                '[data-baseweb="select"] input, [data-testid="stSelectbox"] input, [data-testid="stTextInput"] input, input'
              );
              if (!inp || inp.dataset.dashFilterBound === String(BIND_VER)) continue;
              inp.dataset.dashFilterBound = String(BIND_VER);
              meta = fieldMeta(inp);
              if (!meta) continue;
              (function (box, info) {{
                function go() {{ clearForNewInput(box, info.allLabel); }}
                box.addEventListener('pointerdown', go, true);
                box.addEventListener('mousedown', go, true);
                box.addEventListener('focus', go, true);
                box.addEventListener('click', go, true);
              }})(inp, meta);
            }}
          }}
          function installDelegation() {{
            win.__dashFilterDelegationVer = BIND_VER;
            function onFilterPress(e) {{
              var inp = findInput(e.target);
              if (!inp) return;
              var meta = fieldMeta(inp);
              if (!meta) return;
              clearForNewInput(inp, meta.allLabel);
            }}
            if (win.__dashFilterOnPress) {{
              try {{ doc.removeEventListener('pointerdown', win.__dashFilterOnPress, true); }} catch (eRp) {{}}
              try {{ doc.removeEventListener('mousedown', win.__dashFilterOnPress, true); }} catch (eRm) {{}}
              try {{ doc.removeEventListener('click', win.__dashFilterOnPress, true); }} catch (eRc) {{}}
            }}
            win.__dashFilterOnPress = onFilterPress;
            doc.addEventListener('pointerdown', onFilterPress, true);
            doc.addEventListener('mousedown', onFilterPress, true);
            doc.addEventListener('click', onFilterPress, true);
            if (win.__dashFilterOnFocus) {{
              try {{ doc.removeEventListener('focusin', win.__dashFilterOnFocus, true); }} catch (eRf) {{}}
            }}
            win.__dashFilterOnFocus = function (e) {{
              var inp = findInput(e.target);
              if (!inp) return;
              var meta = fieldMeta(inp);
              if (!meta) return;
              clearForNewInput(inp, meta.allLabel);
            }};
            doc.addEventListener('focusin', win.__dashFilterOnFocus, true);
            bindDirectInputs();
            if (!win.__dashFilterBindTimer) {{
              win.__dashFilterBindTimer = setInterval(bindDirectInputs, 800);
            }}
            if (win.__dashFilterExtraBound) return;
            win.__dashFilterExtraBound = true;
            doc.addEventListener('compositionstart', function (e) {{
              var inp = findInput(e.target);
              if (!inp) return;
              var meta = fieldMeta(inp);
              if (!meta) return;
              inp.dataset.dashFilterComposing = '1';
              inp.dataset.dashFilterTyping = '1';
              /* composition 중에는 value를 건드리지 않음(한 음절마다 이전 글자 삭제 방지) */
            }}, true);
            doc.addEventListener('compositionend', function (e) {{
              var inp = findInput(e.target);
              if (!inp) return;
              delete inp.dataset.dashFilterComposing;
              inp.dataset.dashFilterTyping = '1';
              var v = String(inp.value || '').trim();
              if (v && !isAllLabel(v)) inp.dataset.dashFilterPrev = v;
            }}, true);
            doc.addEventListener('keydown', function (e) {{
              var inp = findInput(e.target);
              if (!inp) return;
              var meta = fieldMeta(inp);
              if (!meta) return;
              if (isImeBusy(e, inp)) return;
              if (e.key === 'Backspace' || e.key === 'Delete') {{
                setTimeout(function () {{ maybeEmptied(inp); }}, 0);
              }}
            }}, true);
            doc.addEventListener('input', function (e) {{
              var inp = findInput(e.target);
              if (!inp || isImeBusy(e, inp)) return;
              var v = String(inp.value || '').trim();
              if (v && !isAllLabel(v)) {{
                inp.dataset.dashFilterTyping = '1';
                inp.dataset.dashFilterUserTyped = '1';
                inp.dataset.dashFilterPrev = v;
                try {{ doc.cookie = 'dash_filter_clear=; path=/; max-age=0; SameSite=Lax'; }} catch (e4) {{}}
                return;
              }}
              if (!v) setTimeout(function () {{ maybeEmptied(inp); }}, 0);
            }}, true);
            doc.addEventListener('change', function (e) {{
              var inp = findInput(e.target);
              if (!inp || isImeBusy(e, inp)) return;
              /* 한글 음절 확정 change로 typing 플래그를 지우면 다음 음절이 통째로 리셋됨 */
              var v = String(inp.value || '').trim();
              if (v && !isAllLabel(v)) inp.dataset.dashFilterPrev = v;
            }}, true);
            doc.addEventListener('blur', function (e) {{
              var inp = findInput(e.target);
              if (!inp) return;
              if (inp.dataset.dashFilterComposing === '1') return;
              var metaB = fieldMeta(inp);
              if (metaB && metaB.isDate) {{
                var dv = String(inp.value || '').trim();
                if (!dv) {{
                  var prevD = String(inp.dataset.dashFilterPrev || '').trim();
                  if (prevD) setValueQuiet(inp, prevD, true);
                  delete inp.dataset.dashFilterClearingToType;
                  delete inp.dataset.dashFilterTyping;
                }}
                return;
              }}
              setTimeout(function () {{ maybeEmptied(inp); }}, 0);
            }}, true);
          }}
          installDelegation();
          try {{ doc.cookie = 'dash_filter_clear=; path=/; max-age=0; SameSite=Lax'; }} catch (eClr) {{}}
        }})();
        </script>
        """,
        height=0,
        width=0,
    )


def _dash_inject_filter_select_script_for_run() -> None:
    """필터 select JS — 로컬·Cloud 공통: fragment rerun마다 주입 (DOM 교체 대응)."""
    _dash_inject_filter_select_script()


def _dash_inject_sticky_resync_script(*, force: bool = False) -> None:
    """fragment/탭 전환·heavy 탭 로드 후 dual-fixed 탭줄을 즉시 재고정.

    force=True: 시장조사 등 heavy 풀로딩 직전/직후 — 쿨다운으로 건너뛰지 않음.
    """
    _force_js = "true" if force else "false"
    components.html(
        """
        <script>
        (function () {
          var win = window.parent;
          var doc = win.document;
          var now = Date.now();
          var force = __DASH_STICKY_RESYNC_FORCE__;
          /* 즉시 호출만 짧게 디바운스. delayed retry는 항상 예약(heavy 로드 누락 방지) */
          var cool = 120;
          var skipImmediate = (!force && win.__dashStickyResyncAt
            && (now - win.__dashStickyResyncAt) < cool);
          win.__dashStickyResyncAt = now;
          function stickyAlreadyHealthy() {
            try {
              /* 현재(라이브) #sticky-marker 가 속한 필터 박스를 기준으로 판정한다.
                 rerun 직후 새 박스엔 아직 탭이 안 옮겨졌는데, 예전(잔류) 박스의 in-filter
                 탭줄을 보고 healthy로 오판해 remount(탭 이동)를 건너뛰면, 첫 거래처 검색 때
                 탭바가 고정되지 않고 하단으로 떨어진다. 그 오판을 방지. */
              var marker = null;
              var ms = doc.querySelectorAll('#sticky-marker');
              for (var mi = ms.length - 1; mi >= 0; mi--) {
                if (ms[mi].isConnected) { marker = ms[mi]; break; }
              }
              var fb = marker
                ? (marker.closest('.dashboard-filter-sticky') ||
                   marker.closest('div[data-testid="stVerticalBlockBorderWrapper"]'))
                : null;
              if (!fb) return false;
              var inFilter = fb.querySelector('[role="tablist"].dashboard-tabs-in-filter');
              if (!inFilter) return false;
              var pos = (fb.style && fb.style.position) || '';
              try {
                if (!pos && win.getComputedStyle) pos = win.getComputedStyle(fb).position || '';
              } catch (ePos) {}
              return pos === 'fixed';
            } catch (eH) { return false; }
          }
          function remountSticky() {
            try {
              /* 이미 통합 고정바면 풀 remount 생략 — 로딩 중 두둑 흔들림 주원인 */
              if (stickyAlreadyHealthy()) {
                if (typeof win.__dashboardMacScheduleSync === 'function') {
                  win.__dashboardMacScheduleSync(30);
                }
                return;
              }
              if (typeof win.__dashboardUnpinBadFixed === 'function') {
                try { win.__dashboardUnpinBadFixed(); } catch (eUn) {}
              }
              win.__dashboardIpadFreezeLayout = false;
              try { doc.documentElement.classList.add('dashboard-tabs-unified'); } catch (eU) {}
              if (typeof win.__dashboardFixDuplicateTabs === 'function') {
                win.__dashboardFixDuplicateTabs(true);
              }
              if (typeof win.__dashboardEnsureTabsVisible === 'function') {
                win.__dashboardEnsureTabsVisible();
              }
              if (typeof win.__dashboardEnsureCloudStickyTabs === 'function') {
                var markers = doc.querySelectorAll('#sticky-marker');
                var marker = null;
                for (var i = markers.length - 1; i >= 0; i--) {
                  if (markers[i].isConnected) { marker = markers[i]; break; }
                }
                var fb = marker
                  ? (marker.closest('.dashboard-filter-sticky') ||
                     marker.closest('div[data-testid="stVerticalBlockBorderWrapper"]'))
                  : null;
                if (fb) {
                  fb.classList.add('dashboard-filter-sticky-with-tabs');
                  win.__dashboardEnsureCloudStickyTabs(fb);
                }
              }
              if (typeof win.__dashboardMacScheduleSync === 'function') {
                win.__dashboardMacScheduleSync(0);
              }
              if (typeof win.__dashboardIpadScheduleSync === 'function') {
                win.__dashboardIpadScheduleSync(0);
              }
              if (typeof win.__dashboardIpadPin === 'function') {
                try { win.__dashboardIpadPin(); } catch (ePin) {}
              }
            } catch (e) {}
          }
          if (!skipImmediate) remountSticky();
          var retries = stickyAlreadyHealthy() ? [80] : (force ? [24, 120, 400] : [40, 180]);
          retries.forEach(function (ms) {
            setTimeout(remountSticky, ms);
          });
        })();
        </script>
        """.replace("__DASH_STICKY_RESYNC_FORCE__", _force_js),
        height=0,
        width=0,
    )


def _dash_note_filter_change_for_heavy_tabs() -> bool:
    """상단 필터가 바뀐 run이면 True. heavy 탭 defer 판단용 플래그도 갱신."""
    sig = _dash_top_filter_sig_now()
    prev = st.session_state.get("_dash_filter_sig_heavy")
    changed = prev is not None and prev != sig
    st.session_state["_dash_filter_sig_heavy"] = sig
    st.session_state["_dash_filter_changed_flag"] = changed
    return changed


def _dash_tab_limit() -> int:
    return 12 if _is_streamlit_cloud() else 15


def _dash_parse_tab_idx(raw) -> int | None:
    if raw is None or isinstance(raw, bool):
        return None
    try:
        n = int(str(raw).strip())
    except (TypeError, ValueError):
        return None
    if n < 0 or n > _dash_tab_limit():
        return None
    return n


def _dash_active_tab_idx() -> int | None:
    """보고 있는 메인 탭. 마지막 클릭이 우선이고, 없으면 처음 요청의 cookie."""
    seen = _dash_parse_tab_idx(st.session_state.get("_dash_seen_tab"))
    if seen is not None:
        return seen
    try:
        cookies = getattr(st.context, "cookies", None)
        if cookies is None:
            return None
        n = _dash_parse_tab_idx(cookies.get("dash_active_tab"))
    except Exception:
        return None
    if n is not None:
        st.session_state["_dash_seen_tab"] = n
    return n


def _dash_tab_is_open(tab_idx: int) -> bool:
    """이 탭을 그릴지. 아직 어느 탭인지 모르면 전부 연다."""
    if st.session_state.pop(f"_dash_force_tab_{tab_idx}", None):
        st.session_state["_dash_seen_tab"] = int(tab_idx)
        return True
    active = _dash_active_tab_idx()
    if active is None:
        return True
    return active == int(tab_idx)


def _dash_force_open_tab(tab_idx: int) -> None:
    st.session_state["_dash_seen_tab"] = int(tab_idx)
    st.session_state[f"_dash_force_tab_{int(tab_idx)}"] = True


def _dash_remember_tab(tab_idx: int) -> None:
    """탭을 옮긴 번호만 남긴다. 화면은 다시 그리지 않는다."""
    st.session_state["_dash_seen_tab"] = int(tab_idx)


@st.fragment
def _dash_tab_memory_fragment() -> None:
    """탭 번호만 받는 작은 조각. 본문 탭은 건드리지 않는다."""
    st.markdown(
        """<style>
        div[class*="st-key-_dash_remember_tab_"] {
          display: none !important; height: 0 !important; margin: 0 !important; padding: 0 !important;
        }
        </style>""",
        unsafe_allow_html=True,
    )
    for _i in range(16):
        st.button(
            "탭기억",
            key=f"_dash_remember_tab_{_i}",
            on_click=_dash_remember_tab,
            args=(_i,),
        )


def _dash_backup_session_keys(store_key: str, prefixes: tuple[str, ...]) -> None:
    bak: dict = {}
    for k, v in list(st.session_state.items()):
        if not isinstance(k, str) or k == store_key:
            continue
        if any(k.startswith(p) for p in prefixes):
            bak[k] = v
    st.session_state[store_key] = bak


def _dash_restore_session_keys(store_key: str) -> None:
    bak = st.session_state.get(store_key)
    if not isinstance(bak, dict):
        return
    widget_fn = None
    if store_key == "_dash_bak_market":
        widget_fn = _dash_is_mr_widget_key
    elif store_key == "_dash_bak_letter":
        widget_fn = _dash_is_pi_widget_key
    elif store_key == "_dash_bak_worklog":
        widget_fn = _dash_is_wl_widget_key
    if widget_fn is not None:
        bak = {k: v for k, v in bak.items() if not widget_fn(k)}
        st.session_state[store_key] = bak
    for k, v in bak.items():
        if widget_fn is not None and widget_fn(k):
            continue
        if k not in st.session_state:
            st.session_state[k] = v
    # 업무일지: 상단 필터 rerun 때 미저장 초안(거래처/내용/익일/특이)을 지우지 않는다.
    # 시장조사·공문은 기존처럼 위젯 키를 비워 이중 instantiate를 막는다.
    if widget_fn is not None and store_key != "_dash_bak_worklog":
        for k in list(st.session_state.keys()):
            if widget_fn(k):
                st.session_state.pop(k, None)


def _dash_skip_inactive_on_filter(tab_idx: int) -> bool:
    """상단 필터가 바뀐 실행만 다른 탭을 건너뛴다. 탭 이동은 이미 그린 화면을 연다."""
    if not st.session_state.get("_dash_filter_changed_flag"):
        return False
    if _dash_tab_is_open(tab_idx):
        return False
    return True


def _dash_inactive_tab_keep(tab_idx: int) -> None:
    """본문은 그리지 않는다. 불러오기 버튼은 탭 줄 앞에 항상 있다."""
    return None


def _dash_repaint_advance(idx: int) -> None:
    """이름 필터로 쌓아 둔 탭이 끝나면 다음 탭 번호만 남긴다."""
    queue = [int(i) for i in (st.session_state.get("_dash_repaint_queue") or [])]
    if not queue or queue[0] != int(idx):
        return
    queue = queue[1:]
    st.session_state["_dash_repaint_queue"] = queue
    st.session_state["_dash_repaint_emit"] = int(queue[0]) if queue else 0


def _dash_mount_tab_paint(idx: int, render) -> None:
    """탭 본문을 조각으로 그린다. 이름 필터는 이 조각만 다시 연다."""

    @st.fragment
    def _dash_tab_paint() -> None:
        st.button(
            "탭다시그리기",
            key=f"_dash_repaint_tab_{int(idx)}",
            on_click=_dash_repaint_advance,
            args=(int(idx),),
        )
        render()
        if "_dash_repaint_emit" in st.session_state:
            _emit = st.session_state.pop("_dash_repaint_emit")
            if _emit:
                _dash_click_repaint_tabs([int(_emit)])

    _dash_tab_paint()


def _dash_refresh_name_view(selected_staff, selected_client, selected_item) -> None:
    """담당자·거래처·품목 전역값만 다시 맞춘다. 날짜 슬라이스는 그대로 쓴다."""
    global df_base, df_client_filtered, df_f
    global pivot_m_total, client_item_qty_pivot, sales_p, qty_p, unit_price_p
    global staff_pivot, df_detail, years, desired_order, pivot_m_client
    global cur_month_sales_total, prev_month_sales_total, mom_rate_total
    global avg_monthly_sales_total, avg_rate_total, latest_month_str_total
    global cur_month_sales_client, prev_month_sales_client, mom_rate_client
    global avg_monthly_sales_client, avg_rate_client, latest_month_str_client
    global staff_debt_df, filtered_debt_df, client_addr
    if full_df is None or getattr(full_df, "empty", True):
        return
    globals()["selected_staff"] = list(selected_staff or [])
    globals()["selected_item"] = list(selected_item or [])
    globals()["selected_client"] = selected_client or "전체 거래처"
    globals()["selected_client_names"] = _dash_active_client_names()
    df_base = st.session_state.get("_dash_date_slice_df", full_df)
    df_client_filtered = st.session_state.get("_dash_client_slice_df", df_base)
    if not isinstance(df_client_filtered, pd.DataFrame):
        df_client_filtered = df_base
    df_f = (
        df_client_filtered[df_client_filtered["품목명"].isin(selected_item)]
        if selected_item
        else df_client_filtered
    )
    start_date = st.session_state.get("dash_filter_start", "200101")
    end_date = st.session_state.get("dash_filter_end", "261231")
    _manual_tok = _manual_staff_map_cache_token()
    _base_ck = _dash_base_pivot_cache_key(
        start_date, end_date, sales_file_meta, _manual_tok
    )
    _base_store = st.session_state.setdefault("_dash_base_pivot_store", {})
    if _base_ck not in _base_store:
        _base_store[_base_ck] = _dash_compute_base_pivot_bundle(
            df_base, full_df, all_months
        )
        while len(_base_store) > 8:
            _base_store.pop(next(iter(_base_store)))
    _bb = _base_store[_base_ck]
    _pivot_ck = _dash_pivot_cache_key(
        _dash_client_cache_token(_dash_active_client_names()),
        selected_staff,
        selected_item,
        start_date,
        end_date,
        sales_file_meta,
        _manual_tok,
    )
    _pivot_store = st.session_state.setdefault("_dash_pivot_store", {})
    if _pivot_ck not in _pivot_store:
        _pivot_store[_pivot_ck] = _dash_compute_client_pivot_bundle(
            df_client_filtered, df_f, _bb["years"], all_months
        )
        while len(_pivot_store) > 32:
            _pivot_store.pop(next(iter(_pivot_store)))
    _cb = _pivot_store[_pivot_ck]
    _pb = dict(_bb)
    _pb.update(_cb)
    years = _pb["years"]
    desired_order = _pb["desired_order"]
    pivot_m_total = _pb["pivot_m_total"]
    client_item_qty_pivot = _pb["client_item_qty_pivot"]
    sales_p = _pb["sales_p"]
    qty_p = _pb["qty_p"]
    unit_price_p = _pb["unit_price_p"]
    pivot_m_client = _pb.get("pivot_m_client")
    if pivot_m_client is None:
        pivot_m_client = _yearly_monthly_pivot(df_client_filtered, all_months, years)
        _cb["pivot_m_client"] = pivot_m_client
    staff_pivot = _pb["staff_pivot"]
    df_detail = _pb["df_detail"]
    cur_month_sales_total = _pb["cur_month_sales_total"]
    prev_month_sales_total = _pb["prev_month_sales_total"]
    mom_rate_total = _pb["mom_rate_total"]
    avg_monthly_sales_total = _pb["avg_monthly_sales_total"]
    avg_rate_total = _pb["avg_rate_total"]
    latest_month_str_total = _pb["latest_month_str_total"]
    cur_month_sales_client = _pb["cur_month_sales_client"]
    prev_month_sales_client = _pb["prev_month_sales_client"]
    mom_rate_client = _pb["mom_rate_client"]
    avg_monthly_sales_client = _pb["avg_monthly_sales_client"]
    avg_rate_client = _pb["avg_rate_client"]
    latest_month_str_client = _pb["latest_month_str_client"]
    _debt_data_sig = (
        st.session_state.get("_debt_applied_sha") or debt_bytes_fingerprint(debt_bytes),
        debt_frame_fingerprint(debt_df),
    )
    _debt_staff_sig = (tuple(selected_staff or ()), _debt_data_sig)
    if (
        st.session_state.get("_dash_debt_staff_sig") != _debt_staff_sig
        or "_dash_staff_debt_df" not in st.session_state
    ):
        st.session_state["_dash_debt_staff_sig"] = _debt_staff_sig
        if not debt_df.empty:
            if selected_staff:
                valid_staff_clients = full_df[full_df["담당자"].isin(selected_staff)][
                    "거래처"
                ].unique()
                st.session_state["_dash_staff_debt_df"] = debt_df[
                    debt_df["거래처"].isin(valid_staff_clients)
                ]
            else:
                st.session_state["_dash_staff_debt_df"] = debt_df
        else:
            st.session_state["_dash_staff_debt_df"] = pd.DataFrame()
    staff_debt_df = st.session_state.get("_dash_staff_debt_df", pd.DataFrame())
    _client_names_now = _dash_active_client_names()
    _debt_filter_sig = (_debt_staff_sig, tuple(_client_names_now))
    if (
        st.session_state.get("_dash_debt_filter_sig") != _debt_filter_sig
        or "_dash_filtered_debt_df" not in st.session_state
    ):
        st.session_state["_dash_debt_filter_sig"] = _debt_filter_sig
        st.session_state["_dash_filtered_debt_df"] = _dash_slice_debt(
            staff_debt_df, _client_names_now
        )
    filtered_debt_df = st.session_state.get("_dash_filtered_debt_df", pd.DataFrame())
    client_addr = _dash_format_client_address(_client_names_now, addr_dict)


def _dash_replay_open_tab(selected_staff, selected_client, selected_item) -> None:
    """담당자·거래처·품목이 바뀌면 지금 보고 있는 관련 탭만 다시 그린다.

    예전에는 거래처·품목·상세·채권(1~4)을 연쇄로 눌러 상단 검색마다 로딩이 길었다.
    안 보이는 탭은 다음에 열 때 remount 한다.
    """
    client_now = selected_client or "전체 거래처"
    item_now = tuple(selected_item or ())
    staff_now = tuple(selected_staff or ())
    sig = (staff_now, client_now, item_now)
    prev = st.session_state.get("_dash_name_replay_prev")
    st.session_state["_dash_name_replay_prev"] = sig
    changed = not isinstance(prev, tuple) or len(prev) < 3
    staff_changed = changed or tuple(prev[0] or ()) != staff_now
    client_changed = changed or prev[1] != client_now
    item_changed = changed or tuple(prev[2] or ()) != item_now
    if not (staff_changed or client_changed or item_changed):
        return
    # 1 거래처 분석, 2 품목·단가, 3 담당자·거래상세, 4 채권. 요약·지도·재고는 다시 열지 않는다.
    targets: set[int] = set()
    if staff_changed or client_changed:
        targets.update((1, 2, 3, 4))
    elif item_changed:
        targets.update((1, 2))
    if not targets:
        return
    # 다른 탭은 다음에 열 때 새 필터로 remount
    st.session_state["_dash_filter_changed_flag"] = True
    _dash_mark_tabs_skipped(True)
    active = _dash_active_tab_idx()
    if active is None or int(active) not in targets:
        st.session_state.pop("_dash_repaint_queue", None)
        return
    st.session_state["_dash_repaint_queue"] = [int(active)]
    _dash_click_repaint_tabs([int(active)])


def _dash_click_repaint_tabs(indices: list[int]) -> None:
    """숨은 다시그리기 버튼을 한 탭씩 누른다. 번호가 바뀌면 스크립트가 다시 실행된다."""
    ids = [int(i) for i in indices]
    if not ids:
        return
    nonce = int(st.session_state.get("_dash_repaint_nonce") or 0) + 1
    st.session_state["_dash_repaint_nonce"] = nonce
    target_js = ",".join(str(i) for i in ids)
    inner = (
        "(function(){var ids=["
        + target_js
        + "];var gen=(window.__dashRepaintGen=(window.__dashRepaintGen||0)+1);"
        "var i=0,tries=0;"
        "function idle(){var st=document.querySelector('[data-test-script-state]');"
        "return !st||st.getAttribute('data-test-script-state')!=='running';}"
        "function go(){if(gen!==window.__dashRepaintGen||i>=ids.length)return;"
        "if(!idle()){setTimeout(go,80);return;}"
        "setTimeout(function(){if(gen!==window.__dashRepaintGen)return;"
        "if(!idle()){setTimeout(go,80);return;}"
        "var btn=document.querySelector('[class*=\"st-key-_dash_repaint_tab_'+ids[i]+'\"] button');"
        "if(!btn){i+=1;tries=0;setTimeout(go,40);return;}"
        "btn.click();var seen=false;"
        "var watch=function(n){if(gen!==window.__dashRepaintGen)return;"
        "if(!idle())seen=true;"
        "if(seen&&idle()){i+=1;tries=0;setTimeout(go,160);return;}"
        "if(!seen&&n>=8){tries+=1;if(tries<4){setTimeout(go,120);return;}"
        "i+=1;tries=0;setTimeout(go,40);return;}"
        "setTimeout(function(){watch(n+1);},80);};watch(0);},280);}"
        "setTimeout(go,60);})();"
    )
    components.html(
        f"<script data-n=\"{nonce}\">(function(){{var s=window.parent.document.createElement('script');"
        f"s.textContent={json.dumps(inner)};"
        "window.parent.document.documentElement.appendChild(s);})();</script>",
        height=0,
    )


def _dash_should_defer_light_tab(tab_idx: int) -> bool:
    """상단 필터가 바뀌었고 보고 있지 않은 지도·재고·수익성만 건너뛴다."""
    if not st.session_state.get("_dash_filter_changed_flag"):
        return False
    if _dash_tab_is_open(tab_idx):
        return False
    return True


def _dash_defer_light_tab_stub(title: str, tab_idx: int) -> None:
    _dash_inactive_tab_keep(tab_idx)


def _dash_should_defer_heavy_tab(tab_idx: int) -> bool:
    """상단 필터가 바뀌었고 보고 있지 않은 업무일지·시장조사·메일만 건너뛴다.

    새로고침마다 활성 탭만 그리면 remount 레이스로 시장조사·메일이 빈 화면이 된다.
    평소에는 세 탭을 모두 그려 두고, 필터 변경 시에만 stub → 탭 클릭 remount.
    """
    if st.session_state.get("_dash_filter_changed_flag") and not _dash_tab_is_open(tab_idx):
        return True
    mounted = st.session_state.setdefault("_dash_heavy_mounted", {})
    for i in (_DASH_TAB_WORKLOG, _DASH_TAB_MARKET, _DASH_TAB_LETTER):
        mounted[i] = True
    st.session_state["_dash_heavy_warmed"] = True
    mounted[int(tab_idx)] = True
    return False


def _dash_defer_heavy_stub(title: str, tab_idx: int, backup_key: str, prefixes: tuple[str, ...]) -> None:
    _dash_backup_session_keys(backup_key, prefixes)
    _dash_inactive_tab_keep(tab_idx)


def _dash_mark_tabs_skipped(skipped: bool) -> None:
    """필터로 다른 탭을 비운 실행만 탭 클릭이 다시 그리게 한다."""
    components.html(
        f"""
        <script>
        window.parent.__dashTabsSkipped = {"true" if skipped else "false"};
        </script>
        """,
        height=0,
    )


def _dash_install_tab_opener() -> None:
    """탭 클릭 리스너는 부모 문서에 둔다. 필터 fragment 재실행에는 다시 넣지 않는다."""
    components.html(
        """
        <script>
        (function () {
          var doc = window.parent.document;
          if (doc.__dashReloadGuardVer === 27) return;
          var s = doc.createElement("script");
          s.textContent = [
            "(function(){",
            "if (document.__dashReloadGuardVer === 27) return;",
            "document.__dashReloadGuardVer = 27;",
            "window.__dashHeavyTabs=window.__dashHeavyTabs||{9:1,10:1,11:1};",
            "var origClick=HTMLElement.prototype.click;",
            "HTMLElement.prototype.click=function(){",
            "try{",
            "var host=this.closest&&this.closest('[class*=\\"st-key-_dash_reload_tab_\\"]');",
            "if(host && !window.__dashTabsSkipped) return;",
            "}catch(eG){}",
            "return origClick.apply(this, arguments);",
            "};",
            "if (document.__dashActiveTabCookieVer >= 25) return;",
            "document.__dashActiveTabCookieVer = 25;",
            "function clickRemount(idx){",
            "var btn=document.querySelector('[class*=\\"st-key-_dash_reload_tab_'+idx+'\\"] button');",
            "if(!btn) return false; try{btn.click();}catch(e){} return true;",
            "}",
            "function clickRemember(idx){",
            "var btn=document.querySelector('[class*=\\"st-key-_dash_remember_tab_'+idx+'\\"] button');",
            "if(!btn) return false; try{btn.click();}catch(e){} return true;",
            "}",
            "function openTab(idx){",
            "if(idx<0) return;",
            "document.cookie='dash_active_tab='+idx+'; path=/; max-age=31536000; SameSite=Lax';",
            "window.__dashPendingTab=idx;",
            "var now=Date.now(); var prev=window.__dashTabClickAt||{};",
            "if(prev.idx===idx && now-(prev.t||0)<800) return;",
            "window.__dashTabClickAt={idx:idx,t:now};",
            "if(!window.__dashTabsSkipped) return;",
            "setTimeout(function(){clickRemount(idx);},40);",
            "}",
            "function flushPendingTab(ev){",
            "var idx=window.__dashPendingTab;",
            "if(idx==null||idx===window.__dashSentTab) return;",
            "var t=ev.target; if(!t||!t.closest) return;",
            "if(t.closest('[role=\\"tab\\"]')) return;",
            "if(t.closest('[class*=\\"st-key-_dash_remember_tab_\\"]')) return;",
            "if(t.closest('[class*=\\"st-key-_dash_reload_tab_\\"]')) return;",
            "if(!t.closest('[data-testid=\\"stSelectbox\\"],[data-testid=\\"stDateInput\\"],[data-testid=\\"stTextInput\\"],[data-testid=\\"stMultiSelect\\"],[data-testid=\\"stCheckbox\\"],[data-testid=\\"stRadio\\"],[data-testid=\\"stButton\\"]')) return;",
            "window.__dashSentTab=idx; window.__dashPendingTab=null;",
            "clickRemember(idx);",
            "}",
            "window.__dashOpenTab=openTab;",
            "document.addEventListener('pointerdown',function(ev){",
            "try{flushPendingTab(ev);}catch(eF){}",
            "},true);",
            "document.addEventListener('click',function(ev){",
            "try{",
            "var t=ev.target&&ev.target.closest&&ev.target.closest('[role=\\"tab\\"]');",
            "if(!t) return;",
            "var list=t.closest('[role=\\"tablist\\"]'); if(!list) return;",
            "var tabs=list.querySelectorAll('[role=\\"tab\\"]'); var idx=-1,i;",
            "for(i=0;i<tabs.length;i++) if(tabs[i]===t){idx=i;break;}",
            "openTab(idx);",
            "}catch(e2){}",
            "},true);",
            "setTimeout(function(){",
            "if(window.__dashTabBootDone) return;",
            "window.__dashTabBootDone=1;",
            "var lists=document.querySelectorAll('[role=\\"tablist\\"]');",
            "var list=null,i,n,best=0;",
            "for(i=0;i<lists.length;i++){n=lists[i].querySelectorAll('[role=\\"tab\\"]').length; if(n>best){best=n; list=lists[i];}}",
            "if(!list) return;",
            "var tabs=list.querySelectorAll('[role=\\"tab\\"]');",
            "var selected=-1;",
            "for(i=0;i<tabs.length;i++) if(tabs[i].getAttribute('aria-selected')==='true'){selected=i; break;}",
            "if(selected<0) return;",
            "clickRemember(selected);",
            "var panel=document.querySelector('[role=\\"tabpanel\\"]:not([hidden])');",
            "if(panel && (panel.innerText||'').trim().length>40) return;",
            "openTab(selected);",
            "},120);",
            "})();"
          ].join("\\n");
          doc.documentElement.appendChild(s);
        })();
        </script>
        """,
        height=0,
    )


def inject_dash_active_tab_cookie_script(*, min_tabs: int = 10, heavy_indices: tuple[int, ...] = (9,)) -> None:
    """메인 탭 선택 → cookie + deferred stub 자동 「화면 불러오기」.

    세션 1회 주입 — click 리스너는 parent document에 유지.
    """
    heavy_js = ", ".join(str(i) for i in heavy_indices) or "-1"
    components.html(
        f"""
        <script>
        (function () {{
          var doc = window.parent.document;
          try {{
            if (window.parent.__gcEvpickObs) {{
              window.parent.__gcEvpickObs.disconnect();
              window.parent.__gcEvpickObs = null;
            }}
          }} catch (eObs) {{}}
          var COOKIE = 'dash_active_tab';
          var HEAVY = [{heavy_js}];
          function mainTabList() {{
            var lists = doc.querySelectorAll('[role="tablist"]');
            var best = null, bestN = 0, i, n, el, st;
            /* 필터 안 장착 탭줄 우선, display:none 숨김 목록은 후순위 */
            for (i = 0; i < lists.length; i++) {{
              el = lists[i];
              n = el.querySelectorAll('[role="tab"]').length;
              if (n < 4) continue;
              if (el.classList && el.classList.contains('dashboard-tabs-in-filter')) {{
                if (n > bestN) {{ bestN = n; best = el; }}
                continue;
              }}
              try {{
                st = window.parent.getComputedStyle(el);
                if (st && (st.display === 'none' || st.visibility === 'hidden')) continue;
              }} catch (eSt) {{}}
              if (n >= {min_tabs} && n > bestN) {{ bestN = n; best = el; }}
              else if (!best && n > bestN) {{ bestN = n; best = el; }}
            }}
            return best;
          }}
          function clickRemountForTab(idx) {{
            var sel = '[class*="st-key-_dash_reload_tab_' + idx + '"] button';
            var btn = doc.querySelector(sel);
            if (btn) {{
              try {{ btn.click(); }} catch (eClick) {{}}
              return true;
            }}
            return false;
          }}
          function writeIdx(triggerRemount) {{
            try {{
              var list = mainTabList();
              if (!list) return;
              var tabs = list.querySelectorAll('[role="tab"]');
              var idx = -1;
              for (var i = 0; i < tabs.length; i++) {{
                if (tabs[i].getAttribute('aria-selected') === 'true') {{ idx = i; break; }}
              }}
              if (idx < 0) return;
              doc.cookie = COOKIE + '=' + idx + '; path=/; max-age=31536000; SameSite=Lax';
              /* 숨은 불러오기 버튼이 있을 때만 remount (필터 때 건너뛴 탭) */
              var sel = '[class*="st-key-_dash_reload_tab_' + idx + '"] button';
              if (!doc.querySelector(sel)) return;
              function kickSticky() {{
                try {{
                  var w = window.parent;
                  if (typeof w.__dashboardMacScheduleSync === 'function') w.__dashboardMacScheduleSync(0);
                  if (typeof w.__dashboardIpadScheduleSync === 'function') w.__dashboardIpadScheduleSync(0);
                }} catch (eKs) {{}}
              }}
              function clickNow() {{
                var now = Date.now();
                var prev = window.parent.__dashTabClickAt || {{}};
                if (prev.idx === idx && now - (prev.t || 0) < 800) return;
                window.parent.__dashTabClickAt = {{ idx: idx, t: now }};
                if (clickRemountForTab(idx)) kickSticky();
              }}
              if (triggerRemount) {{
                setTimeout(clickNow, 40);
                return;
              }}
              /* 이미 본문이 그려진 활성 탭은 부트 remount 생략(메일 이중 로딩 방지) */
              try {{
                var panel = doc.querySelector('[role="tabpanel"]:not([hidden])');
                if (panel && (panel.innerText || '').trim().length > 40) return;
              }} catch (ePanel) {{}}
              var bootKey = 'dash_tab_boot_v20_' + idx;
              try {{
                if (!sessionStorage.getItem(bootKey)) {{
                  sessionStorage.setItem(bootKey, '1');
                  setTimeout(clickNow, 80);
                }}
              }} catch (eBoot) {{}}
            }} catch (e1) {{}}
          }}
          window.parent.__dashWriteTabIdx = writeIdx;
          writeIdx(false);
          setTimeout(function () {{ writeIdx(false); }}, 120);
        }})();
        </script>
        """,
        height=0,
    )


def _dash_compute_base_pivot_bundle(df_base, full_df, all_months):
    """df_base 기준 공통 피벗·전체 지표 (필터 거래처 변경 시 재사용)."""
    raw_years = sorted(full_df["연도"].unique()) if "연도" in full_df.columns else ["2026"]
    years = sorted(raw_years, reverse=True)
    desired_order = [f"{y[2:]}년 {m}" for y in years for m in all_months]
    pivot_m_total = _yearly_monthly_pivot(df_base, all_months, years)
    staff_pivot = cached_staff_pivot(df_base, desired_order)
    df_total_monthly = df_base.groupby(df_base["매출일_dt"].dt.to_period("M"))[
        "매출액"
    ].sum()
    if not df_total_monthly.empty:
        latest_period_total = df_total_monthly.index.max()
        cur_month_sales_total = df_total_monthly.loc[latest_period_total]
        prev_period_total = latest_period_total - 1
        prev_month_sales_total = df_total_monthly.get(prev_period_total, 0.0)
        mom_rate_total = (
            (cur_month_sales_total - prev_month_sales_total)
            / prev_month_sales_total
            * 100
            if prev_month_sales_total > 0
            else 0.0
        )
        avg_monthly_sales_total = df_total_monthly.mean()
        avg_rate_total = (
            (cur_month_sales_total - avg_monthly_sales_total)
            / avg_monthly_sales_total
            * 100
            if avg_monthly_sales_total > 0
            else 0.0
        )
        latest_month_str_total = latest_period_total.strftime("%Y년 %m월")
    else:
        cur_month_sales_total = 0.0
        prev_month_sales_total = 0.0
        mom_rate_total = 0.0
        avg_monthly_sales_total = 0.0
        avg_rate_total = 0.0
        latest_month_str_total = "-"
    return {
        "years": years,
        "desired_order": desired_order,
        "pivot_m_total": pivot_m_total,
        "staff_pivot": staff_pivot,
        "cur_month_sales_total": cur_month_sales_total,
        "prev_month_sales_total": prev_month_sales_total,
        "mom_rate_total": mom_rate_total,
        "avg_monthly_sales_total": avg_monthly_sales_total,
        "avg_rate_total": avg_rate_total,
        "latest_month_str_total": latest_month_str_total,
    }


def _dash_compute_client_pivot_bundle(df_client_filtered, df_f, years, all_months):
    """거래처·품목 필터 결과 피벗·거래처 지표."""
    client_item_qty_pivot = _client_item_qty_pivot_compute(
        df_client_filtered, years, all_months
    )
    sales_p, qty_p, unit_price_p = _tab3_pivots_compute(df_f, years, all_months)
    pivot_m_client = _yearly_monthly_pivot(df_client_filtered, all_months, years)
    detail_cols = [
        "매출일_dt",
        "담당자",
        "거래처",
        "품목명",
        "출고량",
        "단가",
        "매출액",
    ]
    df_detail = (
        df_f[detail_cols] if not df_f.empty else pd.DataFrame(columns=detail_cols)
    )
    if not df_client_filtered.empty:
        df_client_monthly = (
            df_client_filtered.groupby(
                df_client_filtered["매출일_dt"].dt.to_period("M")
            )["매출액"].sum()
        )
        latest_period_client = df_client_monthly.index.max()
        cur_month_sales_client = df_client_monthly.loc[latest_period_client]
        prev_period_client = latest_period_client - 1
        prev_month_sales_client = df_client_monthly.get(prev_period_client, 0.0)
        mom_rate_client = (
            (cur_month_sales_client - prev_month_sales_client)
            / prev_month_sales_client
            * 100
            if prev_month_sales_client > 0
            else 0.0
        )
        avg_monthly_sales_client = df_client_monthly.mean()
        avg_rate_client = (
            (cur_month_sales_client - avg_monthly_sales_client)
            / avg_monthly_sales_client
            * 100
            if avg_monthly_sales_client > 0
            else 0.0
        )
        latest_month_str_client = latest_period_client.strftime("%Y년 %m월")
    else:
        cur_month_sales_client = 0.0
        prev_month_sales_client = 0.0
        mom_rate_client = 0.0
        avg_monthly_sales_client = 0.0
        avg_rate_client = 0.0
        latest_month_str_client = "-"
    return {
        "client_item_qty_pivot": client_item_qty_pivot,
        "sales_p": sales_p,
        "qty_p": qty_p,
        "unit_price_p": unit_price_p,
        "pivot_m_client": pivot_m_client,
        "df_detail": df_detail,
        "cur_month_sales_client": cur_month_sales_client,
        "prev_month_sales_client": prev_month_sales_client,
        "mom_rate_client": mom_rate_client,
        "avg_monthly_sales_client": avg_monthly_sales_client,
        "avg_rate_client": avg_rate_client,
        "latest_month_str_client": latest_month_str_client,
    }


def _dash_compute_pivot_bundle(df_base, df_client_filtered, df_f, full_df, all_months):
    """필터 조합별 피벗·지표 (세션 캐시용 — 거래처 재선택 시 즉시 복원)."""
    base = _dash_compute_base_pivot_bundle(df_base, full_df, all_months)
    client = _dash_compute_client_pivot_bundle(
        df_client_filtered, df_f, base["years"], all_months
    )
    out = dict(base)
    out.update(client)
    return out


# ==========================================
# 4. 피벗 및 지표 계산 연산 캐싱 (최적화)
# ==========================================
def _yearly_monthly_pivot(data_df, all_months, years):
    if data_df is None or data_df.empty:
        return pd.DataFrame(0, index=all_months, columns=[str(y) for y in years])
    pvt = data_df.pivot_table(
        index="월", columns="연도", values="매출액", aggfunc="sum"
    ).fillna(0) / 10000
    pvt = pvt.reindex(index=all_months, fill_value=0)
    all_yrs = [str(y) for y in years]
    pvt = pvt.reindex(columns=all_yrs, fill_value=0)
    return pvt


@st.cache_data
def cached_get_yearly_monthly_pivot(data_df, all_months, years):
    return _yearly_monthly_pivot(data_df, all_months, years)
@st.cache_data
def cached_get_item_pivot(data_df, item_name, metric, all_months, years):
    return _item_pivot_compute(data_df, item_name, metric, all_months, years)


def _item_pivot_compute(data_df, item_name, metric, all_months, years):
    if data_df is None or data_df.empty:
        return pd.DataFrame(0, index=all_months, columns=[str(y) for y in years])
        
    df_item = data_df[data_df["품목명"] == item_name]
    if df_item.empty:
        return pd.DataFrame(0, index=all_months, columns=[str(y) for y in years])
        
    if metric == "매출액 (만원)":
        pvt = df_item.pivot_table(index="월", columns="연도", values="매출액", aggfunc="sum").fillna(0) / 10000
    elif "출고량" in metric:
        pvt = df_item.pivot_table(index="월", columns="연도", values="출고량", aggfunc="sum").fillna(0)
        target_bulks = ["CO2 (kg, Bulk)", "N2 (kg, Bulk)", "O2 (kg, Bulk)", "AR (kg, Bulk)"]
        if item_name in target_bulks:
            pvt = pvt / 1000
    elif metric == "총매출 대비 비중 (%)":
        pvt_item = df_item.pivot_table(index="월", columns="연도", values="매출액", aggfunc="sum").fillna(0)
        pvt_total = data_df.pivot_table(index="월", columns="연도", values="매출액", aggfunc="sum").fillna(0)
        pvt = (pvt_item / pvt_total.replace(0, np.nan) * 100).fillna(0)
    else:
        pvt = pd.DataFrame(0, index=all_months, columns=[str(y) for y in years])
        
    pvt = pvt.reindex(index=all_months, fill_value=0)
    all_yrs = [str(y) for y in years]
    pvt = pvt.reindex(columns=all_yrs, fill_value=0)
    return pvt


def _calendar_week_of_month(day):
    """월 내 주차: 1~7→1주, 8~14→2주, 15~21→3주, 22~31→4주."""
    try:
        d = int(day)
    except (TypeError, ValueError):
        return "4주"
    if d <= 7:
        return "1주"
    if d <= 14:
        return "2주"
    if d <= 21:
        return "3주"
    return "4주"


@st.cache_data
def cached_get_item_week_pivot(data_df, item_name, metric, year, all_months):
    """품목·연도 기준 월(행) × 주차(열: 1~4주) 피벗. 사용량 비교용."""
    week_cols = ["1주", "2주", "3주", "4주"]
    empty = pd.DataFrame(0.0, index=all_months, columns=week_cols)
    if data_df is None or data_df.empty or not item_name or not year:
        return empty
    if "매출일_dt" not in data_df.columns:
        return empty
    yr = str(year)
    df = data_df[
        (data_df["품목명"] == item_name) & (data_df["연도"].astype(str) == yr)
    ].copy()
    if df.empty:
        return empty
    df = df.dropna(subset=["매출일_dt"])
    if df.empty:
        return empty
    df["주차"] = df["매출일_dt"].dt.day.map(_calendar_week_of_month)
    if metric == "매출액 (만원)":
        pvt = (
            df.pivot_table(index="월", columns="주차", values="매출액", aggfunc="sum")
            .fillna(0)
            / 10000
        )
    elif "출고량" in str(metric):
        pvt = df.pivot_table(
            index="월", columns="주차", values="출고량", aggfunc="sum"
        ).fillna(0)
        target_bulks = [
            "CO2 (kg, Bulk)",
            "N2 (kg, Bulk)",
            "O2 (kg, Bulk)",
            "AR (kg, Bulk)",
        ]
        if item_name in target_bulks:
            pvt = pvt / 1000
    elif "비중" in str(metric):
        # 해당 월 품목 합 대비 주차별 비중(%) — 행 합 ≈ 100
        pvt_amt = df.pivot_table(
            index="월", columns="주차", values="매출액", aggfunc="sum"
        ).fillna(0)
        row_sum = pvt_amt.sum(axis=1).replace(0, np.nan)
        pvt = (pvt_amt.div(row_sum, axis=0) * 100).fillna(0)
    else:
        pvt = df.pivot_table(
            index="월", columns="주차", values="출고량", aggfunc="sum"
        ).fillna(0)
    pvt = pvt.reindex(index=all_months, fill_value=0)
    pvt = pvt.reindex(columns=week_cols, fill_value=0)
    return pvt


@st.cache_data
def cached_get_item_month_week_year(data_df, item_name, metric, all_months, years):
    """월×주차(행 MultiIndex) × 연도(열) — 월 행 펼침용 주간 상세."""
    week_labels = ["1주", "2주", "3주", "4주"]
    yr_cols = [str(y) for y in years]
    idx = pd.MultiIndex.from_product([all_months, week_labels], names=["월", "주차"])
    empty = pd.DataFrame(0.0, index=idx, columns=yr_cols)
    if data_df is None or data_df.empty or not item_name:
        return empty
    if "매출일_dt" not in data_df.columns:
        return empty
    df = data_df[data_df["품목명"] == item_name].copy()
    if df.empty:
        return empty
    df = df.dropna(subset=["매출일_dt"])
    if df.empty:
        return empty
    df["연도"] = df["연도"].astype(str)
    df["주차"] = df["매출일_dt"].dt.day.map(_calendar_week_of_month)
    target_bulks = [
        "CO2 (kg, Bulk)",
        "N2 (kg, Bulk)",
        "O2 (kg, Bulk)",
        "AR (kg, Bulk)",
    ]
    if metric == "매출액 (만원)":
        pvt = (
            df.pivot_table(
                index=["월", "주차"], columns="연도", values="매출액", aggfunc="sum"
            )
            .fillna(0)
            / 10000
        )
    elif "출고량" in str(metric):
        pvt = df.pivot_table(
            index=["월", "주차"], columns="연도", values="출고량", aggfunc="sum"
        ).fillna(0)
        if item_name in target_bulks:
            pvt = pvt / 1000
    elif "비중" in str(metric):
        pvt_item = df.pivot_table(
            index=["월", "주차"], columns="연도", values="매출액", aggfunc="sum"
        ).fillna(0)
        df_all = data_df.dropna(subset=["매출일_dt"]).copy()
        df_all["연도"] = df_all["연도"].astype(str)
        df_all["주차"] = df_all["매출일_dt"].dt.day.map(_calendar_week_of_month)
        pvt_total = df_all.pivot_table(
            index=["월", "주차"], columns="연도", values="매출액", aggfunc="sum"
        ).fillna(0)
        pvt = (pvt_item / pvt_total.replace(0, np.nan) * 100).fillna(0)
    else:
        pvt = df.pivot_table(
            index=["월", "주차"], columns="연도", values="출고량", aggfunc="sum"
        ).fillna(0)
    pvt.columns = pvt.columns.astype(str)
    pvt = pvt.reindex(index=idx, fill_value=0)
    pvt = pvt.reindex(columns=yr_cols, fill_value=0)
    return pvt


def _styler_heatmap_colors(data_df, cmap_name="Blues"):
    """style_with_sum / st.dataframe 과 동일한 background_gradient 색·글자색.
    returns dict[(row_label, col_label)] -> (bg_hex, fg_hex)
    """
    out = {}
    if data_df is None or getattr(data_df, "empty", True):
        return out
    try:
        num = data_df.apply(pd.to_numeric, errors="coerce").fillna(0.0)
        if num.empty:
            return out
        name = cmap_name if cmap_name in ("Blues", "Greens", "Purples") else "Blues"
        styler = num.style.background_gradient(cmap=name, axis=None)
        styler._compute()
        ctx = getattr(styler, "ctx", None) or {}
        idxs = list(num.index)
        cols = list(num.columns)
        for (r, c), props in ctx.items():
            if r >= len(idxs) or c >= len(cols):
                continue
            bg, fg = "#FFFFFF", "#31333F"
            for item in props:
                if not isinstance(item, (list, tuple)) or len(item) < 2:
                    continue
                k, v = str(item[0]).lower(), str(item[1]).strip()
                if "background" in k:
                    bg = v
                elif k == "color":
                    fg = v
            try:
                if abs(float(num.iat[r, c])) < 1e-12:
                    bg, fg = "#FFFFFF", "#31333F"
            except Exception:
                pass
            if fg.lower() in ("#000", "#000000", "black", "rgb(0, 0, 0)"):
                fg = "#31333F"
            out[(idxs[r], cols[c])] = (bg, fg)
    except Exception:
        pass
    return out


def _heatmap_cell_bg(val, vmin, vmax, cmap_name="Blues"):
    """값 → 히트맵 배경색 (#rrggbb). 폴백용."""
    try:
        v = float(val)
    except (TypeError, ValueError):
        return "#FFFFFF"
    if vmax <= vmin or abs(v) < 1e-12:
        return "#FFFFFF"
    t = float(max(0.0, min(1.0, (v - vmin) / (vmax - vmin))))
    try:
        import matplotlib.pyplot as plt

        name = cmap_name if cmap_name in ("Blues", "Greens", "Purples") else "Blues"
        cmap = plt.get_cmap(name)
        r, g, b, _a = cmap(t)
        return f"#{int(round(r * 255)):02x}{int(round(g * 255)):02x}{int(round(b * 255)):02x}"
    except Exception:
        return "#FFFFFF"


def _heatmap_text_color(bg_hex):
    """어두운 칸은 흰 글씨."""
    try:
        h = str(bg_hex or "").lstrip("#")
        if len(h) != 6:
            return "#31333F"
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
        return "#FFFFFF" if lum < 0.55 else "#31333F"
    except Exception:
        return "#31333F"


def render_month_expandable_week_table(
    month_pivot,
    week_year_pivot,
    fmt_kind="qty",
    cmap_name="Blues",
    height=460,
    *,
    emit=True,
):
    """월 행 클릭 → 1~4주 펼침/접힘. tab1 4대품목 전용.
    그라데이션=상단 Blues와 동일, 글씨 크기는 고정(부모 복사 금지·레이아웃 안정).
    iPad: table-layout auto + 가로 스크롤로 연도·숫자 잘림 방지. 맥 레이아웃 무손실.
    emit=False 이면 HTML만 반환(미리 계산용)."""
    empty_html = (
        "<div style='font-size:12px;color:#64748B;padding:8px;'>표시할 품목 데이터가 없습니다.</div>"
    )
    if month_pivot is None or month_pivot.empty:
        if not emit:
            return empty_html
        st.info("표시할 품목 데이터가 없습니다.")
        return
    week_labels = ["1주", "2주", "3주", "4주"]
    month_pivot = month_pivot.copy()
    month_pivot.columns = month_pivot.columns.astype(str)
    if week_year_pivot is not None and not week_year_pivot.empty:
        week_year_pivot = week_year_pivot.copy()
        week_year_pivot.columns = week_year_pivot.columns.astype(str)
    year_cols = sorted(list(month_pivot.columns), reverse=True)
    months = [m for m in month_pivot.index if str(m) != "연간 합계"]
    touch = False
    try:
        touch = bool(is_touch_ui())
    except Exception:
        touch = False

    def _fmt(v):
        try:
            x = float(v)
        except (TypeError, ValueError):
            return "0"
        if fmt_kind == "pct":
            return f"{x:,.0f}%"
        return f"{x:,.0f}"

    month_only = month_pivot.reindex(index=months, columns=year_cols).fillna(0.0)
    month_colors = _styler_heatmap_colors(month_only, cmap_name)
    week_colors = {}
    if week_year_pivot is not None and not week_year_pivot.empty:
        try:
            wdf = week_year_pivot.reindex(columns=year_cols).fillna(0.0)
            week_colors = _styler_heatmap_colors(wdf, cmap_name)
        except Exception:
            week_colors = {}

    month_nums = []
    for m in months:
        for y in year_cols:
            try:
                month_nums.append(float(month_only.at[m, y]))
            except Exception:
                month_nums.append(0.0)
    vmax = max(month_nums) if month_nums else 1.0
    vmin = 0.0

    def _cell_style(val, key, week=False):
        bg_fg = None
        if week and key in week_colors:
            bg_fg = week_colors[key]
        elif (not week) and key in month_colors:
            bg_fg = month_colors[key]
        if bg_fg:
            bg, fg = bg_fg
        else:
            bg = _heatmap_cell_bg(val, vmin, vmax, cmap_name)
            fg = _heatmap_text_color(bg)
        pad = "6px 8px" if not week else "5px 8px"
        fsz = "13px" if not week else "12px"
        # iPad: ellipsis 금지 · 최소폭 확보. 맥: 기존과 동일
        overflow = "visible" if touch else "hidden"
        ellipsis = "" if touch else "text-overflow:ellipsis;"
        minw = "min-width:3.4rem;" if touch else ""
        return (
            f"padding:{pad};text-align:right;vertical-align:middle;"
            f"background:{bg};color:{fg};font-size:{fsz};font-weight:400;"
            f"line-height:1.35;border-bottom:1px solid #E6EAF0;"
            f"border-right:1px solid #EEF2F6;white-space:nowrap;"
            f"overflow:{overflow};{ellipsis}{minw}"
        )

    sum_cells = []
    for y in year_cols:
        try:
            s = float(month_pivot[y].sum()) if y in month_pivot.columns else 0.0
        except Exception:
            s = 0.0
        sum_cells.append(s)

    th_min = "min-width:3.4rem;" if touch else ""
    th = "".join(
        f'<th style="position:sticky;top:0;z-index:2;background:#F0F2F6;padding:6px 8px;'
        f'border-bottom:1px solid #D0D7DE;border-right:1px solid #E6EAF0;'
        f'text-align:right;vertical-align:middle;font-weight:600;font-size:13px;'
        f'color:#31333F;line-height:1.35;white-space:nowrap;{th_min}">{html.escape(y)}</th>'
        for y in year_cols
    )
    body_parts = []
    for m in months:
        mid = html.escape(str(m))
        mcells = []
        for y in year_cols:
            try:
                val = float(month_only.at[m, y])
            except Exception:
                val = 0.0
            stl = _cell_style(val, (m, y), week=False)
            mcells.append(f'<td style="{stl}">{_fmt(val)}</td>')
        body_parts.append(
            f'<tr class="mrow" data-month="{mid}" style="cursor:pointer;">'
            f'<td class="mlabel" style="padding:6px 8px;font-weight:600;font-size:13px;'
            f'line-height:1.35;white-space:nowrap;color:#31333F;text-align:left;'
            f'position:sticky;left:0;z-index:1;background:#F0F2F6;'
            f'border-right:1px solid #D0D7DE;border-bottom:1px solid #E6EAF0;">'
            f'<span class="chev">▸</span> {mid}</td>{"".join(mcells)}</tr>'
        )
        for w in week_labels:
            wcells = []
            for y in year_cols:
                try:
                    val = float(week_year_pivot.loc[(m, w), y])
                except Exception:
                    val = 0.0
                stl = _cell_style(val, ((m, w), y), week=True)
                wcells.append(f'<td style="{stl}">{_fmt(val)}</td>')
            body_parts.append(
                f'<tr class="wrow" data-parent="{mid}" style="display:none;">'
                f'<td style="padding:5px 8px 5px 22px;color:#64748B;font-size:12px;'
                f'line-height:1.35;white-space:nowrap;text-align:left;'
                f'position:sticky;left:0;z-index:1;background:#F8FAFC;'
                f'border-right:1px solid #E6EAF0;border-bottom:1px solid #E6EAF0;">'
                f'{html.escape(w)}</td>{"".join(wcells)}</tr>'
            )
    sum_tds = []
    for s in sum_cells:
        sum_tds.append(
            f'<td style="padding:6px 8px;text-align:right;font-weight:700;font-size:13px;'
            f'line-height:1.35;background:#E2E8F0;color:#0F172A;white-space:nowrap;'
            f'border-top:1px solid #CBD5E1;">{_fmt(s)}</td>'
        )
    body_parts.append(
        f'<tr style="font-weight:700;">'
        f'<td style="padding:6px 8px;font-size:13px;line-height:1.35;text-align:left;'
        f'position:sticky;left:0;z-index:1;background:#E2E8F0;color:#0F172A;'
        f'border-right:1px solid #CBD5E1;border-top:1px solid #CBD5E1;white-space:nowrap;">'
        f'연간 합계</td>{"".join(sum_tds)}</tr>'
    )

    # 맥: fixed+ellipsis 유지 / iPad: auto + 가로스크롤로 숫자·연도 전부 표시
    if touch:
        table_css = (
            "border-collapse:separate;border-spacing:0;width:max-content;min-width:100%;"
            "table-layout:auto;font-family:inherit;font-size:13px;"
        )
        cell_overflow_css = "th,td{overflow:visible;text-overflow:clip;}"
        wrap_overflow = "overflow:auto;-webkit-overflow-scrolling:touch;"
    else:
        table_css = (
            "border-collapse:separate;border-spacing:0;width:100%;"
            "table-layout:fixed;font-family:inherit;font-size:13px;"
        )
        cell_overflow_css = "th,td{overflow:hidden;text-overflow:ellipsis;}"
        wrap_overflow = "overflow:auto;-webkit-overflow-scrolling:touch;"

    page_html = f"""
    <!DOCTYPE html>
    <html><head><meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <style>
      html,body{{
        margin:0;height:100%;overflow:hidden;
        font-family:"Source Sans Pro","Source Sans 3","Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;
        font-size:13px;color:#31333F;background:#fff;
        -webkit-font-smoothing:antialiased;
      }}
      .hint{{
        padding:6px 10px;font-size:12px;color:#64748B;background:#F8FAFC;
        border:1px solid #E2E8F0;border-bottom:none;border-radius:0.5rem 0.5rem 0 0;
        font-family:inherit;
      }}
      .wrap{{
        height:calc(100% - 34px);{wrap_overflow}
        border:1px solid #E2E8F0;border-radius:0 0 0.5rem 0.5rem;background:#fff;
      }}
      table{{{table_css}}}
      {cell_overflow_css}
      .mrow:hover td{{filter:brightness(0.97);}}
      .mrow.open .chev{{display:inline-block;transform:rotate(90deg);}}
      .chev{{display:inline-block;width:1em;transition:transform .12s ease;color:#64748B;}}
    </style></head><body>
    <div class="hint">월 행 클릭 → 1~4주 펼침 · 다시 클릭 → 접기 · 1주=1~7일 · 2주=8~14일 · 3주=15~21일 · 4주=22~말일</div>
    <div class="wrap">
      <table>
        <thead><tr>
          <th style="position:sticky;top:0;left:0;z-index:3;background:#F0F2F6;padding:6px 8px;
            border-bottom:1px solid #D0D7DE;border-right:1px solid #D0D7DE;width:4.5rem;
            text-align:left;font-weight:600;font-size:13px;color:#31333F;line-height:1.35;">월</th>
          {th}
        </tr></thead>
        <tbody>{"".join(body_parts)}</tbody>
      </table>
    </div>
    <script>
    (function(){{
      document.querySelectorAll('tr.mrow').forEach(function(row){{
        row.addEventListener('click', function(){{
          var m = row.getAttribute('data-month');
          var open = row.classList.toggle('open');
          document.querySelectorAll('tr.wrow[data-parent="'+m+'"]').forEach(function(wr){{
            wr.style.display = open ? 'table-row' : 'none';
          }});
        }});
      }});
    }})();
    </script>
    </body></html>
    """
    if not emit:
        return page_html
    components.html(page_html, height=height, scrolling=False)


_TAB1_BULK4_METRICS = ("매출액 (만원)", "출고량", "총매출 대비 비중 (%)")
_TAB1_BULK4_WEEKS = ("1주", "2주", "3주", "4주")
_TAB1_CYLINDER_LABEL = "실린더"
_TAB1_BULK4_PACK_VER = 3
_TAB1_BULK4_NAMES = {
    "CO2 (kg, Bulk)",
    "N2 (kg, Bulk)",
    "O2 (kg, Bulk)",
    "AR (kg, Bulk)",
}
_TAB1_SALES_NOISE_RE = re.compile(r"입금|이월|합계|\[이월")
_TAB1_CYLINDER_QTY_SKIP_RE = re.compile(
    r"운송|운반|입금|이월|단가차액|잔액|기화기|공사|작업비|임대|회수|보증|수수료|운임|MIX|혼합"
)


def _tab1_is_four_bulk_item(name) -> bool:
    s = str(name or "").strip()
    if s in _TAB1_BULK4_NAMES:
        return True
    u = re.sub(r"\s+", "", s.upper())
    return u in {
        "CO2(KG,BULK)",
        "N2(KG,BULK)",
        "O2(KG,BULK)",
        "AR(KG,BULK)",
        "N2(LITER,BULK)",
    }


def _tab1_is_cylinder_sales_item(name) -> bool:
    """매출·비중: 4대 벌크가 아닌 실매출. 4벌크+이 합 = 월 총매출."""
    s = str(name or "").strip()
    if not s or s.lower() in ("nan", "none", "-"):
        return False
    if _TAB1_SALES_NOISE_RE.search(s):
        return False
    return not _tab1_is_four_bulk_item(s)


def _tab1_is_cylinder_qty_item(name) -> bool:
    """출고량: CO2·N2·O2·AR 용기 병 수. 운반비·혼합가스·벌크 kg는 제외."""
    s = str(name or "").strip()
    if not s or s.lower() in ("nan", "none", "-"):
        return False
    if _TAB1_CYLINDER_QTY_SKIP_RE.search(s.upper()) or _TAB1_CYLINDER_QTY_SKIP_RE.search(s):
        return False
    u = re.sub(r"\s+", "", s.upper())
    if "BULK" in u or "벌크" in s:
        return False
    if u.startswith("CO2") or s.startswith("탄산"):
        return True
    if u.startswith("N2") or s.startswith("질소"):
        return True
    if u.startswith("O2") or s.startswith("산소"):
        return True
    if u.startswith("AR") or s.startswith("아르곤") or s.startswith("아르"):
        return True
    return False


def _tab1_is_cylinder_item(name) -> bool:
    return _tab1_is_cylinder_qty_item(name)


def _tab1_week_labels(dt_series):
    d = pd.to_numeric(dt_series.dt.day, errors="coerce").fillna(31).astype(int).clip(1, 31)
    w = ((d - 1) // 7 + 1).clip(upper=4)
    return w.map({1: "1주", 2: "2주", 3: "3주", 4: "4주"})


def _tab1_reindex_month(pvt, all_months, years):
    yrs = [str(y) for y in years]
    out = pvt.copy() if pvt is not None else pd.DataFrame()
    if out.empty:
        return pd.DataFrame(0.0, index=all_months, columns=yrs)
    out.columns = out.columns.astype(str)
    return out.reindex(index=all_months, fill_value=0).reindex(columns=yrs, fill_value=0)


def _tab1_reindex_week(pvt, all_months, years):
    yrs = [str(y) for y in years]
    idx = pd.MultiIndex.from_product([all_months, _TAB1_BULK4_WEEKS], names=["월", "주차"])
    out = pvt.copy() if pvt is not None else pd.DataFrame()
    if out.empty:
        return pd.DataFrame(0.0, index=idx, columns=yrs)
    out.columns = out.columns.astype(str)
    return out.reindex(index=idx, fill_value=0).reindex(columns=yrs, fill_value=0)


def _tab1_bulk4_one(sub, item, metric, tot_m, tot_w, all_months, years):
    """4대 품목 1개 피벗. 잘린 소량 df만 사용 (전체 매출 df 해시 없음)."""
    yrs = [str(y) for y in years]
    empty_m = pd.DataFrame(0.0, index=all_months, columns=yrs)
    empty_w = pd.DataFrame(
        0.0,
        index=pd.MultiIndex.from_product([all_months, _TAB1_BULK4_WEEKS], names=["월", "주차"]),
        columns=yrs,
    )
    if sub is None or sub.empty:
        return empty_m, empty_w
    if item == _TAB1_CYLINDER_LABEL:
        if "출고량" in str(metric):
            d = sub[sub["품목명"].map(_tab1_is_cylinder_qty_item)]
        else:
            d = sub[sub["품목명"].map(_tab1_is_cylinder_sales_item)]
    else:
        d = sub[sub["품목명"] == item]
    if d.empty:
        return empty_m, empty_w
    if metric == "매출액 (만원)":
        m = d.pivot_table(index="월", columns="연도", values="매출액", aggfunc="sum").fillna(0) / 10000
        w = d.pivot_table(index=["월", "주차"], columns="연도", values="매출액", aggfunc="sum").fillna(0) / 10000
    elif "출고량" in str(metric):
        m = d.pivot_table(index="월", columns="연도", values="출고량", aggfunc="sum").fillna(0)
        w = d.pivot_table(index=["월", "주차"], columns="연도", values="출고량", aggfunc="sum").fillna(0)
        if item != _TAB1_CYLINDER_LABEL:
            m = m / 1000
            w = w / 1000
    else:
        mi = d.pivot_table(index="월", columns="연도", values="매출액", aggfunc="sum").fillna(0)
        wi = d.pivot_table(index=["월", "주차"], columns="연도", values="매출액", aggfunc="sum").fillna(0)
        m = (mi / tot_m.replace(0, np.nan) * 100).fillna(0)
        w = (wi / tot_w.replace(0, np.nan) * 100).fillna(0)
    return _tab1_reindex_month(m, all_months, years), _tab1_reindex_week(w, all_months, years)


def _tab1_bulk4_ensure_pack(
    df_base,
    target_items,
    all_months,
    years,
    latest_update_str="",
):
    """날짜·원본만 바뀔 때 벌크 4종+실린더 합산 뷰를 계산. 거래처/담당자/품목 필터와 무관."""
    items = list(target_items or [])
    if _TAB1_CYLINDER_LABEL not in items:
        items = items + [_TAB1_CYLINDER_LABEL]
    months = list(all_months or [])
    yrs = [str(y) for y in (years or ())]
    sig = (
        _TAB1_BULK4_PACK_VER,
        str(latest_update_str or ""),
        tuple(items),
        tuple(months),
        tuple(yrs),
        str(st.session_state.get("dash_filter_start", "")),
        str(st.session_state.get("dash_filter_end", "")),
        int(len(df_base)) if df_base is not None else 0,
    )
    prev = st.session_state.get("_tab1_bulk4_pack")
    if prev and prev.get("sig") == sig:
        return
    views = {}
    if df_base is None or getattr(df_base, "empty", True) or not items or not months:
        st.session_state["_tab1_bulk4_pack"] = {"sig": sig, "items": items, "views": views}
        return
    cols = [c for c in ("품목명", "월", "연도", "매출액", "출고량", "매출일_dt") if c in df_base.columns]
    sub = df_base.loc[:, cols]
    if sub.empty or "매출일_dt" not in sub.columns:
        st.session_state["_tab1_bulk4_pack"] = {"sig": sig, "items": items, "views": views}
        return
    sub = sub.dropna(subset=["매출일_dt"]).copy()
    sub["연도"] = sub["연도"].astype(str)
    sub["주차"] = _tab1_week_labels(sub["매출일_dt"])
    tot_m = df_base.pivot_table(index="월", columns="연도", values="매출액", aggfunc="sum").fillna(0)
    tot_m = _tab1_reindex_month(tot_m, months, yrs)
    tot_src = df_base[["월", "연도", "매출액", "매출일_dt"]].dropna(subset=["매출일_dt"]).copy()
    tot_src["연도"] = tot_src["연도"].astype(str)
    tot_src["주차"] = _tab1_week_labels(tot_src["매출일_dt"])
    tot_w = tot_src.pivot_table(
        index=["월", "주차"], columns="연도", values="매출액", aggfunc="sum"
    ).fillna(0)
    tot_w = _tab1_reindex_week(tot_w, months, yrs)
    htmls = {}
    for it in items:
        for met in _TAB1_BULK4_METRICS:
            mp, wp = _tab1_bulk4_one(sub, it, met, tot_m, tot_w, months, yrs)
            views[(it, met)] = (mp, wp)
            if "비중" in met:
                fk, cm = "pct", "Purples"
            elif "출고량" in met:
                fk, cm = "qty", "Greens"
            else:
                fk, cm = "amt", "Blues"
            htmls[(it, met)] = render_month_expandable_week_table(
                mp, wp, fmt_kind=fk, cmap_name=cm, height=460, emit=False
            )
    st.session_state["_tab1_bulk4_pack"] = {
        "sig": sig, "items": items, "views": views, "htmls": htmls
    }


@st.fragment
def render_tab1_bulk4_item_panel():
    """품목 라디오는 이 패널만 rerun. DataFrame을 인자로 넘기지 않음(해시 로딩 방지)."""
    pack = st.session_state.get("_tab1_bulk4_pack") or {}
    items = pack.get("items") or list(target_items)
    st.markdown(
        "<div class='sub-header dashboard-tab-panel-head'>📦 품목별 상세분석</div>",
        unsafe_allow_html=True,
    )
    sel_col1, sel_col2 = st.columns([1, 1])
    with sel_col1:
        selected_target_item = st.radio(
            "🔍 분석할 품목 선택", items, horizontal=True, key="overall_item_radio"
        )
    with sel_col2:
        selected_metric = st.radio(
            "📊 분석 지표 선택",
            list(_TAB1_BULK4_METRICS),
            horizontal=True,
            key="overall_metric_radio",
        )
    views = pack.get("views") or {}
    htmls = pack.get("htmls") or {}
    item_pivot, week_year_pivot = views.get((selected_target_item, selected_metric), (None, None))
    if item_pivot is None:
        yrs = [str(y) for y in (years or ())]
        months = list(all_months)
        item_pivot = pd.DataFrame(0.0, index=months, columns=yrs)
        week_year_pivot = pd.DataFrame(
            0.0,
            index=pd.MultiIndex.from_product([months, _TAB1_BULK4_WEEKS], names=["월", "주차"]),
            columns=yrs,
        )
    if "비중" in selected_metric:
        y_suf, y_fmt, _fmt_kind, _cmap = "%", ",.1f", "pct", "Purples"
    elif "출고량" in selected_metric:
        if selected_target_item == _TAB1_CYLINDER_LABEL:
            y_suf, y_fmt, _fmt_kind, _cmap = " 개(병)", ",.0f", "qty", "Greens"
        else:
            y_suf, y_fmt, _fmt_kind, _cmap = " 천kg", ",.1f", "qty", "Greens"
    else:
        y_suf, y_fmt, _fmt_kind, _cmap = " 만원", ",.0f", "amt", "Blues"
    if _fmt_kind == "amt":
        item_pivot = _scale_sales_money(item_pivot)
        week_year_pivot = _scale_sales_money(week_year_pivot)
        htmls = {}
        _b4_metric_lbl = f"{selected_metric} · {_dash_vat_lbl()}"
    elif selected_target_item == _TAB1_CYLINDER_LABEL and "출고량" in selected_metric:
        _b4_metric_lbl = "출고량 · 개(병)"
    else:
        _b4_metric_lbl = selected_metric
    _b4_disp = get_display_df_with_sum(item_pivot, "연간 합계")
    _b4_fmt = "{:,.1f}%" if _fmt_kind == "pct" else ("{:,.1f}" if _fmt_kind == "qty" else "{:,.0f}")
    _b4_styled = style_with_sum(_b4_disp, _b4_fmt, _cmap, axis=None)
    _b4_fig = create_stacked_bar_chart(item_pivot, title_text="", y_suffix=y_suf, y_format=y_fmt)
    _dash_label_with_xlsx(
        f"<div style='font-size:14px;font-weight:700;color:#334155;margin:0 0 6px'>{html.escape(str(selected_target_item))} · {html.escape(str(_b4_metric_lbl))}</div>",
        key="t1_bulk4",
        styler=_b4_styled,
        file_name="T1_품목별상세.xlsx",
        sheet="품목별",
        fig=_b4_fig,
        graph_name="T1_품목별상세.png",
    )
    i_col_left, i_col_right = st.columns([1, 1])
    with i_col_left:
        page_html = htmls.get((selected_target_item, selected_metric))
        if page_html:
            components.html(page_html, height=460, scrolling=False)
        else:
            render_month_expandable_week_table(
                item_pivot,
                week_year_pivot,
                fmt_kind=_fmt_kind,
                cmap_name=_cmap,
                height=460,
            )
    with i_col_right:
        render_plotly_chart(
            _b4_fig,
            use_container_width=True,
            key="tab1_item_chart",
        )


def _industry_pivot_compute(data_df, industry_name, metric, all_months, years):
    if data_df is None or data_df.empty:
        return pd.DataFrame(0, index=all_months, columns=[str(y) for y in years])

    df_ind = data_df[data_df["업종"] == industry_name]
    if df_ind.empty:
        return pd.DataFrame(0, index=all_months, columns=[str(y) for y in years])

    if metric == "매출액 (만원)":
        pvt = df_ind.pivot_table(index="월", columns="연도", values="매출액", aggfunc="sum").fillna(0) / 10000
    elif metric == "출고량":
        pvt = df_ind.pivot_table(index="월", columns="연도", values="출고량", aggfunc="sum").fillna(0) / 1000
    elif metric == "총매출 대비 비중 (%)":
        pvt_ind = df_ind.pivot_table(index="월", columns="연도", values="매출액", aggfunc="sum").fillna(0)
        pvt_total = data_df.pivot_table(index="월", columns="연도", values="매출액", aggfunc="sum").fillna(0)
        pvt = (pvt_ind / pvt_total.replace(0, np.nan) * 100).fillna(0)
    else:
        pvt = pd.DataFrame(0, index=all_months, columns=[str(y) for y in years])

    pvt = pvt.reindex(index=all_months, fill_value=0)
    all_yrs = [str(y) for y in years]
    pvt = pvt.reindex(columns=all_yrs, fill_value=0)
    return pvt


def _industry_all_client_label(industry_name: str) -> str:
    """업종 상세 파보기용 '업종(전체)' 라벨."""
    return f"{str(industry_name or '').strip()}(전체)"


def _industry_detail_client_options(industry_name: str, clients) -> list[str]:
    """거래처 스크롤 맨 위에 업종(전체)를 둔다."""
    label = _industry_all_client_label(industry_name)
    names = sorted({str(c).strip() for c in (clients or []) if str(c).strip()})
    return [label] + [n for n in names if n != label]


def _industry_detail_target_df(df_ind, industry_name: str, selected_client: str):
    """업종(전체)이면 소속 전체, 아니면 고른 거래처만."""
    if df_ind is None or getattr(df_ind, "empty", True):
        return df_ind
    if str(selected_client or "").strip() == _industry_all_client_label(industry_name):
        return df_ind
    return df_ind[df_ind["거래처"] == selected_client]


def _industry_item_user_clients(df_scope, item_name: str) -> list[str]:
    """범위 안에서 해당 품목을 쓰는 거래처 목록."""
    if df_scope is None or getattr(df_scope, "empty", True):
        return []
    item = str(item_name or "").strip()
    if not item or item == "없음" or "품목명" not in df_scope.columns:
        return []
    sub = df_scope[df_scope["품목명"].astype(str) == item]
    if sub.empty or "거래처" not in sub.columns:
        return []
    return sorted({str(c).strip() for c in sub["거래처"].tolist() if str(c).strip()})


def _industry_item_user_options(industry_name: str, clients) -> list[str]:
    """품목 사용 거래처 스크롤. 맨 위는 업종(전체)."""
    return _industry_detail_client_options(industry_name, clients)


def _manual_industry_map_path() -> str:
    return os.path.join(CACHE_DIR, "manual_industry_mapping.csv")


def _manual_industry_map_cache_token():
    """업종 수동매핑 CSV 변경 시 캐시 무효화 토큰."""
    path = _manual_industry_map_path()
    try:
        st_info = os.stat(path)
        return (int(st_info.st_mtime_ns), int(st_info.st_size))
    except OSError:
        return (0, 0)


def _load_manual_industry_map() -> dict[str, str]:
    """수동 업종 매핑 {거래처: 분류}. 미분류·빈값 제외."""
    path = _manual_industry_map_path()
    if not os.path.exists(path):
        return {}
    try:
        manual_df = pd.read_csv(path, dtype=str)
    except Exception:
        return {}
    if manual_df is None or manual_df.empty:
        return {}
    c_client = next((c for c in manual_df.columns if "거래처" in str(c) or "상호" in str(c)), None)
    c_ind = next((c for c in manual_df.columns if "분류" in str(c) or "업종" in str(c)), None)
    if not c_client or not c_ind:
        return {}
    out: dict[str, str] = {}
    for _, mrow in manual_df.iterrows():
        ck = _normalize_manual_client_key(mrow.get(c_client))
        if ck is None:
            continue
        lab = _normalize_industry_label(mrow.get(c_ind))
        if not lab or lab in ("미분류", "nan", "None", "NaN"):
            continue
        out[ck] = lab
    return out


def _merge_industry_dict_with_manual(ind_dict: dict | None, manual: dict | None = None) -> dict:
    """업체대분류 + 수동 업종 지정 병합(수동이 우선)."""
    out = dict(ind_dict or {})
    for ck, lab in (manual if manual is not None else _load_manual_industry_map()).items():
        norm = _normalize_industry_label(lab)
        if norm and norm != "미분류":
            out[ck] = norm
    return out


def _industry_choice_options(df=None, ind_dict: dict | None = None) -> list[str]:
    """업종 지정 Selectbox용 선택지(미분류 제외)."""
    base = {
        "직납처",
        "충전소",
        "대리점",
        "가스코아산",
        "개인판매",
        "기타",
        "액메이커",
        "용기검사",
        "드라이아이스",
        "거래종료",
    }
    if ind_dict:
        for v in ind_dict.values():
            lab = _normalize_industry_label(v)
            if lab and lab != "미분류":
                base.add(lab)
    if df is not None and not getattr(df, "empty", True) and "업종" in df.columns:
        for v in df["업종"].dropna().astype(str).unique():
            lab = _normalize_industry_label(v)
            if lab and lab != "미분류":
                base.add(lab)
    return sorted(base)


def _upsert_industry_cache_rows(updates: dict[str, str], staff_hints: dict[str, str] | None = None) -> None:
    """uploaded_cache/industry.csv 에 거래처 분류 upsert. 미분류면 행 제거."""
    path = os.path.join(CACHE_DIR, "industry.csv")
    cols = ["거래처", "분류", "영업담당자"]
    prefer_crlf = False
    if os.path.exists(path):
        try:
            raw = open(path, "rb").read()
            prefer_crlf = b"\r\n" in raw
            df = pd.read_csv(path, dtype=str)
        except Exception:
            df = pd.DataFrame(columns=cols)
    else:
        df = pd.DataFrame(columns=cols)
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    staff_hints = staff_hints or {}
    idx_by_client = {
        str(r["거래처"]).strip(): i
        for i, r in df.iterrows()
        if str(r.get("거래처", "")).strip()
    }
    for client, label in (updates or {}).items():
        ck = _normalize_manual_client_key(client)
        if ck is None:
            continue
        lab = _normalize_industry_label(label)
        if not lab or lab == "미분류":
            if ck in idx_by_client:
                df = df.drop(index=idx_by_client[ck])
                idx_by_client.pop(ck, None)
            continue
        staff = str(staff_hints.get(ck) or "").strip()
        if not staff or staff in ("미지정", "nan", "None", "NaN", "담당자없음"):
            staff = "담당자없음"
        if ck in idx_by_client:
            i = idx_by_client[ck]
            df.at[i, "분류"] = lab
            cur_staff = str(df.at[i, "영업담당자"] or "").strip()
            if (not cur_staff or cur_staff in ("담당자없음", "미지정", "nan")) and staff != "담당자없음":
                df.at[i, "영업담당자"] = staff
        else:
            df = pd.concat(
                [df, pd.DataFrame([{"거래처": ck, "분류": lab, "영업담당자": staff}])],
                ignore_index=True,
            )
            idx_by_client[ck] = df.index[-1]
    # BOM·CRLF 유지 (git diff 노이즈·기존 캐시 형식 보존)
    csv_body = df.to_csv(index=False, lineterminator="\n")
    if prefer_crlf:
        csv_body = csv_body.replace("\n", "\r\n")
    with open(path, "wb") as f:
        f.write(b"\xef\xbb\xbf")
        f.write(csv_body.encode("utf-8"))


def _save_manual_industry_assignments(
    updates: dict[str, str],
    *,
    staff_hints: dict[str, str] | None = None,
) -> int:
    """수동 업종 매핑 저장 + industry.csv 동기화. 변경 건수 반환."""
    if not updates:
        return 0
    existing = _load_manual_industry_map()
    changed = 0
    for client, label in updates.items():
        ck = _normalize_manual_client_key(client)
        if ck is None:
            continue
        lab = _normalize_industry_label(label)
        if not lab or lab == "미분류":
            if ck in existing:
                existing.pop(ck, None)
                changed += 1
            continue
        if existing.get(ck) != lab:
            changed += 1
        existing[ck] = lab
    path = _manual_industry_map_path()
    save_df = pd.DataFrame(
        [{"거래처": k, "분류": v} for k, v in sorted(existing.items())]
    )
    save_df.to_csv(path, index=False, encoding="utf-8-sig")
    _upsert_industry_cache_rows(updates, staff_hints=staff_hints)
    return changed


def _industry_gap_name_mismatch_rows(df_src, ind_dict: dict | None) -> pd.DataFrame:
    """매출 표시명은 미분류인데, 거래처_원본(또는 정규화명)은 업종 매핑된 누락 의심 행."""
    if df_src is None or getattr(df_src, "empty", True) or not ind_dict:
        return pd.DataFrame()
    if "거래처" not in df_src.columns or "업종" not in df_src.columns:
        return pd.DataFrame()
    miss = df_src[df_src["업종"].astype(str).str.strip() == "미분류"].copy()
    if miss.empty:
        return pd.DataFrame()
    mapped_lab = []
    map_key = []
    for _, r in miss.iterrows():
        keys = []
        disp = str(r.get("거래처") or "").strip()
        if disp:
            keys.append(disp)
        if "거래처_원본" in miss.columns:
            raw = str(r.get("거래처_원본") or "").strip()
            if raw and raw not in keys:
                keys.append(raw)
        hit_k, hit_v = "", ""
        for k in keys:
            lab = _normalize_industry_label(ind_dict.get(k))
            if lab and lab != "미분류":
                hit_k, hit_v = k, lab
                break
        map_key.append(hit_k)
        mapped_lab.append(hit_v)
    miss = miss.copy()
    miss["_매핑키"] = map_key
    miss["_매핑업종"] = mapped_lab
    miss = miss[miss["_매핑업종"].astype(str).str.strip() != ""]
    if miss.empty:
        return pd.DataFrame()
    agg_kw: dict = {"매핑업종": ("_매핑업종", "first"), "매핑키": ("_매핑키", "first")}
    if "매출일_dt" in miss.columns:
        agg_kw["최근매출일"] = ("매출일_dt", "max")
    if "매출액" in miss.columns:
        agg_kw["총매출액_만원"] = ("매출액", lambda x: float(sum(x)) / 10000.0)
    out = miss.groupby("거래처", sort=False).agg(**agg_kw).reset_index()
    if "총매출액_만원" in out.columns:
        out = out.sort_values(by="총매출액_만원", ascending=False)
        out["총매출액_만원"] = _scale_sales_money(out["총매출액_만원"])
    if "최근매출일" in out.columns:
        out["최근매출일"] = pd.to_datetime(out["최근매출일"], errors="coerce").dt.strftime("%Y-%m-%d")
    out["업종지정"] = out["매핑업종"].map(_normalize_industry_label)
    return out.reset_index(drop=True)


def _industry_mapped_without_sales(df_src, ind_dict: dict | None) -> pd.DataFrame:
    """업종 CSV/수동매핑엔 있으나 매출 데이터에 거래처(또는 원본) 키가 없는 목록."""
    if not ind_dict:
        return pd.DataFrame()
    sales_keys: set[str] = set()
    if df_src is not None and not getattr(df_src, "empty", True) and "거래처" in df_src.columns:
        sales_keys |= {
            str(c).strip()
            for c in df_src["거래처"].tolist()
            if str(c).strip() and _is_mappable_client_name(c)
        }
        if "거래처_원본" in df_src.columns:
            sales_keys |= {
                str(c).strip()
                for c in df_src["거래처_원본"].tolist()
                if str(c).strip() and _is_mappable_client_name(c)
            }
    rows = []
    for ck, lab in ind_dict.items():
        name = str(ck or "").strip()
        norm = _normalize_industry_label(lab)
        if not name or not norm or norm == "미분류":
            continue
        if name.startswith(("z", "Z")):
            continue
        if name in sales_keys:
            continue
        rows.append({"거래처": name, "매핑업종": norm, "업종지정": norm})
    if not rows:
        return pd.DataFrame()
    return pd.DataFrame(rows).sort_values(by=["매핑업종", "거래처"]).reset_index(drop=True)


def _render_industry_classification_editors(df_src, ind_dict: dict | None = None) -> None:
    """업종 미분류·기존 지정 수정 UI (담당자 지정 expander와 동일 패턴)."""
    if df_src is None or getattr(df_src, "empty", True) or "업종" not in df_src.columns:
        return
    if "거래처" not in df_src.columns:
        return

    industry_options = _industry_choice_options(df_src, ind_dict)
    if not industry_options:
        industry_options = ["직납처", "충전소", "대리점", "기타"]

    staff_hints: dict[str, str] = {}
    if "담당자" in df_src.columns:
        for client, g in df_src.groupby("거래처", sort=False):
            ck = _normalize_manual_client_key(client)
            if ck is None:
                continue
            staffs = [
                str(s).strip()
                for s in g["담당자"].dropna().astype(str).tolist()
                if str(s).strip() and str(s).strip() not in ("미지정", "담당자없음", "nan")
            ]
            if staffs:
                staff_hints[ck] = staffs[-1]

    with st.expander("⚠️ 업종 미분류 신규/누락 거래처 (직접 지정) 열기/닫기", expanded=True):
        unassigned_df = df_src[df_src["업종"].astype(str).str.strip() == "미분류"]
        if not unassigned_df.empty:
            unassigned_df = unassigned_df[unassigned_df["거래처"].map(_is_mappable_client_name)]

        if not unassigned_df.empty:
            agg_kw: dict = {}
            if "매출일_dt" in unassigned_df.columns:
                agg_kw["최근매출일"] = ("매출일_dt", "max")
            if "매출액" in unassigned_df.columns:
                agg_kw["총매출액_만원"] = ("매출액", lambda x: float(sum(x)) / 10000.0)
            if agg_kw:
                unassigned_summary = unassigned_df.groupby("거래처").agg(**agg_kw).reset_index()
            else:
                unassigned_summary = (
                    unassigned_df[["거래처"]].drop_duplicates().reset_index(drop=True)
                )
            if "총매출액_만원" in unassigned_summary.columns:
                unassigned_summary = unassigned_summary.sort_values(
                    by="총매출액_만원", ascending=False
                )
                unassigned_summary["총매출액_만원"] = _scale_sales_money(
                    unassigned_summary["총매출액_만원"]
                )
            if "최근매출일" in unassigned_summary.columns:
                unassigned_summary["최근매출일"] = pd.to_datetime(
                    unassigned_summary["최근매출일"], errors="coerce"
                ).dt.strftime("%Y-%m-%d")
            unassigned_summary["업종지정"] = "미분류"

            st.warning(
                f"💡 업종 분류가 없는 거래처가 총 **{len(unassigned_summary)}곳** 있습니다. "
                "표의 **'업종지정'** 열을 클릭해 분류를 고른 뒤 아래 저장 버튼을 누르세요. "
                "저장되면 미분류에서 빠집니다."
            )

            col_cfg = {
                "거래처": st.column_config.TextColumn("거래처", disabled=True),
                "업종지정": st.column_config.SelectboxColumn(
                    "🏭 업종 지정 (클릭하여 변경)",
                    help="이 거래처의 업종(분류)을 선택하세요.",
                    options=["미분류"] + industry_options,
                    required=True,
                ),
            }
            if "최근매출일" in unassigned_summary.columns:
                col_cfg["최근매출일"] = st.column_config.TextColumn("최근매출일", disabled=True)
            if "총매출액_만원" in unassigned_summary.columns:
                col_cfg["총매출액_만원"] = st.column_config.NumberColumn(
                    f"총매출액(만원, {_dash_vat_lbl()})", disabled=True, format="%d"
                )

            edited_unassigned = st.data_editor(
                unassigned_summary,
                column_config=col_cfg,
                use_container_width=True,
                hide_index=True,
                height=min(360, 52 + 35 * max(len(unassigned_summary), 1)),
                key="industry_unassigned_editor",
            )

            if st.button(
                "💾 변경된 업종 저장 및 전체 대시보드 적용",
                type="primary",
                key="save_industry_unassigned_btn",
            ):
                changed_rows = edited_unassigned[
                    edited_unassigned["업종지정"].astype(str).str.strip() != "미분류"
                ]
                if not changed_rows.empty:
                    updates = {
                        str(r["거래처"]).strip(): str(r["업종지정"]).strip()
                        for _, r in changed_rows.iterrows()
                    }
                    _save_manual_industry_assignments(updates, staff_hints=staff_hints)
                    st.success("✅ 업종 지정이 완료되었습니다! 대시보드를 새로고침합니다.")
                    try:
                        load_industry_file.clear()
                        get_fast_processed_full_df.clear()
                    except Exception:
                        pass
                    st.rerun()
                else:
                    st.warning("저장할 업종 지정이 없습니다.")
        else:
            st.success("🎉 모든 거래처에 업종이 완벽하게 지정되어 있습니다!")

    with st.expander("🔄 이미 지정된 기존 거래처 업종 수정/강제 변경하기 열기/닫기"):
        assigned_df = df_src[df_src["업종"].astype(str).str.strip() != "미분류"]
        if not assigned_df.empty:
            assigned_df = assigned_df[assigned_df["거래처"].map(_is_mappable_client_name)]
        if not assigned_df.empty:
            assigned_summary = assigned_df.groupby("거래처").agg(
                현재업종=("업종", "first"),
                **(
                    {"최근매출일": ("매출일_dt", "max")}
                    if "매출일_dt" in assigned_df.columns
                    else {}
                ),
            ).reset_index()
            assigned_summary["새업종변경"] = assigned_summary["현재업종"].map(
                _normalize_industry_label
            )
            if "최근매출일" in assigned_summary.columns:
                assigned_summary["최근매출일"] = pd.to_datetime(
                    assigned_summary["최근매출일"], errors="coerce"
                ).dt.strftime("%Y-%m-%d")

            edit_options = industry_options + ["미분류"]
            st.info("💡 잘못 지정된 거래처의 업종을 새롭게 변경할 수 있습니다. 미분류로 바꾸면 미분류 목록으로 돌아갑니다.")
            assigned_search = st.text_input(
                "거래처/업종 검색",
                value="",
                placeholder="예: 대한산업가스, 충전소",
                key="industry_assigned_search",
                help="거래처명 또는 현재 업종으로 목록을 좁힙니다.",
            )
            assigned_view = assigned_summary
            _q = str(assigned_search or "").strip()
            if _q:
                _mask = assigned_summary["거래처"].astype(str).str.contains(
                    _q, case=False, na=False, regex=False
                ) | assigned_summary["현재업종"].astype(str).str.contains(
                    _q, case=False, na=False, regex=False
                )
                assigned_view = assigned_summary.loc[_mask].reset_index(drop=True)
                st.caption(f"검색 결과: **{len(assigned_view)}** / 전체 {len(assigned_summary)}곳")
            col_cfg2 = {
                "거래처": st.column_config.TextColumn("거래처", disabled=True),
                "현재업종": st.column_config.TextColumn("현재 업종", disabled=True),
                "새업종변경": st.column_config.SelectboxColumn(
                    "🏭 새 업종으로 변경 (클릭)",
                    options=edit_options,
                    required=True,
                ),
            }
            if "최근매출일" in assigned_summary.columns:
                col_cfg2["최근매출일"] = st.column_config.TextColumn("최근매출일", disabled=True)

            edited_assigned = st.data_editor(
                assigned_view,
                column_config=col_cfg2,
                use_container_width=True,
                hide_index=True,
                height=min(360, 52 + 35 * min(max(len(assigned_view), 1), 12)),
                key="industry_assigned_editor",
            )

            if st.button(
                "💾 변경된 기존 거래처 업종 저장",
                type="primary",
                key="save_industry_assigned_btn",
            ):
                changed_assigned = edited_assigned[
                    edited_assigned["새업종변경"].map(_normalize_industry_label)
                    != edited_assigned["현재업종"].map(_normalize_industry_label)
                ]
                if not changed_assigned.empty:
                    updates = {
                        str(r["거래처"]).strip(): str(r["새업종변경"]).strip()
                        for _, r in changed_assigned.iterrows()
                    }
                    _save_manual_industry_assignments(updates, staff_hints=staff_hints)
                    st.success("✅ 업종 변경이 완료되었습니다! 대시보드를 새로고침합니다.")
                    try:
                        load_industry_file.clear()
                        get_fast_processed_full_df.clear()
                    except Exception:
                        pass
                    st.rerun()
                else:
                    st.warning("변경된 업종 지정이 없습니다.")
        else:
            st.info("지정된 업종 거래처가 없습니다.")

    with st.expander("🔎 업종 미반영·누락 의심 거래처 (점검/보정) 열기/닫기", expanded=False):
        st.info(
            "업종 CSV·수동매핑과 매출 거래처명이 어긋나면, "
            "「이미 지정됨」에는 보이는데 「직납처 사용 거래처」 목록에는 안 나올 수 있습니다. "
            "아래 목록에서 보정하세요."
        )
        gap_q = st.text_input(
            "누락 의심 검색 (거래처/매핑업종)",
            value="",
            placeholder="예: 코오롱글로벌, 직납처",
            key="industry_gap_search",
        )
        mismatch_df = _industry_gap_name_mismatch_rows(df_src, ind_dict)
        orphan_map_df = _industry_mapped_without_sales(df_src, ind_dict)
        if gap_q.strip():
            _gq = gap_q.strip()
            if not mismatch_df.empty:
                _m = mismatch_df.astype(str).apply(
                    lambda s: s.str.contains(_gq, case=False, na=False, regex=False)
                ).any(axis=1)
                mismatch_df = mismatch_df.loc[_m].reset_index(drop=True)
            if not orphan_map_df.empty:
                _m2 = orphan_map_df.astype(str).apply(
                    lambda s: s.str.contains(_gq, case=False, na=False, regex=False)
                ).any(axis=1)
                orphan_map_df = orphan_map_df.loc[_m2].reset_index(drop=True)

        st.markdown("**① 매출 표시명은 미분류인데, 원본/매핑키에는 업종이 있는 거래처**")
        if mismatch_df.empty:
            st.caption("해당 없음 — 이름 불일치 누락 의심이 없습니다.")
        else:
            st.caption(f"{len(mismatch_df)}곳 · 매핑업종을 그대로 저장하면 분석 목록에 반영됩니다.")
            gap_opts = industry_options + ["미분류"]
            gap_cfg = {
                "거래처": st.column_config.TextColumn("거래처(매출 표시명)", disabled=True),
                "매핑키": st.column_config.TextColumn("매핑된 키", disabled=True),
                "매핑업종": st.column_config.TextColumn("매핑 업종", disabled=True),
                "업종지정": st.column_config.SelectboxColumn(
                    "🏭 업종으로 반영 (클릭)",
                    options=gap_opts,
                    required=True,
                ),
            }
            if "최근매출일" in mismatch_df.columns:
                gap_cfg["최근매출일"] = st.column_config.TextColumn("최근매출일", disabled=True)
            if "총매출액_만원" in mismatch_df.columns:
                gap_cfg["총매출액_만원"] = st.column_config.NumberColumn(
                    f"총매출액(만원, {_dash_vat_lbl()})", disabled=True, format="%d"
                )
            edited_gap = st.data_editor(
                mismatch_df,
                column_config=gap_cfg,
                use_container_width=True,
                hide_index=True,
                height=min(320, 52 + 35 * min(max(len(mismatch_df), 1), 10)),
                key="industry_gap_mismatch_editor",
            )
            if st.button(
                "💾 이름불일치 누락 업종 반영 저장",
                type="primary",
                key="save_industry_gap_mismatch_btn",
            ):
                to_save = edited_gap[
                    edited_gap["업종지정"].map(_normalize_industry_label) != "미분류"
                ]
                if to_save.empty:
                    st.warning("저장할 업종 지정이 없습니다.")
                else:
                    updates = {}
                    for _, r in to_save.iterrows():
                        lab = str(r["업종지정"]).strip()
                        for key in (r.get("거래처"), r.get("매핑키")):
                            ck = _normalize_manual_client_key(key)
                            if ck is not None:
                                updates[ck] = lab
                    if updates:
                        _save_manual_industry_assignments(updates, staff_hints=staff_hints)
                        st.success(f"✅ {len(updates)}개 키 업종 반영 완료. 새로고침합니다.")
                        try:
                            load_industry_file.clear()
                            get_fast_processed_full_df.clear()
                        except Exception:
                            pass
                        st.rerun()

        st.markdown("**② 업종 매핑만 있고 매출 데이터에 이름이 없는 거래처**")
        if orphan_map_df.empty:
            st.caption("해당 없음 — 매핑만 남은 거래처가 없습니다.")
        else:
            st.caption(
                f"{len(orphan_map_df)}곳 · 매출 파일 거래처명과 매핑 키가 다르거나, "
                "기간 내 매출이 없을 수 있습니다. (참고용)"
            )
            st.dataframe(orphan_map_df, use_container_width=True, hide_index=True, height=260)


def _tab3_pivots_compute(target_tab3_df, years, all_months):
    sales_p = pd.DataFrame()
    qty_p = pd.DataFrame()
    unit_price_p = pd.DataFrame()
    
    if target_tab3_df is None or target_tab3_df.empty:
        return sales_p, qty_p, unit_price_p
    sales_raw_p = target_tab3_df.pivot_table(index="품목명", columns="연도월_정렬", values="매출액", aggfunc="sum").fillna(0)
    qty_raw_p = target_tab3_df.pivot_table(index="품목명", columns="연도월_정렬", values="출고량", aggfunc="sum").fillna(0)
    sales_expanded_data = {}
    qty_expanded_data = {}
    for yr in years:
        yr_short = yr[2:]
        yr_sales_sum = 0
        yr_qty_sum = 0
        for m in all_months:
            col_key = f"{yr_short}년 {m}"
            s_val = sales_raw_p[col_key] if col_key in sales_raw_p.columns else 0
            q_val = qty_raw_p[col_key] if col_key in qty_raw_p.columns else 0
            sales_expanded_data[col_key] = s_val
            qty_expanded_data[col_key] = q_val
            yr_sales_sum += s_val
            yr_qty_sum += q_val
        sales_expanded_data[f"{yr_short}년 연간총합"] = yr_sales_sum
        qty_expanded_data[f"{yr_short}년 연간총합"] = yr_qty_sum
    sales_p = pd.DataFrame(sales_expanded_data, index=sales_raw_p.index)
    qty_p = pd.DataFrame(qty_expanded_data, index=qty_raw_p.index)
    latest_col = None
    for yr in years:
        for m in reversed(all_months):
            chk_c = f"{yr[2:]}년 {m}"
            if chk_c in qty_p.columns and qty_p[chk_c].sum() > 0:
                latest_col = chk_c
                break
        if latest_col: break
    if not latest_col and len(qty_p.columns) > 0:
        latest_col = qty_p.columns[0]
    if latest_col and latest_col in qty_p.columns:
        qty_p = qty_p.sort_values(by=latest_col, ascending=False)
        sales_p = sales_p.reindex(qty_p.index)
    df_for_price = _apply_n2_bulk_price_multiplier(
        target_tab3_df,
        clients=["두산판금", "드림맥", "모베이스전전", "지엔티테크", "태광기업", "경민산업", "동주산업"],
    )
    raw_up = df_for_price.pivot_table(index="품목명", columns="연도월_정렬", values="단가", aggfunc=get_exact_original_price)
    
    if not raw_up.empty:
        unit_price_p = raw_up.fillna(0)
        
        desired_price_cols = [f"{yr[2:]}년 {m}" for yr in years for m in reversed(all_months)]
        existing_cols = [c for c in desired_price_cols if c in unit_price_p.columns]
        unit_price_p = unit_price_p[existing_cols]
        unit_price_p = apply_forward_unit_price(unit_price_p, qty_p, years, all_months)
        
    return sales_p, qty_p, unit_price_p


@st.cache_data
def cached_tab3_pivots(target_tab3_df, years, all_months):
    return _tab3_pivots_compute(target_tab3_df, years, all_months)


# —— Tab3 4️⃣ 거래처 가스 사용량·재고관리 (신규 전용, 타 탭 미사용) ——
_TAB3_NON_GAS_ITEM_RE = re.compile(
    r"입금|이월|단가차액|잔액정리|기화기|공사|작업비|임대|운반비|회수|보증|수수료|운임"
)


def _tab3_is_bulk_item(name):
    s = str(name or "")
    return ("BULK" in s.upper()) or ("벌크" in s)


def _tab3_is_gas_item(name):
    s = str(name or "").strip()
    if not s or s.lower() in ("nan", "none", "-"):
        return False
    if _TAB3_NON_GAS_ITEM_RE.search(s):
        return False
    return True


@st.cache_data(show_spinner=False)
def cached_tab3_client_gas_usage(df_client, years_tuple, months_tuple):
    """거래처 납품(출고)량 → 벌크/그외 월·주·일 사용량 요약.

    years_tuple: ('2025','2026') 등
    months_tuple: ('01월',…) — 비우면 전체 월
    """
    empty = (
        pd.DataFrame(),
        pd.DataFrame(),
        {"bulk_month": 0.0, "other_month": 0.0, "n_months": 0, "n_days": 0},
    )
    if df_client is None or df_client.empty:
        return empty
    need = {"품목명", "출고량", "매출일_dt", "연도", "월"}
    if not need.issubset(set(df_client.columns)):
        return empty
    yrs = [str(y) for y in (years_tuple or ()) if y]
    mons = [str(m) for m in (months_tuple or ()) if m]
    d = df_client.copy()
    d["연도"] = d["연도"].astype(str)
    d = d[d["연도"].isin(yrs)]
    if mons:
        d = d[d["월"].astype(str).isin(mons)]
    d["출고량"] = pd.to_numeric(d["출고량"], errors="coerce").fillna(0.0)
    d = d[d["출고량"] > 0]
    d = d[d["품목명"].map(_tab3_is_gas_item)]
    if d.empty:
        return empty
    d["구분"] = d["품목명"].map(
        lambda x: "벌크(주요)" if _tab3_is_bulk_item(x) else "그외가스(부품목)"
    )
    d["매출일_dt"] = pd.to_datetime(d["매출일_dt"], errors="coerce")
    d = d[d["매출일_dt"].notna()]
    if d.empty:
        return empty
    # 기준기간 월수: 선택 연·월의 달력 기준(미래 월 제외). 납품 없는 달도 포함 → 평균 사용량 안정화
    latest_dt = d["매출일_dt"].max()
    latest_y, latest_m = int(latest_dt.year), int(latest_dt.month)
    cal_months = []
    for y in yrs:
        try:
            yi = int(y)
        except Exception:
            continue
        month_list = mons if mons else [f"{i:02d}월" for i in range(1, 13)]
        for mlab in month_list:
            try:
                mi = int(str(mlab).replace("월", "").strip())
            except Exception:
                continue
            if yi > latest_y or (yi == latest_y and mi > latest_m):
                continue
            cal_months.append((yi, mi))
    n_months = max(len(cal_months), 1)
    if cal_months:
        y0, m0 = min(cal_months)
        y1, m1 = max(cal_months)
        start = pd.Timestamp(year=y0, month=m0, day=1)
        end = pd.Timestamp(year=y1, month=m1, day=1) + pd.offsets.MonthEnd(0)
        n_days = max(int((end - start).days) + 1, 1)
    else:
        n_days = 30

    rows = []
    for item, g in d.groupby("품목명", sort=False):
        tot = float(g["출고량"].sum())
        n_deliv = int(len(g))
        active_m = int(g["매출일_dt"].dt.to_period("M").nunique())
        # 월사용량: 총납품 ÷ 기준기간 달력 월수
        month_u = tot / n_months
        week_u = month_u * 7.0 / 30.0
        day_u = month_u / 30.0
        dates = g["매출일_dt"].sort_values()
        last_dt = dates.iloc[-1]
        if len(dates) >= 2:
            gaps = dates.diff().dt.days.dropna()
            avg_gap = float(gaps.mean()) if not gaps.empty else 0.0
        else:
            avg_gap = 0.0
        avg_per = tot / n_deliv if n_deliv else 0.0
        # 예상 재고소진(일): 최근 회당 납품량 ÷ 일사용량
        cover_days = (avg_per / day_u) if day_u > 0 else 0.0
        rows.append(
            {
                "품목명": item,
                "구분": "벌크(주요)" if _tab3_is_bulk_item(item) else "그외가스(부품목)",
                "총납품량": tot,
                "납품횟수": n_deliv,
                "활성월수": active_m,
                "월사용량": month_u,
                "주사용량": week_u,
                "일사용량": day_u,
                "회당평균": avg_per,
                "평균납품간격(일)": avg_gap,
                "예상소진(일)": cover_days,
                "최근납품일": last_dt.strftime("%Y-%m-%d"),
            }
        )
    summary = pd.DataFrame(rows)
    if not summary.empty:
        summary = summary.sort_values(
            by=["구분", "월사용량"], ascending=[True, False]
        ).reset_index(drop=True)

    # 월별 피벗 (구분 합산용 원천)
    d["연월"] = d["매출일_dt"].dt.strftime("%y년 %m월")
    monthly = (
        d.pivot_table(
            index="품목명", columns="연월", values="출고량", aggfunc="sum"
        )
        .fillna(0)
    )
    # 열 시간순
    if not monthly.empty:
        def _ym_key(c):
            m = re.match(r"(\d{2})년\s*(\d{2})월", str(c))
            return (int(m.group(1)), int(m.group(2))) if m else (0, 0)

        monthly = monthly.reindex(columns=sorted(monthly.columns, key=_ym_key))

    meta = {
        "bulk_month": float(
            summary.loc[summary["구분"] == "벌크(주요)", "월사용량"].sum()
        )
        if not summary.empty
        else 0.0,
        "other_month": float(
            summary.loc[summary["구분"] == "그외가스(부품목)", "월사용량"].sum()
        )
        if not summary.empty
        else 0.0,
        "n_months": n_months,
        "n_days": n_days,
    }
    return summary, monthly, meta


_TAB3_WD = ("월", "화", "수", "목", "금", "토", "일")


def _tab3_gas_item_day_qty(df_client, years_tuple, months_tuple) -> dict:
    """가스 품목 → {날짜: 출고량}. 탭3 전용."""
    if df_client is None or df_client.empty:
        return {}
    need = {"품목명", "출고량", "매출일_dt", "연도", "월"}
    if not need.issubset(set(df_client.columns)):
        return {}
    d = df_client
    yrs = [str(y) for y in (years_tuple or ()) if y]
    mons = [str(m) for m in (months_tuple or ()) if m]
    mask = d["품목명"].map(_tab3_is_gas_item)
    qty = pd.to_numeric(d["출고량"], errors="coerce").fillna(0.0)
    mask = mask & (qty > 0)
    if yrs:
        mask = mask & d["연도"].astype(str).isin(yrs)
    if mons:
        mask = mask & d["월"].astype(str).isin(mons)
    sub = d.loc[mask, ["품목명", "매출일_dt"]].copy()
    if sub.empty:
        return {}
    sub["_qty"] = qty.loc[mask].values
    sub["_dt"] = pd.to_datetime(sub["매출일_dt"], errors="coerce").dt.normalize()
    sub = sub[sub["_dt"].notna()]
    if sub.empty:
        return {}
    out = {}
    for item, g in sub.groupby("품목명", sort=False):
        out[str(item)] = {
            pd.Timestamp(k): float(v)
            for k, v in g.groupby("_dt")["_qty"].sum().items()
        }
    return out


def _tab3_month_range_labels(month_from, month_to, all_months):
    """시작월~종료월 포함 구간. 순서가 뒤집히면 바꿉니다."""
    months = [str(m) for m in (all_months or []) if m]
    if not months:
        return tuple()
    a = str(month_from or "")
    b = str(month_to or "")
    if a not in months:
        a = months[0]
    if b not in months:
        b = months[-1]
    i, j = months.index(a), months.index(b)
    if i > j:
        i, j = j, i
    return tuple(months[i : j + 1])


def _tab3_month_spans(years_tuple, latest_dt=None, months_tuple=()):
    """(연, 월, 일자튜플) 최근년도·당월·최근일부터 과거 역순."""
    yrs = []
    for y in years_tuple or ():
        try:
            yrs.append(int(y))
        except Exception:
            continue
    if not yrs:
        return []
    want_m = set()
    for mlab in months_tuple or ():
        try:
            want_m.add(int(str(mlab).replace("월", "").strip()))
        except Exception:
            continue
    cap = pd.Timestamp.today().normalize()
    if latest_dt is not None and pd.notna(latest_dt):
        ld = pd.Timestamp(latest_dt).normalize()
        if ld < cap:
            cap = ld
    spans = []
    for y in sorted(set(yrs)):
        for m in range(1, 13):
            if want_m and m not in want_m:
                continue
            start = pd.Timestamp(year=y, month=m, day=1)
            if start > cap:
                continue
            last = int((start + pd.offsets.MonthEnd(0)).day)
            if y == cap.year and m == cap.month:
                last = min(last, int(cap.day))
            days = tuple(range(last, 0, -1))
            if days:
                spans.append((y, m, days))
    spans.sort(key=lambda t: (t[0], t[1]), reverse=True)
    return spans


def _tab3_gas_row_card_html(title, subtitle, month_u, week_u, day_u, accent):
    """달력 행과 높이 맞출 왼쪽 카드 (탭3 전용)."""
    return (
        f'<div class="gcard" style="background:#fff;border:1px solid #E2E8F0;border-left:4px solid {accent};'
        f'border-radius:10px;padding:10px 12px;height:100%;box-sizing:border-box;">'
        f'<div class="gcard-title" style="font-size:13px;font-weight:700;color:#0F172A;">{html.escape(title)}</div>'
        f'<div class="gcard-sub" style="font-size:10px;color:#64748B;margin:2px 0 8px;line-height:1.35;">'
        f"{html.escape(subtitle)}</div>"
        f'<div class="gcard-metrics" style="display:flex;gap:10px;flex-wrap:nowrap;">'
        f'<div><div style="font-size:10px;color:#94A3B8;">월사용량</div>'
        f'<div style="font-size:16px;font-weight:700;color:{accent};">{month_u:,.1f}</div></div>'
        f'<div><div style="font-size:10px;color:#94A3B8;">주사용량</div>'
        f'<div style="font-size:16px;font-weight:700;color:#0F172A;">{week_u:,.1f}</div></div>'
        f'<div><div style="font-size:10px;color:#94A3B8;">일사용량</div>'
        f'<div style="font-size:16px;font-weight:700;color:#0F172A;">{day_u:,.1f}</div></div>'
        f"</div></div>"
    )


def _tab3_gas_excel_calendar_html(
    item_rows: list,
    qty_map: dict,
    years_tuple,
    latest_dt=None,
    *,
    months_tuple=(),
    section_title: str = "가스별 일 사용량",
    section_hint: str = "칸 클릭 후 ←↑↓→",
) -> str:
    """가스마다 왼쪽 카드 + 엑셀 달력 행(높이 동일). 칸 클릭 후 방향키 이동."""
    spans = _tab3_month_spans(years_tuple, latest_dt, months_tuple=months_tuple)
    if not spans or not item_rows:
        return (
            "<div style='font-size:12px;color:#64748B;padding:8px;'>이 기간 가스 납품이 없습니다.</div>"
        )
    n_cols = sum(len(days) for _y, _m, days in spans)
    n_rows = len(item_rows)
    ym_cells, day_cells, wd_cells = [], [], []
    for y, m, days in spans:
        ym_cells.append(
            f"<th class='h-ym' colspan='{len(days)}' style='text-align:center;font-weight:700;font-size:12px;"
            f"background:#EFF6FF;color:#1E3A8A;border:1px solid #93C5FD;padding:4px 2px;height:28px;'>"
            f"{y}년 {m}월</th>"
        )
        for d in days:
            dt = pd.Timestamp(year=y, month=m, day=d)
            wd_i = int(dt.weekday())
            wd = _TAB3_WD[wd_i]
            if wd_i == 5:
                wc = "#2563EB"
            elif wd_i == 6:
                wc = "#DC2626"
            else:
                wc = "#475569"
            day_cells.append(
                f"<th class='h-day' style='text-align:center;font-size:11px;font-weight:600;min-width:36px;"
                f"border:1px solid #E2E8F0;padding:3px 2px;background:#fff;height:24px;'>{d}</th>"
            )
            wd_cells.append(
                f"<th class='h-wd' style='text-align:center;font-size:11px;font-weight:600;color:{wc};"
                f"border:1px solid #E2E8F0;padding:2px;background:#F8FAFC;height:22px;'>{wd}</th>"
            )
    _ttl = html.escape(section_title)
    _hint = html.escape(section_hint)
    lab = (
        "min-width:268px;width:268px;border:1px solid #CBD5E1;padding:4px 10px;"
        "text-align:left;font-size:12px;font-weight:700;color:#1E3A8A;"
        "position:sticky;left:0;z-index:6;background:#EFF6FF;"
    )
    head_ym = (
        f"<th class='sticky-l' style='{lab}height:28px;'>{_ttl}"
        f"<span class='hint-keys' style='font-weight:500;color:#94A3B8;font-size:11px;margin-left:8px;'>{_hint}</span></th>"
    )
    head_day = f"<th class='sticky-l' style='{lab}height:24px;background:#fff;'>일자</th>"
    head_wd = f"<th class='sticky-l' style='{lab}height:22px;background:#F8FAFC;'>요일</th>"
    thead = (
        f"<thead><tr>{head_ym}{''.join(ym_cells)}</tr>"
        f"<tr>{head_day}{''.join(day_cells)}</tr>"
        f"<tr>{head_wd}{''.join(wd_cells)}</tr></thead>"
    )
    colgroup = (
        "<colgroup><col class='c-left'>"
        + "".join("<col class='c-day'>" for _ in range(n_cols))
        + "</colgroup>"
    )
    nspan = n_cols + 1
    has_bulk = any(bool(it.get("bulk")) for it in item_rows)
    body_rows = []
    for ri, it in enumerate(item_rows):
        if has_bulk and (not it.get("bulk")) and (
            ri == 0 or item_rows[ri - 1].get("bulk")
        ):
            body_rows.append(
                "<tr><td class='sticky-l' colspan='"
                + str(nspan)
                + "' style='position:sticky;left:0;z-index:3;background:#F0FDFA;"
                "border:1px solid #99F6E4;padding:6px 10px;font-size:12px;"
                "font-weight:700;color:#115E59;'>🧪 부품목 · 그외 가스</td></tr>"
            )
        name = str(it["name"])
        accent = "#1D4ED8" if it.get("bulk") else "#0F766E"
        card = _tab3_gas_row_card_html(
            name,
            str(it.get("sub") or ""),
            float(it.get("month_u") or 0),
            float(it.get("week_u") or 0),
            float(it.get("day_u") or 0),
            accent,
        )
        by_day = qty_map.get(name) or {}
        tds = [
            f"<td class='sticky-l' style='position:sticky;left:0;z-index:3;background:#F8FAFC;"
            f"min-width:268px;width:268px;border:1px solid #E2E8F0;padding:6px;"
            f"vertical-align:middle;'>{card}</td>"
        ]
        ci = 0
        for y, m, days in spans:
            for d in days:
                dt = pd.Timestamp(year=y, month=m, day=d)
                q = by_day.get(dt)
                if q and q > 0:
                    body = f"{q:,.0f}"
                    bg, fg, fw = "#EFF6FF", accent, "700"
                else:
                    body = ""
                    bg, fg, fw = "#fff", "#94A3B8", "500"
                tds.append(
                    f"<td class='gcell' tabindex='0' data-r='{ri}' data-c='{ci}' "
                    f"style='text-align:center;font-size:11px;font-weight:{fw};color:{fg};"
                    f"border:1px solid #E2E8F0;background:{bg};padding:4px 2px;"
                    f"min-width:36px;vertical-align:middle;cursor:cell;'>{body}</td>"
                )
                ci += 1
        body_rows.append(f"<tr>{''.join(tds)}</tr>")
    return f"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<style>
  html,body {{ margin:0; padding:0; height:100%; overflow:hidden;
    font-family:'Malgun Gothic','Apple SD Gothic Neo',sans-serif; }}
  .frame {{ display:flex; flex-direction:column; height:100%; width:100%;
    border:1px solid #E2E8F0; border-radius:8px; background:#fff; }}
  .head {{ flex:0 0 auto; overflow:hidden; background:#fff; z-index:8;
    box-shadow:0 2px 6px rgba(15,23,42,.12); }}
  .body {{ flex:1 1 auto; overflow:auto; -webkit-overflow-scrolling:touch; }}
  table {{ border-collapse:separate; border-spacing:0; table-layout:fixed; width:max-content; min-width:100%; }}
  col.c-left {{ width:268px; min-width:268px; }}
  col.c-day {{ width:36px; min-width:36px; }}
  th, td {{ box-sizing:border-box; }}
  .sticky-l {{ position:sticky; left:0; }}
  td.gcell:focus {{ outline:2px solid #2563EB; outline-offset:-2px; background:#DBEAFE !important; }}
  /* iPad 세로: 왼쪽 카드·일자칸을 줄여 본문이 보이게, 가로는 스크롤 */
  @media (max-width: 850px) and (orientation: portrait) {{
    col.c-left {{ width:152px; min-width:152px; }}
    th.sticky-l, td.sticky-l {{ min-width:152px !important; width:152px !important; }}
    col.c-day {{ width:28px; min-width:28px; }}
    .h-day, td.gcell {{ min-width:28px !important; font-size:10px !important; }}
    .h-ym {{ font-size:10px !important; }}
    .gcard {{ padding:6px 7px !important; }}
    .gcard-title {{ font-size:11px !important; }}
    .gcard-sub {{ display:none; }}
    .gcard-metrics {{ flex-wrap:wrap !important; gap:4px 8px !important; }}
    .hint-keys {{ display:none; }}
  }}
  /* iPad 가로: 카드만 조금 줄이고 일자 가로스크롤 유지 */
  @media (min-width: 851px) and (max-width: 1180px) and (orientation: landscape) {{
    col.c-left {{ width:220px; min-width:220px; }}
    th.sticky-l, td.sticky-l {{ min-width:220px !important; width:220px !important; }}
    .gcard {{ padding:8px 9px !important; }}
    .gcard-sub {{ font-size:9px !important; }}
    .hint-keys {{ display:none; }}
  }}
</style></head>
<body>
<div class="frame">
  <div class="head" id="hscroll"><table>{colgroup}{thead}</table></div>
  <div class="body" id="bscroll"><table>{colgroup}<tbody>{''.join(body_rows)}</tbody></table></div>
</div>
<script>
(function() {{
  var h = document.getElementById('hscroll');
  var b = document.getElementById('bscroll');
  if (h && b) {{
    b.addEventListener('scroll', function() {{ h.scrollLeft = b.scrollLeft; }});
    h.addEventListener('wheel', function(e) {{
      var dx = e.deltaX, dy = e.deltaY;
      if (e.shiftKey && !dx) dx = dy;
      if (dx) {{ b.scrollLeft += dx; h.scrollLeft = b.scrollLeft; e.preventDefault(); }}
    }}, {{passive:false}});
  }}
  var maxR = {n_rows - 1}, maxC = {n_cols - 1};
  function cell(r,c) {{
    return document.querySelector('td.gcell[data-r="'+r+'"][data-c="'+c+'"]');
  }}
  document.addEventListener('keydown', function(e) {{
    var t = e.target && e.target.closest ? e.target.closest('td.gcell') : null;
    if (!t) return;
    var r = parseInt(t.getAttribute('data-r'),10);
    var c = parseInt(t.getAttribute('data-c'),10);
    var nr = r, nc = c;
    if (e.key === 'ArrowLeft') nc = Math.max(0, c-1);
    else if (e.key === 'ArrowRight') nc = Math.min(maxC, c+1);
    else if (e.key === 'ArrowUp') nr = Math.max(0, r-1);
    else if (e.key === 'ArrowDown') nr = Math.min(maxR, r+1);
    else return;
    e.preventDefault();
    var n = cell(nr, nc);
    if (n) {{ n.focus(); n.scrollIntoView({{block:'nearest', inline:'nearest'}}); }}
  }});
}})();
</script>
</body></html>"""


def _tab3_usage_inv_card_html(title, subtitle, month_u, week_u, day_u, accent="#1D4ED8"):
    """인라인 카드 HTML (탭3 전용, 공유 CSS 미수정)."""
    return (
        f'<div style="background:#fff;border:1px solid #E2E8F0;border-left:4px solid {accent};'
        f'border-radius:10px;padding:14px 16px;margin-bottom:10px;'
        f'box-shadow:0 2px 6px rgba(15,23,42,.04);">'
        f'<div style="font-size:13px;font-weight:700;color:#0F172A;">{html.escape(title)}</div>'
        f'<div style="font-size:11px;color:#64748B;margin:2px 0 10px;">{html.escape(subtitle)}</div>'
        f'<div style="display:flex;gap:12px;flex-wrap:wrap;">'
        f'<div><div style="font-size:11px;color:#94A3B8;">월사용량</div>'
        f'<div style="font-size:18px;font-weight:700;color:{accent};">{month_u:,.1f}</div></div>'
        f'<div><div style="font-size:11px;color:#94A3B8;">주사용량</div>'
        f'<div style="font-size:18px;font-weight:700;color:#0F172A;">{week_u:,.1f}</div></div>'
        f'<div><div style="font-size:11px;color:#94A3B8;">일사용량</div>'
        f'<div style="font-size:18px;font-weight:700;color:#0F172A;">{day_u:,.1f}</div></div>'
        f"</div></div>"
    )


@st.cache_data
def cached_filter_tab3_year_columns(sales_p, qty_p, selected_detail_years, avail_years_short, all_months):
    """Tab3 연도별 컬럼 필터 (캐시로 탭 전환·재렌더 가속)."""
    def _filter_year_columns(df):
        if df.empty:
            return df
        cols = []
        for y in avail_years_short:
            if y in selected_detail_years:
                for m in reversed(all_months):
                    c = f"{y}년 {m}"
                    if c in df.columns:
                        cols.append(c)
            tot = f"{y}년 연간총합"
            if tot in df.columns:
                cols.append(tot)
        return df[[c for c in cols if c in df.columns]]
    sales_vat = sales_p / 10000
    return _filter_year_columns(sales_vat), _filter_year_columns(qty_p)
@st.cache_data
def cached_tab3_item_client_detail(
    df, item_name, metric, years, all_months, selected_years_short
):
    """품목 1개 → 거래처×월 상세 피벗 (sales=만원 부가세 별도 / qty=출고량)."""
    if df is None or df.empty or not item_name:
        return pd.DataFrame()
    d = df[df["품목명"] == item_name]
    if d.empty:
        return pd.DataFrame()
    if metric == "sales":
        raw = (
            d.pivot_table(index="거래처", columns="연도월_정렬", values="매출액", aggfunc="sum")
            .fillna(0)
            / 10000
        )
    else:
        raw = d.pivot_table(
            index="거래처", columns="연도월_정렬", values="출고량", aggfunc="sum"
        ).fillna(0)
        bulk = ["CO2 (kg, Bulk)", "N2 (kg, Bulk)", "O2 (kg, Bulk)", "AR (kg, Bulk)"]
        if item_name in bulk:
            raw = raw / 1000
    if raw.empty:
        return pd.DataFrame()
    expanded = {}
    for yr in years:
        yr_short = yr[2:]
        yr_sum = 0
        for m in all_months:
            col_key = f"{yr_short}년 {m}"
            val = raw[col_key] if col_key in raw.columns else 0
            expanded[col_key] = val
            yr_sum = yr_sum + val
        expanded[f"{yr_short}년 연간총합"] = yr_sum
    pvt = pd.DataFrame(expanded, index=raw.index)
    avail_years_short = [y[2:] for y in years]
    cols = []
    for y in avail_years_short:
        if y in selected_years_short:
            for m in reversed(all_months):
                c = f"{y}년 {m}"
                if c in pvt.columns:
                    cols.append(c)
        tot = f"{y}년 연간총합"
        if tot in pvt.columns:
            cols.append(tot)
    pvt = pvt[[c for c in cols if c in pvt.columns]]
    if pvt.empty:
        return pvt
    sort_col = None
    for c in pvt.columns:
        if "연간총합" in str(c):
            sort_col = c
            break
    if sort_col is None and len(pvt.columns):
        sort_col = pvt.columns[0]
    if sort_col:
        pvt = pvt.sort_values(by=sort_col, ascending=False)
    return pvt


def _tab3_xlsx_name_part(name: str) -> str:
    s = re.sub(r'[\\/:*?"<>|]+', "_", str(name or "")).strip()
    return s[:40] or "품목"


def _tab3_client_detail_view(df_src, item, metric, years, all_months, selected_years_short):
    """펼침 표와 같은 거래처 상세. 화면 합계행·부가세 배수를 그대로 쓴다."""
    pvt = cached_tab3_item_client_detail(
        df_src,
        item,
        metric,
        tuple(years),
        tuple(all_months),
        tuple(sorted(selected_years_short)),
    )
    if pvt is None or pvt.empty:
        return None
    work = pvt.copy()
    if metric == "sales":
        work = _scale_sales_money(work)
    if work.index.name is None:
        work.index.name = "거래처"
    return work


def _tab3_client_detail_sheet_specs(df_src, items, metric, years, all_months, selected_years_short):
    """품목별 실적 엑셀에 넣을 거래처 상세 시트. 합계행·그라디언트는 화면과 같다."""
    specs = []
    if not items:
        return specs
    cmap = "Blues" if metric == "sales" else "Greens"
    bulk = ("CO2 (kg, Bulk)", "N2 (kg, Bulk)", "O2 (kg, Bulk)", "AR (kg, Bulk)")
    kind = "매출" if metric == "sales" else "출고"
    for item in items:
        work = _tab3_client_detail_view(
            df_src, item, metric, years, all_months, selected_years_short
        )
        if work is None or work.empty:
            continue
        num_fmt = "#,##0.0" if metric == "qty" and item in bulk else "#,##0"
        specs.append(
            {
                "sheet": f"{item} {kind}",
                "df": work,
                "use_index": True,
                "add_sum": True,
                "sum_label": "합계",
                "index_name": "거래처",
                "cmap": cmap,
                "axis": None,
                "num_fmt": num_fmt,
            }
        )
    return specs


def render_tab3_item_client_expanders(df_src, items, metric, years, all_months, selected_years_short):
    """상단에서 선택한 품목의 거래처별 상세 — 클릭 펼침 (매출/출고 각각)."""
    if not items:
        return
    label_metric = (
        f"매출 ({_dash_vat_lbl()})" if metric == "sales" else "출고량"
    )
    cmap = "Blues" if metric == "sales" else "Greens"
    bulk = ("CO2 (kg, Bulk)", "N2 (kg, Bulk)", "O2 (kg, Bulk)", "AR (kg, Bulk)")
    kind = "매출" if metric == "sales" else "출고"
    for idx, item in enumerate(items):
        with st.expander(
            f"📂 [{item}] 거래처별 {label_metric} 상세 데이터 파보기 (클릭하여 펼치기)",
            expanded=False,
        ):
            work = _tab3_client_detail_view(
                df_src, item, metric, years, all_months, selected_years_short
            )
            if work is None or work.empty:
                st.info(f"선택한 조건에서 [{item}] 거래처 상세 데이터가 없습니다.")
                continue
            pvt_disp = get_display_df_with_sum(work, "합계")
            pvt_disp.index.name = work.index.name or "거래처"
            fmt = "{:,.1f}" if metric == "qty" and item in bulk else "{:,.0f}"
            styled = style_with_sum(pvt_disp, fmt, cmap, axis=None)
            _dash_label_with_xlsx(
                (
                    "<div style='font-size:13px;font-weight:700;color:#334155;margin:0'>"
                    f"{html.escape(str(item))} 거래처별 {html.escape(label_metric)}</div>"
                ),
                key=f"t3_cli_{metric}_{idx}",
                styler=styled,
                file_name=f"T3_{_tab3_xlsx_name_part(item)}_거래처{kind}.xlsx",
                hide_index=False,
                sheet=str(item)[:31] or "상세",
            )
            st.dataframe(
                styled,
                use_container_width=True,
                height=min(420, 80 + 28 * min(len(pvt_disp), 12)),
            )


_TAB4_BULK_ITEMS = ("CO2 (kg, Bulk)", "N2 (kg, Bulk)", "O2 (kg, Bulk)", "AR (kg, Bulk)")
_TAB4_N2_SPECIAL_CLIENTS = [
    "두산판금", "드림맥", "모베이스전전", "지엔티테크", "태광기업", "경민산업", "동주산업",
]


def _tab4_filter_item_pivot_columns(pvt, years, all_months, selected_years_short):
    if pvt is None or pvt.empty:
        return pvt
    cols = []
    for y in selected_years_short:
        for m in reversed(all_months):
            c = f"{y}년 {m}"
            if c in pvt.columns:
                cols.append(c)
        tot = f"{y}년 연간총합"
        if tot in pvt.columns:
            cols.append(tot)
    out = pvt[[c for c in cols if c in pvt.columns]]
    return out if not out.empty else pvt


def _tab4_expand_client_item_pivot(raw, years, all_months):
    if raw is None or raw.empty:
        return pd.DataFrame()
    expanded = {}
    for yr in years:
        yr_short = yr[2:]
        yr_sum = 0
        for m in all_months:
            col_key = f"{yr_short}년 {m}"
            val = raw[col_key] if col_key in raw.columns else 0
            expanded[col_key] = val
            yr_sum = yr_sum + val
        expanded[f"{yr_short}년 연간총합"] = yr_sum
    return pd.DataFrame(expanded, index=raw.index)


@st.cache_data
def cached_tab4_item_client_triple_pivot(
    df, item_name, years_tuple, all_months_tuple, selected_years_short_tuple
):
    """품목 1개 → 거래처별 월별 매출(만원)·사용량·단가 피벗 (매출순위 내림차순)."""
    if df is None or df.empty or not item_name:
        return None
    years = list(years_tuple)
    all_months = list(all_months_tuple)
    selected_years_short = list(selected_years_short_tuple)
    if not selected_years_short:
        return None
    d = df[df["품목명"] == item_name].copy()
    if d.empty:
        return None

    sales_raw = (
        d.pivot_table(index="거래처", columns="연도월_정렬", values="매출액", aggfunc="sum")
        .fillna(0)
        / 10000
    )
    qty_raw = d.pivot_table(
        index="거래처", columns="연도월_정렬", values="출고량", aggfunc="sum"
    ).fillna(0)
    if item_name in _TAB4_BULK_ITEMS:
        qty_raw = qty_raw / 1000

    d_price = _apply_n2_bulk_price_multiplier(
        d,
        clients=list(_TAB4_N2_SPECIAL_CLIENTS),
    )
    if d_price.empty or "단가" not in d_price.columns:
        price_raw = pd.DataFrame(index=sales_raw.index)
    else:
        price_raw = d_price.pivot_table(
            index="거래처", columns="연도월_정렬", values="단가", aggfunc=get_exact_original_price
        ).fillna(0)

    sales_p = _tab4_expand_client_item_pivot(sales_raw, years, all_months)
    qty_p = _tab4_expand_client_item_pivot(qty_raw, years, all_months)
    price_p = _tab4_expand_client_item_pivot(price_raw, years, all_months) if not price_raw.empty else pd.DataFrame(index=sales_p.index)

    if not price_p.empty and not qty_p.empty:
        price_p = apply_forward_unit_price(price_p, qty_p, years, all_months)

    sales_p = _tab4_filter_item_pivot_columns(sales_p, years, all_months, selected_years_short)
    qty_p = _tab4_filter_item_pivot_columns(qty_p.reindex(sales_p.index).fillna(0), years, all_months, selected_years_short)
    price_p = _tab4_filter_item_pivot_columns(
        price_p.reindex(sales_p.index).fillna(0), years, all_months, selected_years_short
    )

    if sales_p.empty:
        return None

    sort_col = next((c for c in sales_p.columns if "연간총합" in str(c)), None)
    if sort_col is None and len(sales_p.columns):
        sort_col = sales_p.columns[-1]
    sort_key = sales_p[sort_col] if sort_col else sales_p.sum(axis=1)
    order = sort_key.sort_values(ascending=False).index
    active = sort_key[sort_key > 0].index
    order = [x for x in order if x in active]

    def _ranked(pvt):
        pvt = pvt.reindex(order).fillna(0)
        pvt = pvt.loc[(pvt != 0).any(axis=1)]
        if pvt.empty:
            return pvt
        out = pvt.copy()
        out.insert(0, "순번", [str(i) for i in range(1, len(out) + 1)])
        return out

    return {
        "sales": _ranked(sales_p),
        "qty": _ranked(qty_p),
        "price": _ranked(price_p),
    }


def render_tab4_item_client_section(
    df_src,
    item_name,
    years,
    all_months,
    *,
    selected_staff=None,
    key_suffix: str = "",
):
    """Tab4 — 상단 품목 선택 시 거래처별 월별 사용량·단가·매출."""
    avail_years_short = [y[2:] for y in years]
    default_years = [avail_years_short[0]] if avail_years_short else []
    sel_years = st.multiselect(
        "📅 표시할 연도",
        options=avail_years_short,
        default=default_years,
        format_func=lambda x: f"20{x}년",
        key="tab4_item_client_years" + (key_suffix or ""),
    )
    if not sel_years:
        st.warning("연도를 1개 이상 선택하세요.")
        return

    staff_note = ""
    if selected_staff:
        staff_note = f" · 담당자 필터: {', '.join(selected_staff)}"
    st.caption(
        f"**[{item_name}]** 거래처별 월별 상세 · 매출순위(순번) 내림차순{staff_note}"
    )

    triple = cached_tab4_item_client_triple_pivot(
        df_src,
        item_name,
        tuple(years),
        tuple(all_months),
        tuple(sorted(sel_years)),
    )
    if not triple or triple["sales"].empty:
        st.info(f"선택한 조건에서 [{item_name}] 거래처 데이터가 없습니다.")
        return

    sales_disp = get_display_df_with_sum(
        _scale_sales_money(triple["sales"]), "합계", text_cols=["순번"]
    )
    qty_disp = get_display_df_with_sum(triple["qty"], "합계", text_cols=["순번"])
    price_disp = get_display_df_with_sum(triple["price"], "합계", text_cols=["순번"])

    qty_fmt = "{:,.1f}" if item_name in _TAB4_BULK_ITEMS else "{:,.0f}"
    row_h = min(520, 96 + 28 * min(len(sales_disp), 14))

    _t4_sales_st = style_with_sum(sales_disp, "{:,.0f}", "Blues", axis=None)
    _t4_qty_st = style_with_sum(qty_disp, qty_fmt, "Greens", axis=None)
    _t4_price_st = style_with_sum(price_disp, "{:,.0f}", cmap=None, axis=None)
    _dash_label_with_xlsx(
        "<div style='font-size:14px;font-weight:600;color:#334155;margin:12px 0 6px;'>"
        f"1️⃣ 매출액 ({_dash_vat_lbl()}, 만원)</div>",
        key="t4_item_sales" + (key_suffix or ""),
        styler=_t4_sales_st,
        file_name=f"T4_{item_name}_매출.xlsx",
        sheet="매출",
    )
    st.dataframe(_t4_sales_st, use_container_width=True, height=row_h)
    _dash_label_with_xlsx(
        "<div style='font-size:14px;font-weight:600;color:#334155;margin:16px 0 6px;'>"
        f"2️⃣ 사용량 ({'ton' if item_name in _TAB4_BULK_ITEMS else '출고량'})</div>",
        key="t4_item_qty" + (key_suffix or ""),
        styler=_t4_qty_st,
        file_name=f"T4_{item_name}_사용량.xlsx",
        sheet="사용량",
    )
    st.dataframe(_t4_qty_st, use_container_width=True, height=row_h)
    _dash_label_with_xlsx(
        "<div style='font-size:14px;font-weight:600;color:#334155;margin:16px 0 6px;'>"
        "3️⃣ 적용 단가 (원)</div>",
        key="t4_item_price" + (key_suffix or ""),
        styler=_t4_price_st,
        file_name=f"T4_{item_name}_단가.xlsx",
        sheet="단가",
    )
    st.dataframe(_t4_price_st, use_container_width=True, height=row_h)

# ==========================================
# ★ 누락되었던 필수 캐시 함수 복구 완료 ★
# ==========================================
def _client_item_qty_pivot_compute(df_client_filtered, years, all_months):
    if df_client_filtered is None or df_client_filtered.empty:
        return pd.DataFrame()
    raw_ci_qty = df_client_filtered.pivot_table(
        index="품목명", columns="연도월_정렬", values="출고량", aggfunc="sum"
    ).fillna(0)
    ci_expanded_data = {}
    for yr in years:
        yr_short = yr[2:]
        for m in all_months:
            col_key = f"{yr_short}년 {m}"
            q_val = raw_ci_qty[col_key] if col_key in raw_ci_qty.columns else 0
            ci_expanded_data[col_key] = q_val
    return pd.DataFrame(ci_expanded_data, index=raw_ci_qty.index)


@st.cache_data
def cached_client_item_qty_pivot(df_client_filtered, years, all_months):
    return _client_item_qty_pivot_compute(df_client_filtered, years, all_months)
# ==========================================
# ★ 초고속 빈 껍데기 필터링 로직 ★
# ==========================================
def prepare_active_df_fast(df, target_col):
    if df is None or df.empty:
        return None, [], None
    
    df_active = df.loc[(df != 0).any(axis=1), (df != 0).any(axis=0)].copy()
    
    if df_active.empty:
        return None, [], None
    
    df_active.index.name = None
    df_active = df_active.reset_index().rename(columns={"index": "품목명"})
    df_active.columns.name = None 
    numeric_cols = [c for c in df_active.columns if c != "품목명"]
    highlight_col_name = None
    if target_col and target_col in df_active.columns:
        highlight_col_name = target_col
        
    return df_active, numeric_cols, highlight_col_name
@st.cache_data
def cached_prepare_active_df(df, target_col):
    """Tab3 표 렌더용 활성 행·열 필터 (캐시)."""
    return prepare_active_df_fast(df, target_col)
DEBT_PINK_SOFT = "#FFE4E6"
# 업체별 교차 구분색: 밝게 ↔ 다음 업체는 흐린 연한색 (금액 히트맵 그라디언트 아님)
DEBT_CLIENT_STRIPE_A = "#DCEEFF"
DEBT_CLIENT_STRIPE_B = "#F1F4F7"
DEBT_CLIENT_SEP = ""  # 구분선 없이 교차 배경색으로 거래처 구분
# 채권 히트맵(미사용·호환용) — 스크린샷 상한까지만
_DEBT_CMAP_BLUE = LinearSegmentedColormap.from_list(
    "debt_blue_cap", ["#FFFFFF", "#DEEBF7", "#9DC3E6", "#5B9BD5"]
)
_DEBT_CMAP_GREEN = LinearSegmentedColormap.from_list(
    "debt_green_cap", ["#FFFFFF", "#E2EFDA", "#A9D08E", "#70AD47"]
)


def _debt_heat_cell_css(val, vmin, vmax, family="blue"):
    """홀수거래처=파란 · 짝수=초록. 0=흰색 · 진하기 상한=스크린샷 수준."""
    try:
        v = abs(float(val))
    except (TypeError, ValueError):
        return "background-color:#FFFFFF;color:#31333F;"
    if vmax <= vmin or v < 1e-12:
        return "background-color:#FFFFFF;color:#31333F;"
    vs = float(np.sqrt(v))
    vmax_s = float(np.sqrt(max(vmax, 0.0)))
    t = float(max(0.0, min(1.0, vs / vmax_s))) if vmax_s > 0 else 0.0
    cmap = _DEBT_CMAP_BLUE if family != "green" else _DEBT_CMAP_GREEN
    try:
        r, g, b, _a = cmap(t)
        bg = f"#{int(round(r * 255)):02x}{int(round(g * 255)):02x}{int(round(b * 255)):02x}"
    except Exception:
        bg = "#FFFFFF"
    # 상한 색이 밝아 글자는 항상 진한 회색
    return f"background-color:{bg};color:#31333F;"


def _debt_blues_cell_css(val, vmin, vmax):
    """하위 호환: 파란 계열."""
    return _debt_heat_cell_css(val, vmin, vmax, family="blue")


def _debt_gubun_vmax(abs_vals):
    """구분별 스케일: 양의 값 95퍼센타일(없으면 max)."""
    pos = abs_vals[abs_vals > 1e-12]
    if pos.size == 0:
        return 0.0
    try:
        return float(max(np.percentile(pos, 95), pos.min()))
    except Exception:
        return float(np.nanmax(pos))


def _debt_client_color_family_map(clients_unique):
    """하위 호환: 홀수=파란, 짝수=초록."""
    out = {}
    n = 0
    for client in clients_unique:
        if client == "📌 [전체 합계]":
            out[client] = "blue"
            continue
        n += 1
        out[client] = "blue" if (n % 2 == 1) else "green"
    return out


def _debt_client_stripe_map(clients_unique):
    """거래처 교차 배경: 홀수=밝은색, 짝수=흐린 연한색."""
    out = {}
    n = 0
    for client in clients_unique:
        if client == "📌 [전체 합계]":
            out[client] = "#E2E8F0"
            continue
        n += 1
        out[client] = DEBT_CLIENT_STRIPE_A if (n % 2 == 1) else DEBT_CLIENT_STRIPE_B
    return out


def _debt_family_tint(family="blue", strength=0.30):
    """거래처/구분/결제/연체 열용 연한 배경 (같은 계열 그라디언트)."""
    try:
        t = float(max(0.0, min(1.0, strength)))
        cmap = _DEBT_CMAP_BLUE if family != "green" else _DEBT_CMAP_GREEN
        r, g, b, _a = cmap(t)
        return f"#{int(round(r * 255)):02x}{int(round(g * 255)):02x}{int(round(b * 255)):02x}"
    except Exception:
        return "#DEEBF7" if family != "green" else "#E2EFDA"


def payment_term_credit_months(term):
    """결제조건 → 정상채권으로 인정하는 최대 경과개월(age).
    age0=당월. 익월말 → age<=1(당월·전월) 정상, age>=2 연체.
    """
    if not term or not str(term).strip():
        return 1
    t = str(term).replace(" ", "").replace("　", "")
    if "선매출" in t:
        return 99
    if "당월" in t or "발행후" in t:
        return 0
    m = re.search(r"(\d+)일", t)
    if m:
        days = int(m.group(1))
        # 40일 ≈ 다다음달 10일 결제 → 2개월 유예 / 60일+ → 2개월 유지
        if days >= 40:
            return 2
        return 1
    if "2개월" in t or "이개월" in t:
        return 2
    if "익월말60" in t:
        return 2
    if "bulk-2" in t.lower() or "bulk-2개월" in t or "/bulk" in t.lower():
        return 2
    if "익월" in t:
        return 1
    return 1
def analyze_client_ar(sales_vals, bal_vals, credit_months, current_idx):
    """당월 잔액 배분 → (정상액, 연체액, 연체 매출열 set, 연체개월수).
    연체개월수 = 결제조건 초과 경과개월의 최대값. 잔액0 → 0.
    """
    try:
        cur_bal = float(bal_vals[current_idx]) if pd.notna(bal_vals[current_idx]) else 0.0
    except (TypeError, ValueError, IndexError):
        cur_bal = 0.0
    if cur_bal <= 0:
        return 0.0, 0.0, set(), 0
    remaining = cur_bal
    normal = 0.0
    overdue = 0.0
    pink_cols = set()
    overdue_months = 0
    for c in range(current_idx, -1, -1):
        if remaining <= 0:
            break
        try:
            sal = float(sales_vals[c]) if pd.notna(sales_vals[c]) else 0.0
        except (TypeError, ValueError):
            sal = 0.0
        sal = max(sal, 0.0)
        portion = min(sal, remaining) if sal > 0 else 0.0
        if portion > 0:
            age = current_idx - c
            if age <= credit_months:
                normal += portion
            else:
                overdue += portion
                pink_cols.add(c)
                overdue_months = max(overdue_months, age - credit_months)
            remaining -= portion
    if remaining > 0:
        overdue += remaining
        overdue_months = max(overdue_months, max(1, current_idx - credit_months))
    return normal, overdue, pink_cols, overdue_months
def format_debt_status_label(overdue_amt, overdue_months):
    """정상 / 연체 1~3개월 / 악성(연체 4개월+)."""
    if overdue_amt <= 0 or overdue_months <= 0:
        return "정상"
    if overdue_months >= 4:
        return "악성"
    return f"연체 {int(overdue_months)}개월"
@st.cache_data(show_spinner=False, max_entries=64)
def apply_debt_style_fast(df, highlight_debt=True, payment_terms_map=None):
    """업체별 교차 구분색(밝음/흐린연한) + 연체 분홍. 금액 히트맵 그라디언트 없음."""
    styles = np.full(df.shape, "", dtype=object)
    terms_map = payment_terms_map or {}
    clients = df.index.get_level_values("거래처")
    gubuns = df.index.get_level_values("구분")
    u_clients_fast = clients.unique()
    is_total = clients.to_numpy() == "📌 [전체 합계]"
    stripe_map = _debt_client_stripe_map(u_clients_fast)
    client_arr = clients.to_numpy()

    # 1) 합계=회색 · 그 외=업체 교차색 (금액 그라디언트 없음)
    for r in range(df.shape[0]):
        if is_total[r]:
            styles[r, :] = "background-color:#E2E8F0;font-weight:700;color:#0F172A;"
        else:
            bg = stripe_map.get(client_arr[r], DEBT_CLIENT_STRIPE_A)
            styles[r, :] = f"background-color:{bg};color:#31333F;"

    def apply_pink_cell(old_style, pink_bg=DEBT_PINK_SOFT):
        s = re.sub(r"background-color:\s*#[0-9a-fA-F]+;", "", old_style or "")
        s = re.sub(r"color:\s*#[0-9a-fA-F]+;", "", s)
        s = re.sub(r"font-weight:\s*\d+;", "", s)
        return s + f" background-color: {pink_bg};color:#9F1239;"

    if df.shape[1] == 0:
        return pd.DataFrame(styles, index=df.index, columns=df.columns)
    current_month_idx = df.shape[1] - 1
    for client in u_clients_fast:
        if client == "📌 [전체 합계]":
            continue
        client_rows = np.where(clients == client)[0]
        i_sal = -1
        i_bal = -1
        for r in client_rows:
            if gubuns[r] == "매출":
                i_sal = r
            elif gubuns[r] == "잔액":
                i_bal = r
        if i_sal == -1 or i_bal == -1:
            continue
        term = resolve_payment_term(client, terms_map)
        credit = payment_term_credit_months(term)
        sales_vals = [df.iat[i_sal, c] for c in range(df.shape[1])]
        bal_vals = [df.iat[i_bal, c] for c in range(df.shape[1])]
        _normal, overdue, pink_cols, _od_m = analyze_client_ar(
            sales_vals, bal_vals, credit, current_month_idx
        )
        if overdue > 0:
            styles[i_bal, current_month_idx] = apply_pink_cell(
                styles[i_bal, current_month_idx], DEBT_PINK_SOFT
            )
            for c in pink_cols:
                styles[i_sal, c] = apply_pink_cell(styles[i_sal, c], DEBT_PINK_SOFT)
    return pd.DataFrame(styles, index=df.index, columns=df.columns)
@st.cache_data(show_spinner=False, max_entries=64)
def compute_debt_status_by_client(disp_debt, payment_terms_map=None):
    """거래처 → 채권구분 라벨 (정상 / 연체 1~3개월 / 악성)."""
    terms_map = payment_terms_map or {}
    if disp_debt is None or disp_debt.empty:
        return {}
    clients = disp_debt.index.get_level_values("거래처")
    gubuns = disp_debt.index.get_level_values("구분")
    current_idx = disp_debt.shape[1] - 1
    out = {}
    for client in clients.unique():
        if client == "📌 [전체 합계]":
            continue
        rows = np.where(clients == client)[0]
        i_sal = i_bal = -1
        for r in rows:
            if gubuns[r] == "매출":
                i_sal = r
            elif gubuns[r] == "잔액":
                i_bal = r
        if i_sal < 0 or i_bal < 0 or current_idx < 0:
            out[client] = "정상"
            continue
        term = resolve_payment_term(client, terms_map)
        credit = payment_term_credit_months(term)
        sales_vals = [disp_debt.iat[i_sal, c] for c in range(disp_debt.shape[1])]
        bal_vals = [disp_debt.iat[i_bal, c] for c in range(disp_debt.shape[1])]
        _n, overdue, _p, od_m = analyze_client_ar(sales_vals, bal_vals, credit, current_idx)
        out[client] = format_debt_status_label(overdue, od_m)
    return out
def _debt_label_cell_style(client, gubun, color_map, compact=False):
    """채권표 거래처/구분 — 거래처분석 표와 같은 글꼴·13px·보통 굵기."""
    pad = "5px 5px" if compact else "6px 8px"
    base = (
        f"padding:{pad};border-bottom:1px solid #CBD5E1;white-space:nowrap;"
        "font-size:13px;font-weight:400;line-height:1.35;vertical-align:middle;"
        "font-family:inherit;"
        "overflow:hidden;text-overflow:ellipsis;color:#31333F;"
    )
    if client == "📌 [전체 합계]":
        return base + "background-color:#E2E8F0;font-weight:700;text-align:center;"
    bg = color_map.get(client, "#FFFFFF")
    return base + f"background-color:{bg};text-align:center;"
def _debt_num_cell_font(compact=False):
    """채권표 숫자 — 거래처분석 표와 같은 글꼴·13px·보통 굵기."""
    pad = "5px 5px" if compact else "6px 8px"
    return (
        f"padding:{pad};border-bottom:1px solid #CBD5E1;white-space:nowrap;"
        "font-size:13px;font-weight:400;line-height:1.35;vertical-align:middle;text-align:center;"
        "font-family:inherit;"
        "font-variant-numeric:tabular-nums;color:#31333F;"
    )
PAYMENT_TERMS_PATH = os.path.join(CACHE_DIR, "payment_terms.csv")
PAYMENT_TERMS_FALLBACK = os.path.join(os.path.dirname(os.path.abspath(__file__)), "payment_terms.csv")
@st.cache_data(show_spinner=False)
def load_payment_terms_map():
    """거래처별 결제조건 로드 (입금기준표 반영)."""
    path = PAYMENT_TERMS_PATH if os.path.exists(PAYMENT_TERMS_PATH) else PAYMENT_TERMS_FALLBACK
    if not os.path.exists(path):
        return {}
    try:
        df = pd.read_csv(path, encoding="utf-8-sig")
    except Exception:
        try:
            df = pd.read_csv(path, encoding="cp949")
        except Exception:
            return {}
    if "거래처" not in df.columns or "결제조건" not in df.columns:
        return {}
    out = {}
    for _, row in df.iterrows():
        name = str(row["거래처"]).strip()
        term = "" if pd.isna(row["결제조건"]) else str(row["결제조건"]).strip()
        if name:
            out[name] = term
    return out
def resolve_payment_term(client_name, terms_map):
    """정확 매칭 → strip 매칭 → 접두(가스코아산/세진가스텍) 규칙."""
    if not client_name or client_name == "📌 [전체 합계]":
        return ""
    name = str(client_name)
    if name in terms_map:
        return terms_map[name]
    stripped = name.strip()
    if stripped in terms_map:
        return terms_map[stripped]
    for k, v in terms_map.items():
        if k.strip() == stripped:
            return v
    if name.startswith("가스코아산") or name.startswith("Z가스코아산"):
        return terms_map.get("가스코아산.", "익월말현금")
    if name.startswith("세진가스텍"):
        return "2개월"
    return ""
def render_interactive_html_table(
    headers,
    body_html,
    height=420,
    show_sum_popup=False,
    toolbar_hint=None,
    freeze_left_cols=0,
    freeze_left_widths=None,
    freeze_right_header=False,
    freeze_right_widths=None,
):
    hint = toolbar_hint or "셀 클릭 · 방향키 이동 · ⌘/Ctrl+클릭 또는 ⊕다중선택 · 복사 버튼/⌘C"
    sum_controls = ""
    if show_sum_popup:
        sum_controls = """
            <div class="dash-op-bar" id="dashOpBar" title="셀 선택 시 +/− 적용">
                <span class="dash-op-label">연산</span>
                <button type="button" class="dash-op-btn active" id="dashOpAdd">+</button>
                <button type="button" class="dash-op-btn" id="dashOpSub">−</button>
                <button type="button" class="dash-op-btn dash-op-reset" id="dashOpReset">초기화</button>
            </div>
            <div class="dash-sum-inline" id="dashSumInline">
                <span class="dash-sum-label">선택 합계</span>
                <span id="dashSumValue">0</span>
                <span class="dash-sum-meta" id="dashSumCount">0개</span>
            </div>
        """
    freeze_css = ""
    left_freeze_px = 0
    right_freeze_px = 0
    parts = [
        """
        thead th {
            position: sticky;
            top: 0;
            z-index: 5;
            background: #F0F2F6 !important;
            box-shadow: 0 1px 0 #CBD5E1;
        }
        """
    ]
    if freeze_left_cols > 0:
        widths = freeze_left_widths or ([150, 64] + [100] * max(0, freeze_left_cols - 2))
        left = 0
        for i in range(min(freeze_left_cols, len(widths))):
            w = widths[i]
            parts.append(
                f"""
        th.dash-freeze-{i}, td.dash-freeze-{i} {{
            position: sticky;
            left: {left}px;
            min-width: {w}px;
            max-width: {w}px;
            width: {w}px;
            box-shadow: 2px 0 0 #CBD5E1;
            overflow: hidden;
            text-overflow: ellipsis;
        }}
        th.dash-freeze-{i} {{
            top: 0;
            z-index: 8;
            background: #F0F2F6 !important;
        }}
        td.dash-freeze-{i} {{
            z-index: 4;
        }}
                """
            )
            left += w
        left_freeze_px = int(left)
    if freeze_right_header:
        # 우측 2열: r0=연체(right:0), r1=결제(right:r0폭)
        rw = freeze_right_widths or [64, 72]
        r0_w = int(rw[0]) if len(rw) > 0 else 64
        r1_w = int(rw[1]) if len(rw) > 1 else 72
        right_freeze_px = r0_w + r1_w
        parts.append(
            f"""
        th.dash-freeze-r0, td.dash-freeze-r0 {{
            position: sticky;
            right: 0;
            z-index: 6;
            min-width: {r0_w}px;
            max-width: {r0_w}px;
            width: {r0_w}px;
            box-shadow: -1px 0 0 #E2E8F0;
            background-clip: padding-box;
            word-break: keep-all;
        }}
        th.dash-freeze-r1, td.dash-freeze-r1 {{
            position: sticky;
            right: {r0_w}px;
            z-index: 6;
            min-width: {r1_w}px;
            max-width: {r1_w}px;
            width: {r1_w}px;
            box-shadow: -1px 0 0 #E2E8F0;
            background-clip: padding-box;
            word-break: keep-all;
            overflow: hidden;
        }}
        th.dash-freeze-r0, th.dash-freeze-r1 {{
            top: 0;
            z-index: 9;
            background: #F0F2F6 !important;
            color: #31333F;
            font-weight: 600;
        }}
        td.dash-freeze-r0, td.dash-freeze-r1 {{
            z-index: 5;
        }}
            """
        )
    freeze_css = "".join(parts)
    header_cells = []
    n_h = len(headers)
    for i, h in enumerate(headers):
        classes = []
        if i < freeze_left_cols:
            classes.append(f"dash-freeze-{i}")
        if freeze_right_header and n_h >= 2:
            if i == n_h - 1:
                classes.append("dash-freeze-r0")  # 연체개월수
            elif i == n_h - 2:
                classes.append("dash-freeze-r1")  # 결제조건
        freeze_cls = f' class="{" ".join(classes)}"' if classes else ""
        header_cells.append(
            f'<th{freeze_cls} style="padding:6px 8px;border-bottom:1px solid #E2E8F0;'
            f'background:#F0F2F6;text-align:center;vertical-align:middle;'
            f'font-size:13px;font-weight:600;white-space:nowrap;color:#31333F;">'
            f'{html.escape(str(h))}</th>'
        )
    page_html = f"""
    <!DOCTYPE html>
    <html><head><meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Source+Sans+3:wght@400;600;700&display=swap">
    <style>
        html, body {{
            margin: 0;
            height: 100%;
            overflow: hidden;
            font-family: "Source Sans 3", "Source Sans Pro", "Segoe UI", Roboto,
                "Helvetica Neue", Arial, "Apple SD Gothic Neo", "Noto Sans KR", sans-serif;
            -webkit-font-smoothing: antialiased;
            font-size: 13px;
            font-weight: 400;
            color: #31333F;
        }}
        .dash-shell {{
            display: flex;
            flex-direction: column;
            height: 100%;
            min-height: 100%;
        }}
        .dash-table-toolbar {{
            padding: 6px 10px;
            font-size: 12px;
            color: #64748B;
            background: #F8FAFC;
            border: 1px solid #E2E8F0;
            border-bottom: none;
            border-radius: 4px 4px 0 0;
            display: flex;
            gap: 8px;
            align-items: center;
            flex-wrap: wrap;
            flex-shrink: 0;
        }}
        .dash-action-btn, .dash-multi-btn {{
            padding: 4px 10px;
            font-size: 12px;
            border: 1px solid #CBD5E1;
            border-radius: 4px;
            background: #fff;
            cursor: pointer;
            color: #334155;
        }}
        .dash-multi-btn.active {{ background: #DBEAFE; border-color: #2563EB; color: #1D4ED8; }}
        .dash-op-bar {{
            display: inline-flex;
            align-items: center;
            gap: 4px;
            margin-left: 6px;
            padding: 2px 8px;
            border: 1px solid #E2E8F0;
            border-radius: 6px;
            background: #fff;
            flex: 0 0 auto;
        }}
        .dash-op-label {{
            font-size: 11px;
            color: #64748B;
            margin-right: 2px;
        }}
        .dash-op-btn {{
            min-width: 28px;
            padding: 3px 9px;
            font-size: 13px;
            font-weight: 700;
            line-height: 1.2;
            border: 1px solid #CBD5E1;
            border-radius: 4px;
            background: #F8FAFC;
            cursor: pointer;
            color: #334155;
        }}
        .dash-op-btn#dashOpAdd.active {{
            background: #DBEAFE;
            border-color: #2563EB;
            color: #1D4ED8;
        }}
        .dash-op-btn#dashOpSub.active {{
            background: #FEE2E2;
            border-color: #DC2626;
            color: #B91C1C;
        }}
        .dash-op-btn.dash-op-reset {{
            font-size: 11px;
            font-weight: 600;
            min-width: auto;
            padding: 3px 8px;
        }}
        .dash-sum-inline {{
            display: none;
            margin-left: auto;
            align-items: center;
            gap: 8px;
            padding: 4px 10px;
            border-radius: 6px;
            background: #1E293B;
            color: #fff;
            font-size: 13px;
            white-space: nowrap;
        }}
        .dash-sum-inline.show {{ display: inline-flex; }}
        .dash-sum-label {{ opacity: 0.85; font-size: 12px; }}
        #dashSumValue {{ font-size: 15px; font-weight: 700; }}
        .dash-sum-meta {{ opacity: 0.75; font-size: 11px; }}
        .dash-cell-selectable.selected.dash-op-minus {{
            outline-color: #DC2626;
            background-color: #FEE2E2 !important;
        }}
        .wrap {{
            flex: 1 1 auto;
            min-height: 0;
            overflow: auto;
            -webkit-overflow-scrolling: touch;
            overscroll-behavior: contain;
            touch-action: pan-x pan-y;
            border: 1px solid #E2E8F0;
            border-radius: 0 0 4px 4px;
            background: #fff;
        }}
        table {{ width: max-content; min-width: 100%; border-collapse: separate; border-spacing: 0; }}
        th, td {{ font-weight: 400; border-right: 1px solid #CBD5E1; }}
        th:last-child, td:last-child {{ border-right: none; }}
        .dash-cell-selectable {{ cursor: cell; user-select: none; -webkit-user-select: none; }}
        .dash-cell-selectable.selected {{
            outline: 2px solid #2563EB;
            outline-offset: -2px;
            background-color: #DBEAFE !important;
        }}
        #dashTable tbody td.dash-cell-focus {{
            outline: 2px solid #1D4ED8;
            outline-offset: -2px;
            box-shadow: inset 0 0 0 1px #93C5FD;
        }}
        .wrap:focus {{ outline: none; }}
        .wrap:focus-visible {{ box-shadow: inset 0 0 0 2px #93C5FD; }}
        {freeze_css}
    </style></head><body>
    <div class="dash-shell">
    <div class="dash-table-toolbar">
        <span>{html.escape(hint)}</span>
        <button type="button" class="dash-multi-btn" id="dashMultiBtn">⊕ 다중선택</button>
        <button type="button" class="dash-action-btn" id="dashCopyBtn">📋 선택 복사</button>
        {sum_controls}
    </div>
    <div class="wrap" id="dashWrap" tabindex="0" aria-label="표 키보드 탐색">
        <table id="dashTable">
            <thead><tr>{''.join(header_cells)}</tr></thead>
            <tbody>{body_html}</tbody>
        </table>
    </div>
    </div>
    <script>
    (function() {{
        const showSum = {'true' if show_sum_popup else 'false'};
        const selected = new Set();
        const cellSign = new WeakMap();
        let multiMode = false;
        let opSign = 1; // +1 더하기, -1 빼기
        let focusCell = null;
        const popup = document.getElementById('dashSumInline');
        const sumValue = document.getElementById('dashSumValue');
        const sumCount = document.getElementById('dashSumCount');
        const wrap = document.getElementById('dashWrap');
        const table = document.getElementById('dashTable');
        const opAddBtn = document.getElementById('dashOpAdd');
        const opSubBtn = document.getElementById('dashOpSub');
        const opResetBtn = document.getElementById('dashOpReset');
        // sticky 고정열 폭 — scrollIntoView(nearest)는 가려진 칸을 보이도록 스크롤하지 않음
        const LEFT_FREEZE_PX = {int(left_freeze_px)};
        const RIGHT_FREEZE_PX = {int(right_freeze_px)};
        const HEADER_STICKY_PX = 34;
        function scrollCellIntoView(td) {{
            if (!wrap || !td) return;
            try {{
                const wr = wrap.getBoundingClientRect();
                const tr = td.getBoundingClientRect();
                const padL = LEFT_FREEZE_PX + 6;
                const padR = RIGHT_FREEZE_PX + 6;
                let dx = 0;
                if (tr.left < wr.left + padL) {{
                    dx = tr.left - (wr.left + padL);
                }} else if (tr.right > wr.right - padR) {{
                    dx = tr.right - (wr.right - padR);
                }}
                if (dx) wrap.scrollLeft += dx;
                let dy = 0;
                if (tr.top < wr.top + HEADER_STICKY_PX) {{
                    dy = tr.top - (wr.top + HEADER_STICKY_PX);
                }} else if (tr.bottom > wr.bottom - 4) {{
                    dy = tr.bottom - (wr.bottom - 4);
                }}
                if (dy) wrap.scrollTop += dy;
            }} catch (e) {{
                try {{ td.scrollIntoView({{ block: 'nearest', inline: 'nearest' }}); }} catch (e2) {{}}
            }}
        }}
        function fmt(n) {{
            return Math.round(n).toLocaleString('ko-KR');
        }}
        function setOpSign(s) {{
            opSign = s >= 0 ? 1 : -1;
            if (opAddBtn) opAddBtn.classList.toggle('active', opSign > 0);
            if (opSubBtn) opSubBtn.classList.toggle('active', opSign < 0);
        }}
        function clearSelection() {{
            selected.forEach(el => {{
                el.classList.remove('selected');
                el.classList.remove('dash-op-minus');
            }});
            selected.clear();
            updateSumUI();
        }}
        function applyCellSign(td, sign) {{
            if (!td) return;
            cellSign.set(td, sign >= 0 ? 1 : -1);
            if (sign < 0) td.classList.add('dash-op-minus');
            else td.classList.remove('dash-op-minus');
        }}
        function updateSumUI() {{
            if (!showSum) return;
            let total = 0, count = 0, plusN = 0, minusN = 0;
            selected.forEach(td => {{
                const raw = td.dataset.raw;
                if (raw === undefined || raw === '') return;
                const v = parseFloat(raw);
                if (isNaN(v)) return;
                const s = cellSign.get(td);
                const sign = (s === undefined || s === null) ? 1 : s;
                total += v * sign;
                count += 1;
                if (sign < 0) minusN += 1;
                else plusN += 1;
            }});
            if (count > 0) {{
                if (sumValue) sumValue.textContent = fmt(total);
                if (sumCount) {{
                    let meta = count + '개 숫자 셀';
                    if (minusN > 0) meta += ' · +' + plusN + '/−' + minusN;
                    sumCount.textContent = meta;
                }}
                if (popup) popup.classList.add('show');
            }} else {{
                if (popup) popup.classList.remove('show');
            }}
        }}
        function clearFocusMark() {{
            table.querySelectorAll('td.dash-cell-focus').forEach(el => el.classList.remove('dash-cell-focus'));
        }}
        function focusWrap() {{
            try {{ wrap && wrap.focus({{ preventScroll: true }}); }} catch (e) {{
                try {{ wrap && wrap.focus(); }} catch (e2) {{}}
            }}
        }}
        function selectCell(td, additive) {{
            if (!td) return;
            focusCell = td;
            clearFocusMark();
            td.classList.add('dash-cell-focus');
            if (!additive) {{
                selected.forEach(el => {{
                    el.classList.remove('selected');
                    el.classList.remove('dash-op-minus');
                }});
                selected.clear();
            }}
            if (td.classList.contains('dash-cell-selectable')) {{
                if (additive && td.classList.contains('selected')) {{
                    const cur = cellSign.get(td);
                    const curSign = (cur === undefined || cur === null) ? 1 : cur;
                    if (curSign !== opSign) {{
                        applyCellSign(td, opSign);
                    }} else {{
                        td.classList.remove('selected');
                        td.classList.remove('dash-op-minus');
                        selected.delete(td);
                    }}
                }} else {{
                    td.classList.add('selected');
                    selected.add(td);
                    applyCellSign(td, opSign);
                }}
            }}
            try {{
                scrollCellIntoView(td);
            }} catch (e) {{}}
            updateSumUI();
        }}
        function cellCoord(td) {{
            const tr = td.parentElement;
            const rows = Array.from(table.querySelectorAll('tbody tr'));
            const cells = Array.from(tr.children);
            return {{ r: rows.indexOf(tr), c: cells.indexOf(td), rows: rows }};
        }}
        function moveByArrow(dr, dc, additive) {{
            const rows = Array.from(table.querySelectorAll('tbody tr'));
            if (!rows.length) return;
            let cur = focusCell;
            if (!cur || !table.contains(cur)) {{
                cur = selected.size ? Array.from(selected)[selected.size - 1] : null;
            }}
            if (!cur || !table.contains(cur)) {{
                const first = rows[0].querySelector('td');
                if (first) selectCell(first, false);
                return;
            }}
            const {{ r, c }} = cellCoord(cur);
            const nr = Math.max(0, Math.min(rows.length - 1, r + dr));
            const tds = Array.from(rows[nr].children);
            if (!tds.length) return;
            const nc = Math.max(0, Math.min(tds.length - 1, c + dc));
            selectCell(tds[nc], additive);
        }}
        table.querySelectorAll('tbody td').forEach(td => {{
            td.addEventListener('click', function(e) {{
                const additive = multiMode || e.ctrlKey || e.metaKey;
                selectCell(td, additive);
                focusWrap();
            }});
        }});
        document.getElementById('dashMultiBtn').addEventListener('click', function() {{
            multiMode = !multiMode;
            this.classList.toggle('active', multiMode);
            focusWrap();
        }});
        if (opAddBtn) opAddBtn.addEventListener('click', function() {{
            setOpSign(1);
            focusWrap();
        }});
        if (opSubBtn) opSubBtn.addEventListener('click', function() {{
            setOpSign(-1);
            focusWrap();
        }});
        if (opResetBtn) opResetBtn.addEventListener('click', function() {{
            clearSelection();
            setOpSign(1);
            clearFocusMark();
            focusCell = null;
            focusWrap();
        }});
        if (showSum) setOpSign(1);
        function selectedText() {{
            const rows = new Map();
            selected.forEach(td => {{
                const tr = td.parentElement;
                if (!tr) return;
                const cells = Array.from(tr.querySelectorAll('td'));
                const idx = cells.indexOf(td);
                const key = Array.from(tr.parentElement.children).indexOf(tr);
                if (!rows.has(key)) rows.set(key, {{ order: key, parts: [] }});
                const label = (td.dataset.raw !== undefined && td.dataset.raw !== '')
                    ? td.dataset.raw
                    : (td.textContent || '').trim();
                rows.get(key).parts.push({{ idx: idx, text: label }});
            }});
            return Array.from(rows.values())
                .sort((a, b) => a.order - b.order)
                .map(r => r.parts.sort((a, b) => a.idx - b.idx).map(p => p.text).join('\\t'))
                .join('\\n');
        }}
        async function copySelected() {{
            const text = selectedText();
            const btn = document.getElementById('dashCopyBtn');
            if (!text) {{
                if (btn) {{
                    const prev = btn.textContent;
                    btn.textContent = '선택 없음';
                    setTimeout(() => {{ btn.textContent = prev; }}, 900);
                }}
                return;
            }}
            try {{
                if (navigator.clipboard && navigator.clipboard.writeText) {{
                    await navigator.clipboard.writeText(text);
                }} else {{
                    const ta = document.createElement('textarea');
                    ta.value = text;
                    ta.style.position = 'fixed';
                    ta.style.left = '-9999px';
                    document.body.appendChild(ta);
                    ta.select();
                    document.execCommand('copy');
                    document.body.removeChild(ta);
                }}
                if (btn) {{
                    const prev = btn.textContent;
                    btn.textContent = '✓ 복사됨';
                    setTimeout(() => {{ btn.textContent = prev; }}, 900);
                }}
            }} catch (err) {{
                if (btn) {{
                    const prev = btn.textContent;
                    btn.textContent = '복사 실패';
                    setTimeout(() => {{ btn.textContent = prev; }}, 900);
                }}
            }}
        }}
        const copyBtn = document.getElementById('dashCopyBtn');
        if (copyBtn) copyBtn.addEventListener('click', function(e) {{
            e.preventDefault();
            copySelected();
        }});
        document.addEventListener('keydown', function(e) {{
            const tag = (e.target && e.target.tagName) ? e.target.tagName.toLowerCase() : '';
            if (tag === 'input' || tag === 'textarea' || (e.target && e.target.isContentEditable)) return;
            if ((e.metaKey || e.ctrlKey) && (e.key === 'c' || e.key === 'C')) {{
                if (selected.size > 0) {{
                    e.preventDefault();
                    copySelected();
                }}
                return;
            }}
            const key = e.key;
            if (key !== 'ArrowUp' && key !== 'ArrowDown' && key !== 'ArrowLeft' && key !== 'ArrowRight') return;
            // 표 영역 포커스(또는 셀 선택) 있을 때만 — 사이드바/다른 위젯 방향키 방해 금지
            const inTable = wrap && (wrap === document.activeElement || wrap.contains(document.activeElement)
                || (focusCell && table.contains(focusCell)) || selected.size > 0);
            if (!inTable) return;
            e.preventDefault();
            e.stopPropagation();
            const additive = multiMode || e.shiftKey;
            if (key === 'ArrowUp') moveByArrow(-1, 0, additive);
            else if (key === 'ArrowDown') moveByArrow(1, 0, additive);
            else if (key === 'ArrowLeft') moveByArrow(0, -1, additive);
            else if (key === 'ArrowRight') moveByArrow(0, 1, additive);
            focusWrap();
        }});
    }})();
    </script>
    </body></html>
    """
    components.html(page_html, height=height, scrolling=True)
def render_tab3_dataframe_table(
    df, fmt, target_col, key_prefix="tab3", table_kind="sales", sort_order=None,
    label_html=None, xlsx_name=None,
):
    """Tab3 표 — 연한 파스텔 그라디언트 + 선택 행 복사.
    sort_order: 단가표용 품목명 순서(매출액 내림차순 인덱스).
    """
    df_active, numeric_cols, highlight_col_name = cached_prepare_active_df(df, target_col)
    if df_active is None or df_active.empty:
        return
    annual_cols = [c for c in numeric_cols if "연간총합" in str(c)]
    month_cols = [c for c in numeric_cols if "연간총합" not in str(c)]
    # 정렬: 단가표는 매출액 순(sort_order), 그 외는 해당 표 고실적 순
    if table_kind == "price" and sort_order is not None:
        rank = {name: i for i, name in enumerate(sort_order)}
        df_active = df_active.assign(
            _rk=df_active["품목명"].map(lambda x: rank.get(x, 10**9))
        ).sort_values(by="_rk").drop(columns=["_rk"])
    else:
        sort_col = None
        if table_kind != "price":
            if annual_cols:
                sort_col = annual_cols[0]
            elif highlight_col_name in numeric_cols:
                sort_col = highlight_col_name
            elif month_cols:
                sort_col = month_cols[0]
        if sort_col and sort_col in df_active.columns:
            df_active = df_active.sort_values(by=sort_col, ascending=False, na_position="last")
        elif numeric_cols and table_kind != "price":
            df_active = df_active.assign(_rk=df_active[numeric_cols].sum(axis=1)).sort_values(
                by="_rk", ascending=False
            ).drop(columns=["_rk"])
    styled = df_active.style.format(fmt, subset=numeric_cols)
    # 파스텔 히트맵 — 매출/출고만 (적용단가는 그라디언트 없음)
    if table_kind == "price":
        if highlight_col_name and highlight_col_name in numeric_cols:
            styled = styled.apply(
                lambda s: ["color:#B91C1C;background-color:#FEE2E2;"] * len(s),
                subset=[highlight_col_name],
                axis=0,
            )
        styled = styled.apply(
            lambda col: (
                ["border-right:2px solid #CBD5E1;background-color:#FAFAFA;"] * len(col)
                if col.name == "품목명"
                else [""] * len(col)
            ),
            axis=0,
        )
    else:
        cmap_month = _TAB3_CMAP_BLUE if table_kind == "sales" else _TAB3_CMAP_GREEN
        if month_cols:
            styled = styled.background_gradient(
                cmap=cmap_month, subset=month_cols, axis=0
            )
            styled = styled.set_properties(subset=month_cols, **{"color": "#0F172A"})
        if annual_cols:
            styled = styled.background_gradient(
                cmap=_TAB3_CMAP_ORANGE, subset=annual_cols, axis=0
            )
            styled = styled.set_properties(
                subset=annual_cols,
                **{
                    "font-weight": "700",
                    "border-left": "2px solid #FDBA74",
                    "color": "#0F172A",
                },
            )
        if highlight_col_name and highlight_col_name in numeric_cols:
            styled = styled.apply(
                lambda s: [
                    "color:#9F1239;font-weight:700;background-color:#FFE4E6;"
                    "border-left:2px solid #FB7185;border-right:2px solid #FB7185;"
                ]
                * len(s),
                subset=[highlight_col_name],
                axis=0,
            )
        styled = styled.apply(
            lambda col: (
                [
                    "font-weight:700;background-color:#F8FAFC;color:#0F172A;"
                    "border-right:2px solid #94A3B8;"
                ]
                * len(col)
                if col.name == "품목명"
                else [""] * len(col)
            ),
            axis=0,
        )
    if label_html or xlsx_name:
        _dash_label_with_xlsx(
            label_html or "",
            key=f"{key_prefix}_xlsx",
            styler=styled,
            file_name=xlsx_name or f"{key_prefix}.xlsx",
            hide_index=True,
            sheet=str(key_prefix)[:31],
        )
    event = st.dataframe(
        styled,
        use_container_width=True,
        height=420,
        hide_index=True,
        key=f"{key_prefix}_grid",
        on_select="rerun",
        selection_mode="multi-row",
        column_config={
            "품목명": st.column_config.TextColumn("품목명", width="medium"),
        },
    )
    rows = []
    try:
        rows = list(event.selection.rows or [])
    except Exception:
        rows = []
    if rows:
        subset = df_active.iloc[rows].copy()
        for c in numeric_cols:
            if c in subset.columns:
                subset[c] = pd.to_numeric(subset[c], errors="coerce").map(
                    lambda x: "" if pd.isna(x) else format(x, ",.0f")
                )
        tsv = subset.to_csv(sep="\t", index=False)
        enc = urllib.parse.quote(tsv, safe="")
        components.html(
            f"""
            <div style="font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;">
              <button id="tab3CopyBtn" type="button"
                style="padding:6px 12px;border:1px solid #CBD5E1;border-radius:6px;
                       background:#fff;color:#334155;font-size:13px;font-weight:600;cursor:pointer;">
                📋 선택 행 복사 ({len(rows)}행)
              </button>
              <span id="tab3CopyMsg" style="margin-left:8px;font-size:12px;color:#64748B;"></span>
            </div>
            <script>
            (function() {{
              var btn = document.getElementById("tab3CopyBtn");
              var msg = document.getElementById("tab3CopyMsg");
              if (!btn) return;
              btn.addEventListener("click", async function() {{
                var text = decodeURIComponent("{enc}");
                try {{
                  if (navigator.clipboard && navigator.clipboard.writeText) {{
                    await navigator.clipboard.writeText(text);
                  }} else {{
                    var ta = document.createElement("textarea");
                    ta.value = text;
                    document.body.appendChild(ta);
                    ta.select();
                    document.execCommand("copy");
                    document.body.removeChild(ta);
                  }}
                  if (msg) msg.textContent = "✓ 복사됨 — 엑셀/메모장에 붙여넣기 하세요";
                  btn.textContent = "✓ 복사됨 ({len(rows)}행)";
                }} catch (e) {{
                  if (msg) msg.textContent = "복사 실패 — 아래 텍스트를 길게 눌러 복사하세요";
                }}
              }});
            }})();
            </script>
            """,
            height=46,
        )
    else:
        st.caption("행을 클릭해 선택한 뒤 「선택 행 복사」로 복사할 수 있습니다. (⌘/Ctrl 클릭으로 여러 행)")
def render_debt_interactive_table(disp_debt, highlight_debt, height=700, payment_terms_map=None):
    """채권관리 표 — 우측: 결제조건 + 연체개월수(정상/연체1~3개월/악성)."""
    terms_map = payment_terms_map or {}
    style_df = apply_debt_style_fast(
        disp_debt, highlight_debt=highlight_debt, payment_terms_map=terms_map
    )
    status_map = compute_debt_status_by_client(disp_debt, terms_map)
    numeric_cols = list(disp_debt.columns)
    clients = disp_debt.index.get_level_values("거래처")
    u_clients = clients.unique()
    # 업체별 교차색 (밝음 / 흐린 연한색) — 금액 그라디언트 없음
    color_map = _debt_client_stripe_map(u_clients)
    long_cnt = sum(1 for v in status_map.values() if v == "악성")
    # 거래처분석 탭과 동일: 13px / 보통 굵기 · 중간정렬 (연체 분홍만 강조)
    compact = is_touch_ui()
    if compact:
        headers = ["거래처", "구분"] + numeric_cols + ["결제", "연체"]
        left_w, right_w = [108, 40], [52, 64]
        hint = "셀 클릭 · 업체 교차색(밝음/연한) · 분홍=연체금액"
    else:
        headers = ["거래처", "구분"] + numeric_cols + ["결제조건", "연체개월수"]
        left_w, right_w = [160, 68], [110, 120]
        hint = "셀 클릭 · 업체별 교차색(밝음↔흐린 연한) · 분홍=연체금액"
    cell_font = _debt_num_cell_font(compact=compact)
    body_rows = []
    prev_client = None
    for r, (idx, row) in enumerate(disp_debt.iterrows()):
        client, gubun = idx[0], idx[1]
        sep = DEBT_CLIENT_SEP if (prev_client is not None and client != prev_client) else ""
        prev_client = client
        cells = [
            f'<td class="dash-cell-selectable dash-freeze-0" style="{_debt_label_cell_style(client, "", color_map, compact=compact)}{sep}" title="{html.escape(str(client))}">{html.escape(str(client))}</td>',
            f'<td class="dash-cell-selectable dash-freeze-1" style="{_debt_label_cell_style(client, gubun, color_map, compact=compact)}{sep}">{html.escape(str(gubun))}</td>',
        ]
        for col in numeric_cols:
            val = row[col]
            try:
                num = float(val) if pd.notna(val) else 0.0
            except (TypeError, ValueError):
                num = 0.0
            display = f"{num:,.0f}"
            # 동일 (거래처,구분) 중복 시 .at 불가 → 행번호(iat)로 접근
            extra_style = ""
            if col in style_df.columns and 0 <= r < len(style_df):
                try:
                    extra_style = str(style_df.iat[r, style_df.columns.get_loc(col)] or "")
                except Exception:
                    extra_style = ""
            cells.append(
                f'<td class="dash-cell-selectable" style="{cell_font}{extra_style}{sep}" '
                f'data-raw="{num}">{display}</td>'
            )
        # 결제조건·연체도 거래처 계열 색 (잔액 행에만 문구)
        if client == "📌 [전체 합계]":
            term_bg = "#E2E8F0"
            if gubun == "잔액":
                term = ""
                status = f"악성 {long_cnt}곳" if long_cnt else "—"
                if compact and long_cnt:
                    status = f"악성{long_cnt}"
            else:
                term, status = "", ""
        else:
            term_bg = color_map.get(client, DEBT_CLIENT_STRIPE_A)
            if gubun == "잔액":
                term = resolve_payment_term(client, terms_map)
                status = status_map.get(client, "정상")
            else:
                term, status = "", ""
        status_disp = status
        if compact and status.startswith("연체 ") and status.endswith("개월"):
            status_disp = status.replace("연체 ", "").replace("개월", "M")
        meta_style = f"{cell_font}background-color:{term_bg};white-space:normal;{sep}"
        term_show = term if gubun == "잔액" else ""
        term_fallback = "—" if (client != "📌 [전체 합계]" and gubun == "잔액" and not term) else ""
        cells.append(
            f'<td class="dash-freeze-r1" style="{meta_style}" title="{html.escape(term)}">'
            f"{html.escape(term_show or term_fallback)}</td>"
        )
        if status == "악성" or (isinstance(status, str) and status.startswith("악성")):
            st_color = "#BE123C"
        elif status == "정상":
            st_color = "#047857"
        elif "연체" in str(status) and "개월" in str(status):
            st_color = "#C2410C"
        else:
            st_color = "#31333F"
        # 연체/악성이면 연체개월수 열에 분홍 배경 우선
        status_bg = term_bg
        if gubun == "잔액" and client != "📌 [전체 합계]":
            if status == "악성" or (isinstance(status, str) and ("연체" in status or status.startswith("악성"))):
                status_bg = DEBT_PINK_SOFT
        status_style = (
            f"{cell_font}background-color:{status_bg};white-space:normal;"
            f"color:{st_color};{sep}"
        )
        if status_bg == DEBT_PINK_SOFT:
            status_style += "font-weight:600;"
        cells.append(
            f'<td class="dash-freeze-r0" style="{status_style}" '
            f'title="{html.escape(status)}">{html.escape(status_disp)}</td>'
        )
        body_rows.append(f"<tr>{''.join(cells)}</tr>")
    render_interactive_html_table(
        headers,
        "".join(body_rows),
        height=height + 40,
        show_sum_popup=True,
        toolbar_hint=hint,
        freeze_left_cols=2,
        freeze_left_widths=left_w,
        freeze_right_header=True,
        freeze_right_widths=right_w,
    )
def build_debt_client_balance_matrix(debt_df, month_cols):
    """거래처 × 월 잔액 피벗 (잔액>0 업체만)."""
    if debt_df is None or debt_df.empty or not month_cols:
        return pd.DataFrame()
    bal = debt_df[debt_df["구분"] == "잔액"].copy()
    if bal.empty:
        return pd.DataFrame()
    cols = [c for c in month_cols if c in bal.columns]
    if not cols:
        return pd.DataFrame()
    mat = bal.groupby("거래처", as_index=True)[cols].sum()
    mat = mat[(mat.fillna(0) > 0).any(axis=1)]
    return mat
def compute_debt_status_from_raw(debt_df, month_cols, payment_terms_map=None):
    """원본 채권 df → 거래처별 연체 라벨 (정상 포함)."""
    meta = compute_debt_od_meta_from_raw(debt_df, month_cols, payment_terms_map)
    return {c: v["label"] for c, v in meta.items()}
@st.cache_data(show_spinner=False, max_entries=32)
def compute_debt_od_meta_from_raw(debt_df, month_cols, payment_terms_map=None):
    """거래처 → {label, months, overdue_amt, pink_months, od_month_amts, cur_bal}."""
    terms_map = payment_terms_map or {}
    if debt_df is None or debt_df.empty or not month_cols:
        return {}
    cols = [c for c in month_cols if c in debt_df.columns]
    if not cols:
        return {}
    out = {}
    for client, g in debt_df.groupby("거래처"):
        sal = g[g["구분"] == "매출"]
        bal = g[g["구분"] == "잔액"]
        if sal.empty or bal.empty:
            out[client] = {
                "label": "정상",
                "months": 0,
                "overdue_amt": 0.0,
                "pink_months": [],
                "od_month_amts": {},
                "cur_bal": 0.0,
            }
            continue
        sales_vals = [float(sal[c].sum()) if c in sal.columns else 0.0 for c in cols]
        bal_vals = [float(bal[c].sum()) if c in bal.columns else 0.0 for c in cols]
        credit = payment_term_credit_months(resolve_payment_term(client, terms_map))
        _n, overdue, pink_cols, od_m = analyze_client_ar(
            sales_vals, bal_vals, credit, len(cols) - 1
        )
        pink_months = [cols[i] for i in sorted(pink_cols)]
        od_month_amts = {
            cols[i]: float(sales_vals[i]) for i in pink_cols if sales_vals[i] > 0
        }
        try:
            cur_bal = float(bal_vals[-1]) if pd.notna(bal_vals[-1]) else 0.0
        except (TypeError, ValueError, IndexError):
            cur_bal = 0.0
        out[client] = {
            "label": format_debt_status_label(overdue, od_m),
            "months": int(od_m) if overdue > 0 else 0,
            "overdue_amt": float(overdue),
            "pink_months": pink_months,
            "od_month_amts": od_month_amts,
            "cur_bal": max(0.0, cur_bal),
        }
    return out
def _debt_od_filter_categories(status_map):
    """데이터에 존재하는 연체 필터 버튼 목록 (정상 제외)."""
    labels = {v for v in status_map.values() if v and v != "정상"}
    ordered = []
    for n in range(1, 12):
        lab = f"연체 {n}개월"
        if lab in labels:
            ordered.append(lab)
    if "악성" in labels:
        ordered.append("악성")
    for lab in sorted(labels):
        if lab not in ordered:
            ordered.append(lab)
    return ordered
@st.fragment
def render_debt_month_rank_panel(
    debt_df, month_cols, payment_terms_map=None, height=480, status_month_cols=None
):
    """화면 절반: 연체업체만 · 연체개월수 다중필터 · 채권액 내림차순.
    fragment: 연체 토글은 전체 앱 rerun 없이 패널만 갱신(거래처 원복 로딩과 분리).
    """
    terms_map = payment_terms_map or {}
    mat = build_debt_client_balance_matrix(debt_df, month_cols)
    if mat.empty:
        st.info("표시할 잔액 채권 데이터가 없습니다.")
        return
    cols = list(mat.columns)
    sort_m = cols[-1]
    status_cols = status_month_cols or cols
    od_meta = compute_debt_od_meta_from_raw(debt_df, status_cols, terms_map)
    status_map = {c: v["label"] for c, v in od_meta.items()}
    # 정상채권 제외
    overdue_idx = [c for c in mat.index if status_map.get(c, "정상") != "정상"]
    mat = mat.loc[overdue_idx] if overdue_idx else mat.iloc[0:0]
    if mat.empty:
        st.info("연체 거래처가 없습니다. (정상채권은 이 표에서 제외됩니다)")
        return
    filter_cats = _debt_od_filter_categories(
        {c: status_map[c] for c in mat.index if c in status_map}
    )
    if not filter_cats:
        st.info("연체개월수 필터 대상이 없습니다.")
        return
    if "debt_od_filters" not in st.session_state:
        st.session_state["debt_od_filters"] = list(filter_cats)
    else:
        kept = [x for x in st.session_state["debt_od_filters"] if x in filter_cats]
        _next = kept if kept else list(filter_cats)
        # 값 변경 시에만 기록 — 거래처 원복 rerun마다 session 쓰기로 추가 로딩 방지
        if list(st.session_state.get("debt_od_filters") or []) != _next:
            st.session_state["debt_od_filters"] = _next
    st.markdown(
        "<div style='font-size:15px;font-weight:700;color:#1E293B;margin:18px 0 8px;'>"
        "📊 연체개월수 기준 채권 현황 <span style='font-size:12px;font-weight:500;color:#64748B;'>"
        "(거래처 선택 무시·담당자 필터 · 정상 제외 · 연체개월 다중선택)</span></div>",
        unsafe_allow_html=True,
    )
    # 연체개월수 / 악성 다중 토글 (아담한 버튼 — 이 컨테이너에만 compact CSS)
    with st.container(key="debt_compact_btns_od"):
        bm = st.columns(len(filter_cats), gap="small")
        for i, cat in enumerate(filter_cats):
            with bm[i]:
                on = cat in st.session_state["debt_od_filters"]
                if st.button(
                    cat,
                    key=f"debt_od_filt_{cat}",
                    type="primary" if on else "secondary",
                    width="stretch",
                ):
                    cur = list(st.session_state["debt_od_filters"])
                    if on:
                        if len(cur) > 1:
                            cur = [x for x in cur if x != cat]
                    else:
                        cur.append(cat)
                        cur = [x for x in filter_cats if x in cur]
                    st.session_state["debt_od_filters"] = cur
                    try:
                        st.rerun(scope="fragment")
                    except TypeError:
                        st.rerun()
    selected = st.session_state["debt_od_filters"]
    mat_f = mat.loc[[c for c in mat.index if status_map.get(c) in selected]]
    if mat_f.empty:
        st.info("선택한 연체개월수에 해당하는 업체가 없습니다. 버튼을 하나 이상 켜 주세요.")
        return
    # 연체 있는 월만 열로 표시 (거래처별 해당 없으면 — / 상단 월토글과 무관)
    display_months = [
        m
        for m in status_cols
        if any(m in (od_meta.get(c, {}).get("pink_months") or []) for c in mat_f.index)
    ]
    # 연체합계 기준 내림차순 (동률이면 당월 잔액)
    clients_sorted = sorted(
        list(mat_f.index),
        key=lambda c: (
            float(od_meta.get(c, {}).get("overdue_amt") or 0.0),
            float(od_meta.get(c, {}).get("cur_bal") or 0.0),
        ),
        reverse=True,
    )
    left, right = st.columns([1, 1], gap="medium")
    with left:
        compact = is_touch_ui()
        bal_hdr = f"{sort_m}잔액"
        if compact:
            headers = ["거래처"] + display_months + ["연체합계", bal_hdr, "결제", "연체"]
            left_w, right_w = [100], [48, 60]
        else:
            headers = ["거래처"] + display_months + ["연체합계", bal_hdr, "결제조건", "연체개월수"]
            left_w, right_w = [140], [110, 120]
        cell = _debt_num_cell_font(compact=compact)
        label = _debt_label_cell_style  # 거래처명 13px 유지
        stripe_map = _debt_client_stripe_map(clients_sorted)
        body = []
        for i, client in enumerate(clients_sorted):
            bg = stripe_map.get(client, DEBT_CLIENT_STRIPE_A)
            sep = DEBT_CLIENT_SEP if i > 0 else ""
            meta = od_meta.get(client, {})
            od_amts = meta.get("od_month_amts") or {}
            pink_set = set(meta.get("pink_months") or [])
            tds = [
                f'<td class="dash-freeze-0" style="{label(client, "", {client: bg}, compact=compact)}{sep}'
                f'overflow:hidden;text-overflow:ellipsis;" '
                f'title="{html.escape(str(client))}">{html.escape(str(client))}</td>'
            ]
            for m in display_months:
                if m in pink_set and float(od_amts.get(m, 0) or 0) > 0:
                    v = float(od_amts[m])
                    # 연체월 금액: 분홍 배경 우선
                    tds.append(
                        f'<td class="dash-cell-selectable" style="{cell}'
                        f'background-color:{DEBT_PINK_SOFT};color:#9F1239;{sep}" '
                        f'data-raw="{v}">{v:,.0f}</td>'
                    )
                else:
                    tds.append(
                        f'<td class="dash-cell-selectable" style="{cell}'
                        f'background-color:{bg};color:#94A3B8;{sep}" '
                        f'data-raw="">—</td>'
                    )
            od_total = float(meta.get("overdue_amt") or 0.0)
            cur_bal = float(meta.get("cur_bal") or 0.0)
            # 연체합계도 분홍 우선
            tds.append(
                f'<td class="dash-cell-selectable" style="{cell}'
                f'background-color:{DEBT_PINK_SOFT};color:#9F1239;font-weight:600;{sep}" '
                f'data-raw="{od_total}">{od_total:,.0f}</td>'
            )
            tds.append(
                f'<td class="dash-cell-selectable" style="{cell}'
                f'background-color:{bg};color:#31333F;{sep}" '
                f'data-raw="{cur_bal}">{cur_bal:,.0f}</td>'
            )
            term = resolve_payment_term(client, terms_map) or "—"
            status = status_map.get(client, "악성")
            status_disp = status
            if compact and status.startswith("연체 ") and status.endswith("개월"):
                status_disp = status.replace("연체 ", "").replace("개월", "M")
            if status == "악성":
                sc = "#BE123C"
            elif "연체" in str(status) and "개월" in str(status):
                sc = "#C2410C"
            else:
                sc = "#31333F"
            tds.append(
                f'<td class="dash-freeze-r1" style="{cell}background-color:{bg};white-space:normal;{sep}" '
                f'title="{html.escape(term)}">{html.escape(term)}</td>'
            )
            # 연체개월수: 분홍 배경 최우선
            tds.append(
                f'<td class="dash-freeze-r0" style="{cell}'
                f'background-color:{DEBT_PINK_SOFT};color:{sc};font-weight:600;{sep}" '
                f'title="{html.escape(status)}">{html.escape(status_disp)}</td>'
            )
            body.append(f"<tr>{''.join(tds)}</tr>")
        sel_txt = ", ".join(selected)
        od_m_txt = ", ".join(display_months) if display_months else "없음"
        render_interactive_html_table(
            headers,
            "".join(body),
            height=height,
            show_sum_popup=True,
            toolbar_hint=f"필터: {sel_txt} · 분홍=연체개월/연체월/연체합계 · 연체합계↓ · 정상 제외",
            freeze_left_cols=1,
            freeze_left_widths=left_w,
            freeze_right_header=True,
            freeze_right_widths=right_w,
        )
    with right:
        top_series = pd.Series(
            {
                c: float(od_meta.get(c, {}).get("overdue_amt") or 0.0)
                for c in clients_sorted
            }
        )
        top_n = top_series[top_series > 0].head(15)
        if top_n.empty:
            st.info("선택한 연체 구간에 연체금액이 있는 거래처가 없습니다.")
        else:
            fig = go.Figure(
                go.Bar(
                    x=top_n.values,
                    y=[str(i) for i in top_n.index],
                    orientation="h",
                    marker_color="#FCA5A5",
                    text=[f"{v:,.0f}" for v in top_n.values],
                    textposition="outside",
                )
            )
            fig.update_layout(
                title=dict(
                    text=f"연체금액 Top {len(top_n)}",
                    font=dict(size=14, color="#334155"),
                ),
                yaxis=dict(autorange="reversed", tickfont=dict(size=11)),
                xaxis=dict(title="원", tickfont=dict(size=11)),
                margin=dict(l=10, r=40, t=40, b=30),
                height=height,
                plot_bgcolor="#FFFFFF",
                paper_bgcolor="#FFFFFF",
                showlegend=False,
            )
            chart_key = "debt_od_" + "_".join(selected)[:40]
            render_plotly_chart(fig, use_container_width=True, key=chart_key)
        # 선택 구간별 업체 수·연체합계
        rows_sum = []
        for cat in filter_cats:
            clients_c = [c for c in mat.index if status_map.get(c) == cat]
            if not clients_c:
                continue
            amt = float(sum(od_meta.get(c, {}).get("overdue_amt") or 0.0 for c in clients_c))
            on = "ON" if cat in selected else "OFF"
            rows_sum.append({"구분": cat, "업체수": len(clients_c), "연체합계": amt, "선택": on})
        if rows_sum:
            st.markdown(
                "<div style='font-size:12px;font-weight:600;color:#64748B;margin:8px 0 4px;'>"
                "연체개월수별 요약</div>",
                unsafe_allow_html=True,
            )
            sum_df = pd.DataFrame(rows_sum)
            st.dataframe(
                sum_df.style.format({"연체합계": "{:,.0f}"}),
                use_container_width=True,
                hide_index=True,
                height=min(280, 48 + 32 * len(sum_df)),
            )
@st.cache_data
def cached_staff_pivot(df_base, desired_order):
    if df_base.empty:
        return pd.DataFrame()
    staff_raw = (df_base.pivot_table(index="담당자", columns="연도월_정렬", values="매출액", aggfunc="sum").fillna(0) / 10000)
    staff_cols = [c for c in desired_order if c in staff_raw.columns]
    
    df_p = staff_raw.reindex(columns=staff_cols, fill_value=0)
    
    row_totals = df_p.sum(axis=1)
    # 합계 0인 담당자(특히 미지정 잔상)는 표에서 제거
    df_p = df_p.loc[row_totals > 1e-9].copy()
    if df_p.empty:
        return pd.DataFrame()
    row_totals = df_p.sum(axis=1)
    total_all = row_totals.sum()
    
    if total_all > 0:
        prop = row_totals / total_all * 100
    else:
        prop = 0.0

    # 당해년도 매출만으로 비중 계산 (데이터 내 최신 연도)
    current_year = str(df_base["연도"].astype(str).max()) if "연도" in df_base.columns else ""
    yy = current_year[-2:] if len(current_year) >= 2 else current_year
    year_cols = [c for c in df_p.columns if str(c).startswith(f"{yy}년 ")]
    if year_cols:
        year_totals = df_p[year_cols].sum(axis=1)
        year_all = float(year_totals.sum())
        year_prop = (year_totals / year_all * 100) if year_all > 0 else 0.0
    else:
        year_prop = 0.0
        
    df_p.insert(0, "총 매출 합계 (만원)", row_totals)
    df_p.insert(0, "당해매출비중", year_prop)
    df_p.insert(0, "전체매출비중", prop)
    
    df_p = df_p.sort_values(by="총 매출 합계 (만원)", ascending=False)
    return df_p
def _ranking_pivot_compute(df_base, current_year, sel_staff, all_months):
    df_ranking = df_base[(df_base["담당자"] == sel_staff) & (df_base["연도"] == current_year)]
    if df_ranking.empty:
        return pd.DataFrame()
    
    ranking_pivot = (df_ranking.pivot_table(index="거래처", columns="월", values="매출액", aggfunc="sum").fillna(0) / 10000)
    ranking_pivot = ranking_pivot.reindex(columns=all_months, fill_value=0)
    ranking_pivot["당해 누적 (만원)"] = ranking_pivot.sum(axis=1)
    ranking_pivot = ranking_pivot.sort_values(by="당해 누적 (만원)", ascending=False)
    return ranking_pivot


@st.cache_data
def cached_ranking_pivot(df_base, current_year, sel_staff, all_months):
    return _ranking_pivot_compute(df_base, current_year, sel_staff, all_months)
# ----------------------------------------------------
# 탭 전체 적용 업데이트 뱃지 렌더링 유틸
# ----------------------------------------------------
def render_update_badge(date_str):
    return f"<div style='text-align: right; margin-top: 0;'><span style='background-color: #FFFFFF; color: #475569; padding: 6px 12px; border-radius: 8px; font-size: 13px; font-weight: 600; border: 1px solid #CBD5E1; box-shadow: 0 1px 2px rgba(0,0,0,0.05);'>⏱️ 데이터 업데이트: {date_str}</span></div>"
def inject_sticky_tabs_script():
    """필터+탭 상단 fixed.
    - 맥: 현재 안정 코드 100% 무손실 유지 (양식 깨짐 절대 없음)
    - iPad: 필터/검색창 터치 시 키보드를 강제로 내리거나 입력을 방해하던 스크롤 고정 족쇄 제거 패치
    - 로컬·Cloud·iPad 공통: 프록시 탭바 없이 Streamlit 네이티브 탭만 유지
    """
    _cloud_sticky_js = "true" if _is_streamlit_cloud() else "false"
    _sticky_py_ver = 108
    components.html(
        """
        <script>
        (function() {
            var parentDoc = window.parent.document;
            var parentWin = window.parent;
            var cloudMode = __CLOUD_STICKY_MODE__;
            function isLocalDesktopHost() {
                var hosts = [];
                try { hosts.push(String((parentWin.location && parentWin.location.hostname) || "")); } catch (eL1) {}
                try { hosts.push(String((parentDoc.location && parentDoc.location.hostname) || "")); } catch (eL2) {}
                var i, h;
                for (i = 0; i < hosts.length; i++) {
                    h = String(hosts[i] || "").toLowerCase();
                    if (h === "localhost" || h === "127.0.0.1" || h === "[::1]" || h === "::1") return true;
                }
                return false;
            }
            function detectCloudHost() {
                /* 로컬 Desktop(localhost)은 절대 Cloud로 보지 않음.
                   components.html iframe 의 streamlitusercontent 주소는 로컬에도 있어서 쓰면 안 됨. */
                if (isLocalDesktopHost()) return false;
                var names = [];
                try { names.push(String((parentWin.location && parentWin.location.hostname) || "")); } catch (e1) {}
                try { names.push(String((parentDoc.location && parentDoc.location.hostname) || "")); } catch (e2) {}
                try { names.push(String((parentWin.location && parentWin.location.href) || "")); } catch (e4) {}
                var i, s;
                for (i = 0; i < names.length; i++) {
                    s = String(names[i] || "").toLowerCase();
                    if (s.indexOf("localhost") !== -1 || s.indexOf("127.0.0.1") !== -1) return false;
                    if (s.indexOf("streamlit.app") !== -1) return true;
                }
                return false;
            }
            try {
                if (isLocalDesktopHost()) cloudMode = false;
                else if (!cloudMode && detectCloudHost()) cloudMode = true;
            } catch (eHn) {}
            var PY_STICKY_VER = __PY_STICKY_INJECT_VER__;
            var SPACER_ID = 'dashboard-sticky-spacer';
            var SHIELD_ID = 'dashboard-top-shield';
            var STICKY_SCRIPT_VER_MAC = 52; /* v52: 스페이서 하한=고정바 실측, 본문 가림 보정 */
            var STICKY_SCRIPT_VER_IPAD = 73; /* v73: 스페이서 하한=고정바 실측, 본문 가림 보정 */
            /* 배포 후에도 옛 parentWin 핸들러가 남지 않도록 Python inject ver로 Ready 무효화 */
            if (parentWin.__dashboardStickyPyVer !== PY_STICKY_VER) {
                parentWin.__dashboardStickyMacReady = 0;
                parentWin.__dashboardStickyTouchReady = 0;
                parentWin.__dashboardTabsUnifiedOk = false;
                parentWin.__dashboardContentSnapOk = false;
                try {
                    if (parentWin.__dashboardSidebarAriaObs) {
                        parentWin.__dashboardSidebarAriaObs.disconnect();
                        parentWin.__dashboardSidebarAriaObs = null;
                    }
                } catch (eObsClr) {}
                try {
                    if (parentWin.__dashboardCollapseWatch) {
                        clearInterval(parentWin.__dashboardCollapseWatch);
                        parentWin.__dashboardCollapseWatch = null;
                    }
                } catch (eCwClr) {}
                try { parentDoc.documentElement.classList.remove('dashboard-sidebar-collapsed'); } catch (eClR) {}
                parentWin.__dashboardStickyPyVer = PY_STICKY_VER;
            }
            try { parentDoc.documentElement.classList.add('dashboard-tabs-unified'); } catch (eUni0) {}
            try {
                if (cloudMode) parentDoc.documentElement.classList.add('dashboard-cloud-clipfix');
                else {
                    parentDoc.documentElement.classList.remove('dashboard-cloud-clipfix');
                    var _oldCloudCss = parentDoc.getElementById('dashboard-cloud-clipfix-js');
                    if (_oldCloudCss) _oldCloudCss.remove();
                }
            } catch (eCloudClip) {}
            try { if (cloudMode) injectCloudClipCss(); } catch (eCloudCss) {}
            function bindDashboardFilterTextInputs() {
                /* 필터 select UX → _dash_inject_filter_select_script (fragment rerun마다) */
            }
            parentWin.__dashboardBindFilterSelects = bindDashboardFilterTextInputs;
            var syncTimer = null;
            var lastH = 0;
            var stickyBootTs = Date.now();
            var STICKY_BOOT_MS = 4500;
            var spacerFrozenH = 0;
            var spacerFreezeUntil = 0;
            var lastViewportW = 0;
            var lastGeoKey = '';
            /* 고정바 하단과 본문 사이 목표 간격 (~4mm) */
            var CONTENT_GAP_PX = 15; /* ~4mm. 로컬 수치 유지. Cloud도 같은 간격 */
            function maxSpacerPx() {
                try { if (isTouchPadEarly()) return 280; } catch (eMaxSp) {}
                return 220;
            }
            function clampSpacerH(h) {
                var n = Math.round(h || 0);
                if (n < 0) n = 0;
                var mx = maxSpacerPx();
                if (n > mx) n = mx;
                return n;
            }
            function computeBarHeight(filterH, filterBox) {
                var h = Math.max(48, Math.round(filterH || 0));
                if (!cloudMode) return clampSpacerH(h);
                /* iPad Cloud: 맥북 Cloud 공식(bar.bottom-main.top)은 Safari에서
                   스페이서가 과대해짐. 필터 높이만 쓰고 closeIpadBarGap이 4mm로 맞춤. */
                try { if (isTouchPadEarly()) return clampSpacerH(h); } catch (eIpadH) {}
                /* Cloud: 스페이서는 고정바 하단까지. 4mm는 탭패널 padding. 로컬은 위 return. */
                try {
                    var box = filterBox || parentDoc.querySelector('.dashboard-filter-sticky');
                    if (box && isElementFixed(box)) {
                        var bottom = box.getBoundingClientRect().bottom;
                        var mainEl = parentDoc.querySelector('section.main');
                        var mainTop = mainEl ? mainEl.getBoundingClientRect().top : 0;
                        var need = Math.round(bottom - mainTop);
                        /* 420은 간헐적 빈 화면(과대 스페이서) 원인이라 상한을 낮춤 */
                        if (need > 48 && need < maxSpacerPx()) h = Math.max(h, need);
                    } else {
                        h += Math.max(0, getTopOffsetMac());
                    }
                } catch (eNeed) {
                    try { h += Math.max(0, getTopOffsetMac()); } catch (e2) {}
                }
                return clampSpacerH(h);
            }
            function collapseAround(el, depth) {
                if (!el) return;
                var p = el;
                var n = depth || 4;
                var i;
                for (i = 0; i < n && p && p !== parentDoc.body; i++) {
                    try {
                        p.style.setProperty('margin-top', '0', 'important');
                        p.style.setProperty('margin-bottom', '0', 'important');
                        p.style.setProperty('padding-top', '0', 'important');
                        p.style.setProperty('padding-bottom', '0', 'important');
                        p.style.setProperty('gap', '0', 'important');
                        p.style.setProperty('min-height', '0', 'important');
                        p.style.setProperty('border-top-width', '0', 'important');
                        p.style.setProperty('border-bottom-width', '0', 'important');
                    } catch (eCol) {}
                    p = p.parentElement;
                }
            }
            function setSpacerHeightPx(spacer, barH) {
                if (!spacer) return;
                barH = clampSpacerH(barH);
                var mx = maxSpacerPx();
                try {
                    spacer.style.setProperty('display', 'block', 'important');
                    spacer.style.setProperty('height', barH + 'px', 'important');
                    spacer.style.setProperty('min-height', '0', 'important');
                    spacer.style.setProperty('max-height', mx + 'px', 'important');
                    spacer.style.setProperty('margin', '0', 'important');
                    spacer.style.setProperty('padding', '0', 'important');
                    spacer.style.setProperty('border', '0', 'important');
                    spacer.style.setProperty('line-height', '0', 'important');
                } catch (eSp) {
                    spacer.style.height = barH + 'px';
                    spacer.style.minHeight = '0';
                    spacer.style.maxHeight = mx + 'px';
                    spacer.style.display = 'block';
                }
                collapseAround(spacer, 5);
                try {
                    parentDoc.documentElement.style.setProperty(
                        '--dashboard-fixed-bar-height', barH + 'px'
                    );
                } catch (eCss) {}
            }
            function healBlankTopGap(filterBox) {
                /* 고정바↔본문 간격 보정.
                   - 스페이서가 비정상적으로 커져 상단이 텅 비면 줄인다.
                   - 다만 스페이서는 고정바 실측 높이 미만으로 줄이지 않는다
                     (줄이면 고정바가 제목·본문을 가림).
                   - 본문이 고정바 아래로 들어가면 스페이서를 키우고
                     host 음수 margin(당김)을 푼다. */
                try {
                    var scrollY = parentWin.scrollY || parentDoc.documentElement.scrollTop || 0;
                    if (scrollY > 24) return;
                    var spacer = parentDoc.getElementById(SPACER_ID);
                    var box = filterBox || findFilterBox();
                    var mx = maxSpacerPx();
                    if (spacer) {
                        var spH0 = Math.round(spacer.getBoundingClientRect().height) || lastH || 0;
                        if (spH0 > mx) {
                            setSpacerHeightPx(spacer, mx);
                            lastH = mx;
                            spacerFrozenH = mx;
                        }
                    }
                    if (!box || !isElementFixed(box)) return;
                    var br = box.getBoundingClientRect();
                    if (br.width < 200 || br.height < 20) {
                        try {
                            var rect = getMainRect();
                            if (rect && rect.width > 200) {
                                box.style.setProperty('left', Math.round(rect.left) + 'px', 'important');
                                box.style.setProperty('width', Math.round(rect.width) + 'px', 'important');
                                box.style.setProperty('max-width', Math.round(rect.width) + 'px', 'important');
                            }
                            box.style.setProperty('opacity', '1', 'important');
                            box.style.setProperty('visibility', 'visible', 'important');
                            box.style.setProperty('display', 'block', 'important');
                            box.style.setProperty('z-index', cloudMode ? '100' : '990', 'important');
                            br = box.getBoundingClientRect();
                        } catch (eVis) {}
                    }
                    if (br.height < 20 || br.width < 120) return;
                    var barMinH = Math.max(48, Math.round(br.height) || 0);
                    var host = findMainTabsHost();
                    if (!host) return;
                    var panel = host.querySelector('[role="tabpanel"]:not([hidden])');
                    if (!panel) return;
                    var target = panel;
                    try {
                        var el = firstCloudContentEl(panel);
                        if (el) target = el;
                    } catch (eT) {}
                    var gap = Math.round(target.getBoundingClientRect().top - br.bottom);
                    /* 가림: 예전에 당긴 음수 margin이 남아 있으면 먼저 해제 */
                    if (gap < CONTENT_GAP_PX - 2) {
                        try {
                            var curM = parseFloat(host.style.marginTop) || 0;
                            if (curM < -1) {
                                host.style.setProperty('margin-top', '0', 'important');
                                parentWin.__dashboardContentSnapOk = false;
                                gap = Math.round(target.getBoundingClientRect().top - br.bottom);
                            }
                        } catch (eMclr) {}
                    }
                    if (spacer && (gap > CONTENT_GAP_PX + 24 || gap < CONTENT_GAP_PX - 2)) {
                        var curH = Math.round(spacer.getBoundingClientRect().height) || lastH || 0;
                        var nextH = clampSpacerH(curH - (gap - CONTENT_GAP_PX));
                        /* 축소 시에도 고정바 실측 높이 미만으로 내려가지 않음 */
                        if (nextH < barMinH) nextH = clampSpacerH(barMinH);
                        if (nextH < 48) nextH = 48;
                        if (Math.abs(nextH - curH) >= 2) {
                            setSpacerHeightPx(spacer, nextH);
                            lastH = nextH;
                            spacerFrozenH = nextH;
                        }
                    }
                    try {
                        if (cloudMode) {
                            try { if (isTouchPadEarly()) closeIpadBarGap(box); }
                            catch (eIp) { pushCloudContentBelowBar(box); }
                        } else {
                            snapContentToBar(box);
                        }
                    } catch (eSnapH) {}
                } catch (eHeal) {}
            }
            function tightenContentGap(filterBox) {
                /* 스페이서는 고정바 실측 높이만. 클릭 후 scrollIntoView로
                   탭패널 top이 바뀌면 gap이 음수/과대해져 여백이 폭증하므로
                   viewport gap으로 스페이서를 키우지 않는다. */
                if (!filterBox || !isElementFixed(filterBox)) return lastH;
                var filterH = Math.round(filterBox.getBoundingClientRect().height) || 0;
                var barH = computeBarHeight(filterH, filterBox);
                if (barH < 48) return lastH;
                if (lastH > 0 && Math.abs(barH - lastH) <= 12) {
                    try { snapContentToBar(filterBox); } catch (eSn0) {}
                    return lastH;
                }
                var spacer = parentDoc.getElementById(SPACER_ID);
                if (spacer) {
                    setSpacerHeightPx(spacer, barH);
                    lastH = barH;
                    spacerFrozenH = barH;
                }
                try { snapContentToBar(filterBox); } catch (eSn1) {}
                return lastH;
            }
            function injectCloudClipCss() {
                if (!cloudMode) return;
                var id = 'dashboard-cloud-clipfix-js';
                var s = parentDoc.getElementById(id);
                if (!s) {
                    s = parentDoc.createElement('style');
                    s.id = id;
                    (parentDoc.head || parentDoc.documentElement).appendChild(s);
                }
                s.textContent = (
                    'html.dashboard-cloud-clipfix .dashboard-filter-sticky '
                    + '[role="tablist"].dashboard-tabs-in-filter{transform:none!important;}'
                    + 'html.dashboard-cloud-clipfix .dashboard-tabs-host-compact,'
                    + 'html.dashboard-cloud-clipfix [data-testid="stTabs"]{'
                    + 'padding-top:0!important;margin-top:0!important;}'
                    + 'html.dashboard-cloud-clipfix [data-testid="stTabs"] '
                    + '[role="tabpanel"]:not([hidden]){padding-top:15px!important;}'
                    + '#dashboard-cloud-content-pad{display:block!important;width:100%!important;'
                    + 'margin:0!important;padding:0!important;border:0!important;'
                    + 'line-height:0!important;pointer-events:none!important;}'
                    + 'html.dashboard-cloud-clipfix [data-testid="stSidebar"],'
                    + 'html.dashboard-cloud-clipfix section[data-testid="stSidebar"]{'
                    + 'z-index:100000!important;isolation:isolate!important;}'
                    + 'html.dashboard-cloud-clipfix [data-testid="stSidebarCollapsedControl"],'
                    + 'html.dashboard-cloud-clipfix [data-testid="collapsedControl"]{'
                    + 'z-index:100001!important;}'
                    + 'html.dashboard-cloud-clipfix .dashboard-filter-sticky,'
                    + 'html.dashboard-cloud-clipfix [data-testid="stVerticalBlockBorderWrapper"]:has(#sticky-marker){'
                    + 'z-index:100!important;}'
                    + 'html.dashboard-cloud-clipfix.dashboard-touch-mode #dashboard-cloud-content-pad{'
                    + 'height:0!important;min-height:0!important;max-height:0!important;}'
                );
            }
            function firstCloudContentEl(panel) {
                var sels = [
                    '.st-key-tab2_action_btns',
                    '.dashboard-tab-panel-head',
                    '[data-testid="stMetric"]',
                    '[data-testid="stButton"]',
                    '.sub-header'
                ];
                var i, el;
                for (i = 0; i < sels.length; i++) {
                    el = panel.querySelector(sels[i]);
                    if (el && el.offsetHeight > 4) return el;
                }
                var kids = panel.querySelectorAll('[data-testid="stElementContainer"]');
                for (i = 0; i < kids.length; i++) {
                    el = kids[i];
                    if (!el || el.id === 'dashboard-cloud-content-pad') continue;
                    if (el.querySelector && el.querySelector('#dashboard-cloud-content-pad')) continue;
                    if (el.classList && el.classList.contains('dashboard-cloud-tab2-head-gap')) continue;
                    if ((el.getBoundingClientRect().height || 0) > 12) return el;
                }
                return panel;
            }
            function ensureCloudContentPad(panel) {
                var id = 'dashboard-cloud-content-pad';
                var pad = parentDoc.getElementById(id);
                if (!pad) {
                    pad = parentDoc.createElement('div');
                    pad.id = id;
                    pad.setAttribute('aria-hidden', 'true');
                }
                if (pad.parentElement !== panel) {
                    if (panel.firstChild) panel.insertBefore(pad, panel.firstChild);
                    else panel.appendChild(pad);
                }
                return pad;
            }
            function pushCloudContentBelowBar(filterBox) {
                /* Cloud만: 고정바 아래 4mm. 겹치면 pad를 키우고, 너무 떨어지면 줄인다. */
                if (!cloudMode || !filterBox || !isElementFixed(filterBox)) return;
                var host = findMainTabsHost();
                if (!host) return;
                var panel = host.querySelector('[role="tabpanel"]:not([hidden])');
                if (!panel) return;
                try { host.style.setProperty('margin-top', '0', 'important'); } catch (eM) {}
                var pad = ensureCloudContentPad(panel);
                var target = firstCloudContentEl(panel);
                if (!target || target === pad) target = panel;
                var gap = Math.round(
                    target.getBoundingClientRect().top - filterBox.getBoundingClientRect().bottom
                );
                var extra = gap - CONTENT_GAP_PX;
                var curH = Math.round(pad.getBoundingClientRect().height) || 0;
                if (Math.abs(extra) <= 3) return;
                var nextH = curH - extra;
                if (nextH < 0) nextH = 0;
                if (nextH > 80) nextH = 80;
                if (Math.abs(nextH - curH) < 2) return;
                pad.style.setProperty('height', nextH + 'px', 'important');
                pad.style.setProperty('min-height', nextH + 'px', 'important');
            }
            function getIpadScrollY() {
                var y = 0;
                try {
                    var app = parentDoc.querySelector('[data-testid="stAppViewContainer"]');
                    if (app) y = Math.max(y, app.scrollTop || 0);
                } catch (eApp) {}
                try { y = Math.max(y, parentWin.scrollY || 0); } catch (eW) {}
                try { y = Math.max(y, parentDoc.documentElement.scrollTop || 0); } catch (eH) {}
                try { y = Math.max(y, parentDoc.body.scrollTop || 0); } catch (eB) {}
                return y;
            }
            function closeIpadBarGap(filterBox) {
                /* iPad만: 맨 위에서만 스페이서로 4mm 맞춤. 스크롤 중 높이 변경은 튕김. */
                if (!filterBox || !isElementFixed(filterBox)) return;
                try { if (!isTouchPadEarly()) return; } catch (eNoPad) { return; }
                try { if (parentWin.__dashboardIpadFreezeLayout) return; } catch (eFz) {}
                try { if (isIpadFilterLocked()) return; } catch (eLk) {}
                try { if (getIpadScrollY() > 12) return; } catch (eY) { return; }
                var spacer = parentDoc.getElementById(SPACER_ID);
                if (!spacer) return;
                var host = findMainTabsHost();
                if (!host) return;
                var panel = host.querySelector('[role="tabpanel"]:not([hidden])');
                if (!panel) return;
                var target = panel;
                try {
                    var el = firstCloudContentEl(panel);
                    if (el) target = el;
                } catch (eT) {}
                var barRect = filterBox.getBoundingClientRect();
                var barMinH = Math.max(48, Math.round(barRect.height) || 0);
                var gap = Math.round(target.getBoundingClientRect().top - barRect.bottom);
                var extra = gap - CONTENT_GAP_PX;
                if (Math.abs(extra) <= 3) return;
                var curH = Math.round(spacer.getBoundingClientRect().height) || lastH || 0;
                var nextH = curH - extra;
                if (nextH < barMinH) nextH = barMinH;
                if (nextH < 48) nextH = 48;
                if (nextH > maxSpacerPx()) nextH = maxSpacerPx();
                if (Math.abs(nextH - curH) < 2) return;
                setSpacerHeightPx(spacer, nextH);
                lastH = nextH;
                spacerFrozenH = nextH;
            }
            function snapContentToBar(filterBox) {
                /* 맥북 Cloud: 로컬처럼 위로 당기지 않음. pushCloudContentBelowBar가 내린다.
                   iPad: Safari 과대여백은 스페이서로 닫음. 맥 분기는 그대로. */
                var ipadNow = false;
                try { ipadNow = isTouchPadEarly(); } catch (eIpadC) { ipadNow = false; }
                if (ipadNow) {
                    try { closeIpadBarGap(filterBox); } catch (eClose) {}
                    return;
                }
                if (cloudMode) {
                    try { pushCloudContentBelowBar(filterBox); } catch (ePush) {}
                    return;
                }
                /* 스크롤이 맨 위일 때만 본문을 바 아래 4mm로 당긴다.
                   클릭 후 scrollIntoView로 생긴 가짜 큰 간격은 무시(여백 폭증 방지). */
                if (!filterBox || !isElementFixed(filterBox)) return;
                var scrollY = parentWin.scrollY || parentDoc.documentElement.scrollTop || 0;
                if (scrollY > 12) return;
                var host = findMainTabsHost();
                if (!host) return;
                var panel = host.querySelector('[role="tabpanel"]:not([hidden])');
                if (!panel) return;
                var barRect = filterBox.getBoundingClientRect();
                var gap = Math.round(panel.getBoundingClientRect().top - barRect.bottom);
                var extra = gap - CONTENT_GAP_PX;
                var cur = parseFloat(host.style.marginTop) || 0;
                /* 본문이 고정바에 가리면: 당김 해제 + 스페이서를 고정바 높이 이상으로 */
                if (extra < -4) {
                    if (cur < -1) {
                        host.style.setProperty('margin-top', '0', 'important');
                        cur = 0;
                    }
                    var spacerOv = parentDoc.getElementById(SPACER_ID);
                    if (spacerOv) {
                        var barMinH = Math.max(48, Math.round(barRect.height) || 0);
                        var curH = Math.round(spacerOv.getBoundingClientRect().height) || lastH || 0;
                        var nextH = clampSpacerH(Math.max(barMinH, curH - extra));
                        if (Math.abs(nextH - curH) >= 2) {
                            setSpacerHeightPx(spacerOv, nextH);
                            lastH = nextH;
                            spacerFrozenH = nextH;
                        }
                    }
                    parentWin.__dashboardContentSnapOk = false;
                    return;
                }
                if (Math.abs(extra) <= 4) {
                    parentWin.__dashboardContentSnapOk = true;
                    return;
                }
                /* 이미 당긴 뒤 갑자기 큰 간격 = 클릭/scrollIntoView → 더 안 당김 */
                if (extra > 8 && cur < -4) {
                    parentWin.__dashboardContentSnapOk = true;
                    return;
                }
                if (parentWin.__dashboardContentSnapOk && extra > 8) return;
                if (extra > 360 || extra < -80) return;
                var next = cur - extra;
                if (next > 0) next = 0;
                if (next < -360) next = -360;
                host.style.setProperty('margin-top', next + 'px', 'important');
            }
            function applySpacerForBar(filterBox, filterH, force) {
                if (!filterBox) return lastH;
                var barH = computeBarHeight(filterH, filterBox);
                var now = Date.now();
                var vw = parentWin.innerWidth || 0;
                var vwChanged = !!(lastViewportW && Math.abs(vw - lastViewportW) > 8);
                if (vw) lastViewportW = vw;
                var bootActive = now < (stickyBootTs + STICKY_BOOT_MS)
                    || now < (spacerFreezeUntil || 0);
                if (!force && bootActive && spacerFrozenH > 0 && !vwChanged) {
                    /* 부팅 중 작은 높이 흔들림은 무시, 탭 장착으로 확 커질 때만 갱신 */
                    if (Math.abs(barH - spacerFrozenH) < 18) barH = spacerFrozenH;
                    else spacerFrozenH = barH;
                } else if (filterH >= 70) {
                    spacerFrozenH = barH;
                    if (!spacerFreezeUntil) spacerFreezeUntil = now + 3500;
                }
                if (vwChanged) spacerFrozenH = barH;
                var hyst = bootActive ? 6 : 3;
                if (!force && lastH > 0 && Math.abs(barH - lastH) <= hyst) {
                    try { tightenContentGap(filterBox); } catch (eTg0) {}
                    return lastH;
                }
                var spacer = ensureSpacer(filterBox);
                setSpacerHeightPx(spacer, barH);
                lastH = barH;
                try { tightenContentGap(filterBox); } catch (eTg1) {}
                try { healBlankTopGap(filterBox); } catch (eHeal0) {}
                return lastH;
            }
            function isTouchPadEarly() {
                function iosUa(nav) {
                    if (!nav) return false;
                    var ua = String(nav.userAgent || '');
                    return /iPad|iPhone|iPod/.test(ua);
                }
                function fromNav(nav) {
                    if (!nav) return false;
                    if (iosUa(nav)) return true;
                    var pts = nav.maxTouchPoints || 0;
                    if (nav.platform === 'MacIntel' && pts > 1) return true;
                    return false;
                }
                /* 로컬 Desktop(localhost): Mac 트랙패드/터치스크린을 iPad로 오인하면
                   Mac 전용 접힘·고정바 보정이 전부 스킵된다. 실제 iOS UA만 touch. */
                try {
                    if (isLocalDesktopHost()) {
                        try { if (iosUa(navigator)) return true; } catch (eL0) {}
                        try { if (iosUa(parentWin.navigator)) return true; } catch (eL1) {}
                        return false;
                    }
                } catch (eLocTp) {}
                try { if (fromNav(navigator)) return true; } catch (e0) {}
                try { if (fromNav(parentWin.navigator)) return true; } catch (e1) {}
                try {
                    if (parentDoc.documentElement
                        && parentDoc.documentElement.classList.contains('dashboard-touch-mode')) return true;
                } catch (e2) {}
                try {
                    if (parentWin.matchMedia
                        && parentWin.matchMedia('(hover: none) and (pointer: coarse)').matches) return true;
                } catch (e3) {}
                return false;
            }
            function injectIpadChromeCss() {
                /* parent head에 직접 주입 — st.markdown CSS가 iframe에 갇혀도
                   좌 >> · 우 Share 줄이 흰 가림막/고정바 아래로 깔리지 않게. */
                var id = 'dashboard-ipad-chrome-css';
                var s = parentDoc.getElementById(id);
                if (!s) {
                    s = parentDoc.createElement('style');
                    s.id = id;
                    (parentDoc.head || parentDoc.documentElement).appendChild(s);
                }
                s.textContent = (
                    'html.dashboard-touch-mode #dashboard-top-shield{'
                    + 'display:none!important;height:0!important;z-index:1!important;pointer-events:none!important;}'
                    + 'html.dashboard-touch-mode [data-testid="stHeader"]{'
                    + 'position:fixed!important;top:0!important;left:0!important;right:0!important;'
                    + 'height:auto!important;min-height:2.5rem!important;overflow:visible!important;'
                    + 'background:#fff!important;opacity:1!important;visibility:visible!important;'
                    + 'display:flex!important;pointer-events:auto!important;z-index:1000002!important;}'
                    + 'html.dashboard-touch-mode [data-testid="stToolbar"],'
                    + 'html.dashboard-touch-mode [data-testid="stDecoration"]{'
                    + 'display:flex!important;visibility:visible!important;opacity:1!important;'
                    + 'pointer-events:auto!important;z-index:1000003!important;}'
                    + 'html.dashboard-touch-mode [data-testid="stToolbar"] button,'
                    + 'html.dashboard-touch-mode [data-testid="stToolbar"] a,'
                    + 'html.dashboard-touch-mode [data-testid="stMainMenu"]{'
                    + 'visibility:visible!important;opacity:1!important;'
                    + 'pointer-events:auto!important;z-index:1000003!important;}'
                    + '[data-testid="stExpandSidebarButton"],'
                    + '[data-testid="stSidebarCollapsedControl"],'
                    + '[data-testid="collapsedControl"]{'
                    + 'pointer-events:auto!important;z-index:1000006!important;}'
                    + 'html.dashboard-touch-mode .dashboard-filter-sticky-touch{'
                    + 'z-index:999980!important;}'
                );
            }
            function sidebarLooksOpen() {
                /* 분기사업분석 안정 시점과 동일: aria만 신뢰. JS width 강제 없음. */
                var sidebar = parentDoc.querySelector('[data-testid="stSidebar"]');
                if (!sidebar) return false;
                if (sidebar.getAttribute('aria-expanded') === 'false') return false;
                if (sidebar.getAttribute('aria-expanded') === 'true') return true;
                try {
                    var r = sidebar.getBoundingClientRect();
                    return r.width > 80 && r.height > 80;
                } catch (eR) {
                    return false;
                }
            }
            function keepExpandBtnAlive() {
                try {
                    var exp = parentDoc.querySelector('[data-testid="stExpandSidebarButton"]');
                    if (!exp) return;
                    exp.style.setProperty('visibility', 'visible', 'important');
                    exp.style.setProperty('opacity', '1', 'important');
                    exp.style.setProperty('pointer-events', 'auto', 'important');
                    exp.style.setProperty('display', 'inline-flex', 'important');
                    exp.style.setProperty('z-index', '1000008', 'important');
                } catch (eExpLive) {}
            }
            function collectSidebarToggles() {
                var seen = [];
                var sels = [
                    '[data-testid="stExpandSidebarButton"]',
                    '[data-testid="stSidebarCollapsedControl"]',
                    '[data-testid="collapsedControl"]'
                ];
                var i, el, btns, j, lab;
                for (i = 0; i < sels.length; i++) {
                    el = parentDoc.querySelector(sels[i]);
                    if (el && seen.indexOf(el) < 0) seen.push(el);
                }
                btns = parentDoc.querySelectorAll('button');
                for (j = 0; j < btns.length; j++) {
                    lab = ((btns[j].getAttribute('aria-label') || '') + ' ' + (btns[j].textContent || '')).toLowerCase();
                    if (lab.indexOf('keyboard_double_arrow') >= 0 || lab.indexOf('show sidebar') >= 0) {
                        if (seen.indexOf(btns[j]) < 0) seen.push(btns[j]);
                    }
                }
                return seen;
            }
            function ensureSidebarToggleLive() {
                var open = sidebarLooksOpen();
                var list = collectSidebarToggles();
                var i, el, btn;
                for (i = 0; i < list.length; i++) {
                    el = list[i];
                    btn = (el.matches && el.matches('button')) ? el : (el.querySelector ? el.querySelector('button') : null);
                    if (open) {
                        try { el.style.removeProperty('display'); } catch (eD) {}
                        if (btn && btn !== el) {
                            try { btn.style.removeProperty('display'); } catch (eB) {}
                        }
                        continue;
                    }
                    el.style.setProperty('visibility', 'visible', 'important');
                    el.style.setProperty('opacity', '1', 'important');
                    el.style.setProperty('pointer-events', 'auto', 'important');
                    el.style.setProperty('z-index', '1000006', 'important');
                    if (btn) {
                        try { btn.disabled = false; } catch (eDis) {}
                        btn.style.setProperty('pointer-events', 'auto', 'important');
                        btn.style.setProperty('opacity', '1', 'important');
                        btn.style.setProperty('visibility', 'visible', 'important');
                    }
                }
            }
            function ensureIpadChromeVisible() {
                try { injectIpadChromeCss(); } catch (eC) {}
                try { ensureSidebarToggleLive(); } catch (eSb) {}
                var sels = [
                    '[data-testid="stHeader"]',
                    '[data-testid="stToolbar"]',
                    '[data-testid="stDecoration"]',
                    '[data-testid="stMainMenu"]'
                ];
                var i, el;
                for (i = 0; i < sels.length; i++) {
                    el = parentDoc.querySelector(sels[i]);
                    if (!el) continue;
                    el.style.setProperty('visibility', 'visible', 'important');
                    el.style.setProperty('opacity', '1', 'important');
                    el.style.setProperty('pointer-events', 'auto', 'important');
                    el.style.setProperty('z-index', i === 0 ? '1000002' : '1000003', 'important');
                }
                try {
                    var header = parentDoc.querySelector('[data-testid="stHeader"]');
                    if (header) {
                        header.style.setProperty('position', 'fixed', 'important');
                        header.style.setProperty('top', '0', 'important');
                        header.style.setProperty('background', '#FFFFFF', 'important');
                    }
                } catch (eH) {}
                try {
                    var btns = parentDoc.querySelectorAll(
                        '[data-testid="stToolbar"] button, [data-testid="stToolbar"] a'
                    );
                    for (i = 0; i < btns.length; i++) {
                        btns[i].style.setProperty('display', 'flex', 'important');
                        btns[i].style.setProperty('visibility', 'visible', 'important');
                        btns[i].style.setProperty('opacity', '1', 'important');
                        btns[i].style.setProperty('pointer-events', 'auto', 'important');
                        btns[i].style.setProperty('z-index', '1000003', 'important');
                    }
                } catch (eB) {}
            }
            function ipadInjectTabHScrollCss() {
                var id = 'dashboard-ipad-tab-hscroll';
                var s = parentDoc.getElementById(id);
                if (!s) {
                    s = parentDoc.createElement('style');
                    s.id = id;
                    (parentDoc.head || parentDoc.documentElement).appendChild(s);
                }
                s.textContent = (
                    '.dashboard-filter-sticky [role="tablist"],.dashboard-tabs-in-filter{'
                    + 'display:flex!important;flex-wrap:nowrap!important;overflow-x:auto!important;'
                    + 'overflow-y:visible!important;-webkit-overflow-scrolling:touch!important;'
                    + 'width:100%!important;max-width:100%!important;}'
                    + '.dashboard-tab-scroll{display:flex!important;align-items:stretch!important;width:100%!important;max-width:100%!important;min-width:0!important;overflow:hidden!important;}'
                    + '.dashboard-tab-scroll-btn{flex:0 0 28px!important;width:28px!important;border:none!important;'
                    + 'background:#fff!important;color:#334155!important;font-size:22px!important;cursor:pointer!important;'
                    + 'pointer-events:auto!important;z-index:1000004!important;}'
                    + '.dashboard-filter-sticky .dashboard-tab-scroll-btn{display:none!important;}'
                    + '.dashboard-tab-scroll>[role="tablist"]{flex:1 1 0!important;width:0!important;min-width:0!important;overflow-x:auto!important;}'
                    + '#dashboard-ipad-h-tabs{display:none!important;height:0!important;overflow:hidden!important;'
                    + 'visibility:hidden!important;pointer-events:none!important;}'
                    + '.dashboard-ipad-hide-tabs{display:flex!important;visibility:visible!important;'
                    + 'height:auto!important;max-height:none!important;overflow-x:auto!important;}'
                );
            }
            function patchScrollIntoView() {
                if (parentWin.__dashboardSivPatched) return;
                parentWin.__dashboardSivPatched = true;
                try {
                    var proto = parentWin.Element.prototype;
                    var orig = proto.scrollIntoView;
                    proto.scrollIntoView = function () {
                        try {
                            if (this && this.closest) {
                                if (this.closest('[role="tab"]') ||
                                    this.closest('[role="tablist"]') ||
                                    this.closest('[data-testid="stTab"]') ||
                                    this.closest('[data-testid="stTabs"]') ||
                                    this.closest('#dashboard-ipad-h-tabs') ||
                                    this.closest('.dashboard-filter-sticky') ||
                                    this.closest('#dashboard-sticky-spacer')) return;
                                /* 본문 클릭: Streamlit이 block:start + 큰 scroll-margin으로
                                   고정바 아래 큰 흰 여백을 만듦 → nearest만 허용 */
                                if (this.closest('[role="tabpanel"]') ||
                                    this.closest('section.main')) {
                                    return orig.call(this, { block: 'nearest', inline: 'nearest' });
                                }
                            }
                        } catch (eSiv) {}
                        return orig.apply(this, arguments);
                    };
                } catch (eP) {}
            }
            function ipadPatchScrollIntoView() { patchScrollIntoView(); }
            function ipadFreezeLayout() {
                parentWin.__dashboardIpadFreezeLayout = true;
                /* 부트 폴링만 정리. 5초 건강체크는 heavy 탭 후 탭줄 재장착을 위해 유지 */
                try {
                    if (parentWin.__dashboardStickyBootInterval) {
                        clearInterval(parentWin.__dashboardStickyBootInterval);
                        parentWin.__dashboardStickyBootInterval = null;
                    }
                } catch (eFz) {}
            }
            function ipadInstallScrollGuard() {
                if (parentWin.__dashboardIpadScrollGuard) return;
                parentWin.__dashboardIpadScrollGuard = true;
                
                /* [중요 패치 1] iOS 가상 키보드가 올라올 때 화면을 억지로 위로 당겨버려서 
                   드롭다운을 강제 종료시키던 과도한 스크롤 방어 로직 완전 무력화 */
                return;
            }
            try { patchScrollIntoView(); } catch (eSivAll) {}
            if (isTouchPadEarly()) {
                try { ipadInjectTabHScrollCss(); } catch (eCss) {}
                try { ipadInstallScrollGuard(); } catch (eSg) {}
            }
            if (isTouchPadEarly() && parentWin.__dashboardStickyTouchReady === STICKY_SCRIPT_VER_IPAD) {
                try {
                    if (typeof parentWin.__dashboardFixDuplicateTabs === 'function') {
                        parentWin.__dashboardFixDuplicateTabs(true);
                    }
                } catch (eDupI) {}
                try {
                    if (typeof parentWin.__dashboardIpadPin === 'function') {
                        parentWin.__dashboardIpadPin();
                    }
                } catch (ePin) {}
                try {
                    if (typeof parentWin.__dashboardIpadScheduleSync === 'function') {
                        parentWin.__dashboardIpadScheduleSync(0);
                    }
                } catch (eSchI) {}
                try { bindDashboardFilterTextInputs(); } catch (eBindIpad) {}
                return;
            }
            if (!isTouchPadEarly() && parentWin.__dashboardStickyMacReady === STICKY_SCRIPT_VER_MAC) {
                try { keepExpandBtnAlive(); } catch (eKeepSkip) {}
                try {
                    if (typeof parentWin.__dashboardFixDuplicateTabs === 'function') {
                        parentWin.__dashboardFixDuplicateTabs(true);
                    }
                } catch (eMacSkip) {}
                try {
                    if (typeof parentWin.__dashboardEnsureTabsVisible === 'function') {
                        parentWin.__dashboardEnsureTabsVisible();
                    }
                } catch (eVisSkip) {}
                try {
                    if (typeof parentWin.__dashboardMacScheduleSync === 'function') {
                        parentWin.__dashboardMacScheduleSync(0);
                    }
                } catch (eSchM) {}
                try { bindDashboardFilterTextInputs(); } catch (eBindMac) {}
                return;
            }
            if (parentWin.__dashboardStickyObserver) {
                parentWin.__dashboardStickyObserver.disconnect();
            }
            if (parentWin.__dashboardStickyBootInterval) {
                clearInterval(parentWin.__dashboardStickyBootInterval);
            }
            if (parentWin.__dashboardStickyTouchInterval) {
                clearInterval(parentWin.__dashboardStickyTouchInterval);
            }
            parentWin.__dashboardStickyRafLoop = false;
            if (parentWin.__dashboardIpadRaf) {
                parentWin.cancelAnimationFrame(parentWin.__dashboardIpadRaf);
                parentWin.__dashboardIpadRaf = null;
            }
            function isTouchPad() {
                try { return isTouchPadEarly(); } catch (eTp) {
                    var ua = navigator.userAgent || '';
                    var ios = /iPad|iPhone|iPod/.test(ua);
                    var ipadOs = navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1;
                    return ios || ipadOs;
                }
            }
            var touchMode = isTouchPad();
            function getTopOffsetMac() {
                /* 로컬·Cloud: 좌 >> · 우 Share 줄을 가리지 않고, 그 바로 아래까지 고정바를 올린다. */
                var bot = 0;
                var sels = [
                    '[data-testid="stHeader"]',
                    '[data-testid="stToolbar"]',
                    '[data-testid="stDecoration"]',
                    '[data-testid="stStatusWidget"]',
                    '[data-testid="collapsedControl"]',
                    '[data-testid="stSidebarCollapsedControl"]'
                ];
                var i, el, r;
                for (i = 0; i < sels.length; i++) {
                    el = parentDoc.querySelector(sels[i]);
                    if (!el) continue;
                    r = el.getBoundingClientRect();
                    if (r.width < 2 || r.height < 2) continue;
                    if (r.bottom > bot) bot = r.bottom;
                }
                var got = Math.round(bot);
                if (got < 28) got = 36;
                if (got > 96) got = 96;
                return got;
            }
            function getMainRect() {
                /* 맥북 Cloud와 같이 본문 폭만 쓴다. 자식이 가로로 넘쳐도 고정바가 화면을 넘지 않게 자른다. */
                var block = parentDoc.querySelector('[data-testid="stMainBlockContainer"]')
                    || parentDoc.querySelector('section.main .block-container')
                    || parentDoc.querySelector('.stMainBlockContainer');
                var main = parentDoc.querySelector('[data-testid="stMain"]')
                    || parentDoc.querySelector('section.main');
                var vw = 0;
                try {
                    vw = (parentWin.visualViewport && parentWin.visualViewport.width)
                        || parentWin.innerWidth
                        || 0;
                } catch (eVw) {
                    vw = parentWin.innerWidth || 0;
                }
                var left = 16;
                var width = Math.max(320, (vw || 1200) - 32);
                var top = 0;
                var bottom = 0;
                var height = 0;
                var src = block || main;
                if (src) {
                    var r = src.getBoundingClientRect();
                    left = r.left;
                    width = r.width;
                    top = r.top;
                    bottom = r.bottom;
                    height = r.height;
                }
                if (main && main !== src) {
                    var m = main.getBoundingClientRect();
                    if (m.width > 80) {
                        left = Math.max(left, m.left);
                        width = Math.max(280, Math.min(left + width, m.right) - left);
                    }
                }
                /* 읽기 전용: aria=false 또는 >> 있으면 고정바 좌표만 전체폭.
                   사이드바 DOM/style 은 절대 수정하지 않음. */
                try {
                    if (!sidebarLooksOpen() && vw > 0) {
                        left = 12;
                        width = Math.max(280, vw - 24);
                    }
                } catch (eSbFull) {}
                if (vw > 0 && left + width > vw - 2) {
                    width = Math.max(280, vw - left - 2);
                }
                if (left < 0) {
                    width = Math.max(280, width + left);
                    left = 0;
                }
                return { left: left, width: width, top: top, bottom: bottom, height: height };
            }
            function cloudAvoidSidebarOverlap(rect) {
                /* Cloud만: 오버레이 사이드바 위로 고정바가 덮지 않게 왼쪽을 비움. 로컬 좌표는 그대로. */
                if (!cloudMode || !rect) return rect;
                try { if (isLocalDesktopHost()) return rect; } catch (eLoc) {}
                try {
                    var sb = parentDoc.querySelector('[data-testid="stSidebar"]');
                    if (!sb) return rect;
                    var sbR = sb.getBoundingClientRect();
                    if (!(sbR.width > 48) || sbR.right <= 8) return rect;
                    var nLeft = Math.max(Math.round(rect.left), Math.round(sbR.right));
                    var rightEdge = Math.round(rect.left + rect.width);
                    var nWidth = Math.max(280, rightEdge - nLeft);
                    return {
                        left: nLeft,
                        width: nWidth,
                        top: rect.top || 0,
                        bottom: rect.bottom || 0,
                        height: rect.height || 0
                    };
                } catch (eAv) {
                    return rect;
                }
            }
            function isMainTabList(el) {
                if (!el || !el.textContent) return false;
                return el.textContent.indexOf('📌 영업 종합 요약') !== -1;
            }
            function syncMainTabScrollArrows(list) {
                if (!list) return;
                var wrap = list.parentElement;
                if (!wrap || !wrap.classList || !wrap.classList.contains('dashboard-tab-scroll')) return;
                try { sizeMainTabScrollWrap(wrap); } catch (eSz2) {}
                var prev = wrap.querySelector('.dashboard-tab-scroll-prev');
                var next = wrap.querySelector('.dashboard-tab-scroll-next');
                var max = Math.max(0, (list.scrollWidth || 0) - (list.clientWidth || 0));
                var overflow = max > 4;
                wrap.classList.toggle('dashboard-tab-scroll-overflow', overflow);
                if (prev) {
                    prev.disabled = false;
                    prev.classList.toggle('dashboard-tab-scroll-end', list.scrollLeft <= 2);
                }
                if (next) {
                    next.disabled = false;
                    next.classList.toggle('dashboard-tab-scroll-end', overflow && list.scrollLeft >= max - 2);
                }
            }
            function sizeMainTabScrollWrap(wrap) {
                if (!wrap) return;
                var vw = 0;
                try {
                    var vv = parentWin.visualViewport;
                    vw = (vv && vv.width) ? vv.width : (parentWin.innerWidth || 0);
                } catch (eV) {}
                if (!vw) {
                    try { vw = parentDoc.documentElement.clientWidth || 0; } catch (eW) {}
                }
                var left = 0;
                try { left = wrap.getBoundingClientRect().left; } catch (eL) {}
                var maxPx = Math.max(160, Math.round(vw - left - 8));
                try {
                    var main = parentDoc.querySelector('section.main') ||
                        parentDoc.querySelector('[data-testid="stAppViewContainer"]');
                    if (main) {
                        var mr = main.getBoundingClientRect();
                        if (mr.width > 80) {
                            maxPx = Math.min(maxPx, Math.max(160, Math.round(mr.right - left - 8)));
                        }
                    }
                } catch (eM) {}
                wrap.style.setProperty('width', maxPx + 'px', 'important');
                wrap.style.setProperty('max-width', maxPx + 'px', 'important');
                wrap.style.setProperty('min-width', '0', 'important');
                wrap.style.setProperty('overflow', 'hidden', 'important');
            }
            function bindMainTabScrollButtons(wrap, list) {
                if (!wrap) return;
                var prev = wrap.querySelector('.dashboard-tab-scroll-prev');
                var next = wrap.querySelector('.dashboard-tab-scroll-next');
                function step(dir) {
                    var lst = wrap.querySelector('[role="tablist"]') || list;
                    if (!lst) return;
                    var dx = Math.max(180, Math.round((lst.clientWidth || 240) * 0.72));
                    try {
                        lst.scrollBy({ left: dir * dx, behavior: 'smooth' });
                    } catch (eScr) {
                        lst.scrollLeft = Math.max(0, (lst.scrollLeft || 0) + dir * dx);
                    }
                    parentWin.setTimeout(function () { syncMainTabScrollArrows(lst); }, 220);
                }
                var lastAt = 0;
                function handle(dir, ev) {
                    if (ev) {
                        ev.preventDefault();
                        ev.stopPropagation();
                        if (ev.stopImmediatePropagation) ev.stopImmediatePropagation();
                    }
                    var now = Date.now();
                    if (now - lastAt < 180) return;
                    lastAt = now;
                    step(dir);
                }
                function wire(btn, dir) {
                    if (!btn) return;
                    btn.disabled = false;
                    btn.onclick = function (ev) { handle(dir, ev); };
                    btn.onmousedown = function (ev) { handle(dir, ev); };
                    if (btn.getAttribute('data-dash-tab-scroll-wired') === '1') return;
                    btn.setAttribute('data-dash-tab-scroll-wired', '1');
                    btn.addEventListener('pointerdown', function (ev) { handle(dir, ev); }, true);
                    btn.addEventListener('click', function (ev) { handle(dir, ev); }, true);
                }
                wire(prev, -1);
                wire(next, 1);
            }
            function unwrapTabScroll(wrap) {
                if (!wrap || !wrap.parentNode) return;
                var lst = wrap.querySelector('[role="tablist"]');
                if (lst && wrap.parentNode) {
                    try { wrap.parentNode.insertBefore(lst, wrap); } catch (eUw) {}
                }
                try { wrap.remove(); } catch (eRm) {}
            }
            function removeStickyTabScrollWraps() {
                var wraps = parentDoc.querySelectorAll('.dashboard-filter-sticky .dashboard-tab-scroll');
                var i;
                for (i = 0; i < wraps.length; i++) unwrapTabScroll(wraps[i]);
            }
            function ensureMainTabScrollArrows(list) {
                if (!list || !isMainTabList(list)) return;
                if (list.closest && list.closest('.dashboard-filter-sticky')) {
                    var stickyWrap = list.parentElement;
                    if (stickyWrap && stickyWrap.classList && stickyWrap.classList.contains('dashboard-tab-scroll')) {
                        unwrapTabScroll(stickyWrap);
                    }
                }
                return;
                var wrap = list.parentElement;
                if (!wrap || !wrap.classList || !wrap.classList.contains('dashboard-tab-scroll')) {
                    var parent = list.parentNode;
                    if (!parent) return;
                    wrap = parentDoc.createElement('div');
                    wrap.className = 'dashboard-tab-scroll';
                    wrap.setAttribute('data-dashboard-tab-scroll', '1');
                    var prev = parentDoc.createElement('button');
                    prev.type = 'button';
                    prev.className = 'dashboard-tab-scroll-btn dashboard-tab-scroll-prev';
                    prev.setAttribute('aria-label', '이전 탭');
                    prev.textContent = '‹';
                    var next = parentDoc.createElement('button');
                    next.type = 'button';
                    next.className = 'dashboard-tab-scroll-btn dashboard-tab-scroll-next';
                    next.setAttribute('aria-label', '다음 탭');
                    next.textContent = '›';
                    parent.insertBefore(wrap, list);
                    wrap.appendChild(prev);
                    wrap.appendChild(list);
                    wrap.appendChild(next);
                    list.addEventListener('scroll', function () { syncMainTabScrollArrows(list); }, { passive: true });
                }
                bindMainTabScrollButtons(wrap, list);
                try {
                    sizeMainTabScrollWrap(wrap);
                    list.style.setProperty('flex', '1 1 0', 'important');
                    list.style.setProperty('width', '0', 'important');
                    list.style.setProperty('min-width', '0', 'important');
                    list.style.setProperty('overflow-x', 'auto', 'important');
                } catch (eSz) {}
                parentWin.setTimeout(function () { syncMainTabScrollArrows(list); }, 0);
                parentWin.requestAnimationFrame(function () { syncMainTabScrollArrows(list); });
            }
            function pruneMainTabScrollWraps(box, keep) {
                try { removeStickyTabScrollWraps(); } catch (eRs) {}
            }
            function wireHostTabScrollArrows() {
                var ids = ['stTabsScrollLeft', 'stTabsScrollRight'];
                var si, el;
                for (si = 0; si < ids.length; si++) {
                    el = parentDoc.querySelector('[data-testid="' + ids[si] + '"]');
                    if (!el) continue;
                    try { el.classList.remove('dashboard-tabs-list-shell'); } catch (eCl) {}
                    el.removeAttribute('data-dashboard-orphan-tabs');
                    el.style.removeProperty('display');
                    el.style.removeProperty('height');
                    el.style.removeProperty('overflow');
                    el.style.removeProperty('visibility');
                    el.style.removeProperty('pointer-events');
                    el.style.setProperty('display', 'flex', 'important');
                    el.style.setProperty('visibility', 'visible', 'important');
                    el.style.setProperty('pointer-events', 'auto', 'important');
                    el.style.setProperty('height', 'auto', 'important');
                    el.style.setProperty('opacity', '1', 'important');
                }
                var left = parentDoc.querySelector('[data-testid="stTabsScrollLeft"]');
                var right = parentDoc.querySelector('[data-testid="stTabsScrollRight"]');
                function step(dir) {
                    var lst = null;
                    try { lst = findMainTabList(); } catch (eF) {}
                    if (!lst) return;
                    var dx = Math.max(180, Math.round((lst.clientWidth || 240) * 0.72));
                    try {
                        lst.scrollBy({ left: dir * dx, behavior: 'smooth' });
                    } catch (eScr) {
                        lst.scrollLeft = Math.max(0, (lst.scrollLeft || 0) + dir * dx);
                    }
                }
                var lastAt = 0;
                function handle(dir, ev) {
                    if (ev) {
                        ev.preventDefault();
                        ev.stopPropagation();
                        if (ev.stopImmediatePropagation) ev.stopImmediatePropagation();
                    }
                    var now = Date.now();
                    if (now - lastAt < 180) return;
                    lastAt = now;
                    step(dir);
                }
                function wire(btn, dir) {
                    if (!btn || btn.getAttribute('data-dash-host-tab-scroll') === '1') return;
                    btn.setAttribute('data-dash-host-tab-scroll', '1');
                    btn.disabled = false;
                    btn.addEventListener('pointerdown', function (ev) { handle(dir, ev); }, true);
                    btn.addEventListener('click', function (ev) { handle(dir, ev); }, true);
                }
                wire(left, -1);
                wire(right, 1);
            }
            function findMainTabsHost() {
                var hosts = parentDoc.querySelectorAll('div[data-testid="stTabs"]');
                for (var i = 0; i < hosts.length; i++) {
                    if (hosts[i].querySelector('[role="tabpanel"]')) return hosts[i];
                    if (hosts[i].textContent.indexOf('📌 영업 종합 요약') !== -1) return hosts[i];
                }
                return null;
            }
            function findMainTabList() {
                var lists = parentDoc.querySelectorAll('div[role="tablist"]');
                var i, el;
                var inHost = null;
                var inFilter = null;
                for (i = 0; i < lists.length; i++) {
                    el = lists[i];
                    if (!isMainTabList(el)) continue;
                    if (el.closest('.dashboard-filter-sticky')) {
                        inFilter = inFilter || el;
                        continue;
                    }
                    inHost = inHost || el;
                }
                /* in-filter 통합바: 필터 안 탭줄을 최우선 */
                if (inFilter) return inFilter;
                if (inHost) return inHost;
                return null;
            }
            function findStickyMarker() {
                var markers = parentDoc.querySelectorAll('#sticky-marker');
                if (!markers.length) return null;
                for (var i = markers.length - 1; i >= 0; i--) {
                    if (markers[i].isConnected) return markers[i];
                }
                return markers[markers.length - 1];
            }
            function cleanupOrphanStickyFilters() {
                var markers = parentDoc.querySelectorAll('#sticky-marker');
                if (markers.length <= 1) return;
                var i, oldM, oldBox;
                for (i = 0; i < markers.length - 1; i++) {
                    oldM = markers[i];
                    if (!oldM.isConnected) continue;
                    oldBox = oldM.closest('.dashboard-filter-sticky');
                    if (!oldBox) continue;
                    oldBox.classList.remove('dashboard-filter-sticky', 'dashboard-filter-sticky-touch');
                    oldBox.style.removeProperty('position');
                    oldBox.style.removeProperty('top');
                    oldBox.style.removeProperty('left');
                    oldBox.style.removeProperty('right');
                    oldBox.style.removeProperty('width');
                    oldBox.style.removeProperty('max-width');
                    oldBox.style.removeProperty('z-index');
                    oldBox.style.removeProperty('transform');
                }
                var spacers = parentDoc.querySelectorAll('#' + SPACER_ID);
                for (i = 0; i < spacers.length - 1; i++) {
                    try { spacers[i].remove(); } catch (eSp) {}
                }
            }
            function findFilterBox() {
                var marker = findStickyMarker();
                if (!marker) return null;
                return marker.closest('div[data-testid="stVerticalBlockBorderWrapper"]') ||
                       marker.closest('div[data-testid="stVerticalBlock"]');
            }
            function clickStreamlitTabAtIndex(idx) {
                var list = findMainTabList();
                if (!list) return false;
                var tabs = list.querySelectorAll('[data-testid="stTab"], [role="tab"]');
                var orig = tabs[idx];
                if (!orig) return false;
                var btn = orig.querySelector('button') || orig;
                try { btn.click(); return true; } catch (e1) {}
                try {
                    btn.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, view: parentWin }));
                    return true;
                } catch (e2) {}
                return false;
            }
            function ensureCloudStickyTabsNative(box) {
                if (!box) return;
                var bar = parentDoc.getElementById('dashboard-ipad-h-tabs');
                if (bar) { try { bar.remove(); } catch (eBar) {} }
                box.classList.add('dashboard-filter-sticky-cloud');
                box.style.setProperty('overflow-x', 'visible', 'important');
                box.style.setProperty('overflow-y', 'visible', 'important');
                var lists = box.querySelectorAll('[role="tablist"]');
                var li, tabs, tj;
                for (li = 0; li < lists.length; li++) {
                    if (!isMainTabList(lists[li])) continue;
                    lists[li].classList.remove('dashboard-ipad-hide-tabs');
                    lists[li].removeAttribute('data-dashboard-orphan-tabs');
                    lists[li].style.removeProperty('display');
                    lists[li].style.removeProperty('height');
                    lists[li].style.removeProperty('max-height');
                    lists[li].style.removeProperty('overflow');
                    lists[li].style.setProperty('visibility', 'visible', 'important');
                    lists[li].style.setProperty('pointer-events', 'auto', 'important');
                    tabs = lists[li].querySelectorAll('[role="tab"], [data-testid="stTab"]');
                    for (tj = 0; tj < tabs.length; tj++) {
                        tabs[tj].style.setProperty('pointer-events', 'auto', 'important');
                    }
                    try {
                        if (lists[li] === findMainTabList()) ensureMainTabScrollArrows(lists[li]);
                    } catch (eArr) {}
                    try { wireHostTabScrollArrows(); } catch (eHostA2) {}
                }
            }
            parentWin.__dashboardEnsureCloudStickyTabs = ensureCloudStickyTabsNative;
            function collectMainTabLists() {
                var out = [];
                var lists = parentDoc.querySelectorAll('div[role="tablist"]');
                for (var i = 0; i < lists.length; i++) {
                    if (isMainTabList(lists[i])) out.push(lists[i]);
                }
                return out;
            }
            function hideOrphanTabList(el) {
                if (!el) return;
                try {
                    var live = null;
                    try { live = findMainTabList(); } catch (eLive) {}
                    if (el === live) return;
                    var wrap = el.closest ? el.closest('.dashboard-tab-scroll') : null;
                    if (wrap && live && wrap.contains(live)) return;
                    if (wrap && wrap.parentNode) {
                        if (el.parentNode === wrap) {
                            try { wrap.parentNode.insertBefore(el, wrap); } catch (eUw) {}
                        }
                        try { wrap.remove(); } catch (eWr) {}
                    }
                    el.setAttribute('data-dashboard-orphan-tabs', '1');
                    el.classList.remove('dashboard-tabs-in-filter');
                    el.style.setProperty('display', 'none', 'important');
                    el.style.setProperty('visibility', 'hidden', 'important');
                    el.style.setProperty('height', '0', 'important');
                    el.style.setProperty('max-height', '0', 'important');
                    el.style.setProperty('overflow', 'hidden', 'important');
                    el.style.setProperty('pointer-events', 'none', 'important');
                    el.style.setProperty('margin', '0', 'important');
                    el.style.setProperty('padding', '0', 'important');
                } catch (eH) {}
            }
            function hideStaleTabListsInHost(tabsHost, keepList) {
                if (!tabsHost) return;
                Array.from(tabsHost.children).forEach(function(child) {
                    if (containsTabPanel(child)) return;
                    if (keepList && (child === keepList || child.contains(keepList))) return;
                    var tid = child.getAttribute ? child.getAttribute('data-testid') : '';
                    if (tid === 'stTabsScrollLeft' || tid === 'stTabsScrollRight') return;
                    if (child.querySelector && (child.querySelector('[data-testid="stTabsScrollLeft"]') || child.querySelector('[data-testid="stTabsScrollRight"]'))) {
                        var leftover = child.querySelector('[role="tablist"]');
                        if (leftover && !(keepList && leftover === keepList)) hideOrphanTabList(leftover);
                        return;
                    }
                    child.classList.add('dashboard-tabs-list-shell');
                    child.style.setProperty('display', 'none', 'important');
                    child.style.setProperty('height', '0', 'important');
                    child.style.setProperty('overflow', 'hidden', 'important');
                    child.style.setProperty('visibility', 'hidden', 'important');
                    child.style.setProperty('pointer-events', 'none', 'important');
                });
                var left = tabsHost.querySelectorAll('div[role="tablist"]');
                for (var k = 0; k < left.length; k++) {
                    if (keepList && left[k] === keepList) continue;
                    if (!isMainTabList(left[k])) continue;
                    hideOrphanTabList(left[k]);
                }
            }
            function purgeOrphanTabLists(filterBox, keepList) {
                if (!filterBox) return;
                var lists = filterBox.querySelectorAll('div[role="tablist"]');
                for (var i = 0; i < lists.length; i++) {
                    if (keepList && lists[i] === keepList) continue;
                    if (!isMainTabList(lists[i])) continue;
                    try { lists[i].remove(); } catch (eRm) {
                        hideOrphanTabList(lists[i]);
                    }
                }
            }
            function markTabsPinned(ok) {
                /* CSS host 숨김은 :has(.dashboard-tabs-in-filter) 로만 동작.
                   pinned 클래스는 상태 표시용(선제 숨김에 쓰지 않음). */
                try {
                    parentDoc.documentElement.classList.add('dashboard-tabs-unified');
                    if (ok) parentDoc.documentElement.classList.add('dashboard-tabs-pinned');
                    else parentDoc.documentElement.classList.remove('dashboard-tabs-pinned');
                } catch (eMp) {}
            }
            function revealHostTabLists(host, forceReveal) {
                /* forceReveal: 필터 장착 실패 시 탭바 소실 복구 */
                try {
                    if (!forceReveal) {
                        if (parentWin.__dashboardTabsUnifiedOk) return;
                        if (findStickyMarker()) return;
                        if (parentDoc.querySelector('.dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter')) return;
                    }
                } catch (eGuard) {}
                if (!host) return;
                try { host.classList.remove('dashboard-tabs-host-compact'); } catch (eHc) {}
                var nodes = host.querySelectorAll(
                    '[role="tablist"], .dashboard-tabs-list-shell, [data-dashboard-orphan-tabs]'
                );
                var i, el;
                for (i = 0; i < nodes.length; i++) {
                    el = nodes[i];
                    try {
                        el.classList.remove('dashboard-tabs-list-shell');
                        el.classList.remove('dashboard-ipad-hide-tabs');
                        el.removeAttribute('data-dashboard-orphan-tabs');
                        el.style.removeProperty('display');
                        el.style.removeProperty('height');
                        el.style.removeProperty('max-height');
                        el.style.removeProperty('overflow');
                        el.style.removeProperty('visibility');
                        el.style.removeProperty('pointer-events');
                        el.style.removeProperty('margin');
                        el.style.removeProperty('padding');
                    } catch (eRv) {}
                }
            }
            function findMainTabListShell(list) {
                if (!list) return null;
                var host = findMainTabsHost();
                var p = list.parentElement;
                while (p && p !== host && p !== parentDoc.body) {
                    if (host && p.parentElement === host) return p;
                    p = p.parentElement;
                }
                return list.parentElement || list;
            }
            function ensureTabsNeverInvisible() {
                var bar = parentDoc.getElementById('dashboard-ipad-h-tabs');
                if (bar) { try { bar.remove(); } catch (eBar) {} }
                try { parentDoc.documentElement.classList.add('dashboard-tabs-unified'); } catch (eU) {}
                try { fixDuplicateMainTabs(false); } catch (eF) {}
                var filterBox = findFilterBox();
                var all = collectMainTabLists();
                if (isTabMountHealthy(filterBox, all)) {
                    parentWin.__dashboardTabsUnifiedOk = true;
                    return true;
                }
                return collectMainTabLists().length >= 1;
            }
            parentWin.__dashboardEnsureTabsVisible = ensureTabsNeverInvisible;
            function resetTabListFixedStyles(list) {
                if (!list) return;
                list.classList.remove('dashboard-tabs-shell-fixed');
                list.classList.remove('dashboard-tabs-unified-list');
                list.classList.remove('dashboard-tabs-in-filter');
                list.style.removeProperty('position');
                list.style.removeProperty('top');
                list.style.removeProperty('left');
                list.style.removeProperty('width');
                list.style.removeProperty('max-width');
                list.style.removeProperty('z-index');
                list.style.removeProperty('height');
                list.style.removeProperty('max-height');
                list.style.removeProperty('overflow-x');
                list.style.removeProperty('overflow-y');
                list.style.removeProperty('transform');
            }
            function isElementFixed(el) {
                if (!el) return false;
                try {
                    if (el.style && el.style.getPropertyValue('position') === 'fixed') return true;
                } catch (eS) {}
                try {
                    if (parentWin.getComputedStyle && parentWin.getComputedStyle(el).position === 'fixed') return true;
                } catch (eC) {}
                return false;
            }
            function publishBarGeometry(topPx, leftPx, widthPx, filterH) {
                try {
                    parentDoc.documentElement.style.setProperty('--dashboard-bar-top', topPx + 'px');
                    parentDoc.documentElement.style.setProperty('--dashboard-bar-left', leftPx + 'px');
                    parentDoc.documentElement.style.setProperty('--dashboard-bar-width', widthPx + 'px');
                    parentDoc.documentElement.style.setProperty(
                        '--dashboard-tabs-top',
                        Math.max(0, Math.round(topPx + (filterH || 0) - 1)) + 'px'
                    );
                } catch (eGeo) {}
            }
            function isTabMountHealthy(filterBox, all) {
                /* 통합바 건강 = 메인 탭줄이 필터 박스 DOM 안에 있을 때만 */
                if (!filterBox || !all || !all.length) return false;
                var t = null;
                var i;
                for (i = 0; i < all.length; i++) {
                    if (filterBox.contains(all[i])) { t = all[i]; break; }
                }
                if (!t) return false;
                var tabs = t.querySelectorAll('[role="tab"], [data-testid="stTab"]');
                return tabs.length >= 4;
            }
            function fixDuplicateMainTabs(forceRemount) {
                /* 탭줄을 필터 박스 안으로 appendChild — Local과 같은 통짜 통합바.
                   장착 성공 전에는 host를 숨기지 않는다(탭바 소실 방지). */
                var filterBox = findFilterBox();
                var host = findMainTabsHost();
                var all = collectMainTabLists();
                try { parentDoc.documentElement.classList.add('dashboard-tabs-unified'); } catch (eU2) {}
                if (!all.length) {
                    markTabsPinned(false);
                    if (filterBox) filterBox.classList.remove('dashboard-filter-sticky-with-tabs');
                    parentWin.__dashboardFixDuplicateTabs = fixDuplicateMainTabs;
                    return false;
                }
                var keep = null;
                var i;
                /* 이미 필터에 있으면 그걸 유지 (로딩 중 host 새 사본보다 우선) */
                if (filterBox) {
                    for (i = 0; i < all.length; i++) {
                        if (filterBox.contains(all[i])) { keep = all[i]; break; }
                    }
                }
                if (!keep && host) {
                    for (i = 0; i < all.length; i++) {
                        if (host.contains(all[i])) { keep = all[i]; break; }
                    }
                }
                if (!keep) keep = all[all.length - 1];
                for (i = 0; i < all.length; i++) {
                    if (all[i] === keep) continue;
                    /* 필터에 이미 있는 keep이 있으면 host 쪽 중복만 제거/숨김 */
                    if (filterBox && filterBox.contains(keep) && !filterBox.contains(all[i])) {
                        hideOrphanTabList(all[i]);
                        continue;
                    }
                    if (!(filterBox && filterBox.contains(all[i]))) {
                        try { all[i].remove(); } catch (eRm2) {
                            hideOrphanTabList(all[i]);
                        }
                    }
                }
                var moved = false;
                if (filterBox) {
                    filterBox.classList.add('dashboard-filter-sticky');
                    if (touchMode) filterBox.classList.add('dashboard-filter-sticky-touch');
                    if (!filterBox.contains(keep)) {
                        try {
                            resetTabListFixedStyles(keep);
                            var keepWrap = keep.closest ? keep.closest('.dashboard-tab-scroll') : null;
                            filterBox.appendChild(keepWrap && keepWrap.contains(keep) ? keepWrap : keep);
                        } catch (eAp) {}
                    }
                    moved = filterBox.contains(keep);
                    if (moved) {
                        resetTabListFixedStyles(keep);
                        keep.classList.add('dashboard-tabs-in-filter');
                        keep.classList.remove('dashboard-tabs-unified-list');
                        keep.classList.remove('dashboard-ipad-hide-tabs');
                        keep.removeAttribute('data-dashboard-orphan-tabs');
                        keep.style.removeProperty('display');
                        keep.style.removeProperty('height');
                        keep.style.removeProperty('max-height');
                        keep.style.removeProperty('overflow');
                        keep.style.setProperty('visibility', 'visible', 'important');
                        keep.style.setProperty('pointer-events', 'auto', 'important');
                        filterBox.classList.add('dashboard-filter-sticky-with-tabs');
                        try { pruneMainTabScrollWraps(filterBox, keep); } catch (ePr) {}
                        try { ensureMainTabScrollArrows(keep); } catch (eScrA) {}
                        try { wireHostTabScrollArrows(); } catch (eHostA) {}
                        try { ensureCloudStickyTabsNative(filterBox); } catch (eCloud) {}
                        if (host) {
                            host.classList.add('dashboard-tabs-host-compact');
                            hideStaleTabListsInHost(host, keep);
                        }
                        markTabsPinned(true);
                        parentWin.__dashboardTabsUnifiedOk = true;
                    } else {
                        /* 장착 실패 → host 탭 유지(절대 숨기지 않음) */
                        filterBox.classList.remove('dashboard-filter-sticky-with-tabs');
                        keep.classList.remove('dashboard-tabs-in-filter');
                        markTabsPinned(false);
                        parentWin.__dashboardTabsUnifiedOk = false;
                        if (host) revealHostTabLists(host, true);
                    }
                }
                parentWin.__dashboardFixDuplicateTabs = fixDuplicateMainTabs;
                return moved || isTabMountHealthy(filterBox, collectMainTabLists());
            }
            function remountLiveTabList(filterBox, tabList) {
                return fixDuplicateMainTabs(true);
            }
            function containsTabPanel(el) {
                if (!el || el.nodeType !== 1) return false;
                if (el.getAttribute && el.getAttribute('role') === 'tabpanel') return true;
                return !!(el.querySelector && el.querySelector('[role="tabpanel"]'));
            }
            function isFilterInteracting() {
                try {
                    if (isFilterDropdownOpen()) return true;
                    var ae = parentDoc.activeElement;
                    if (!ae || !ae.closest) return false;
                    return !!(ae.closest('[data-testid="stMultiSelect"]') ||
                        ae.closest('[data-testid="stSelectbox"]') ||
                        ae.closest('[data-baseweb="select"]') ||
                        ae.closest('[data-baseweb="popover"]') ||
                        ae.closest('[data-baseweb="menu"]'));
                } catch (eFi) {
                    return false;
                }
            }
            function isFilterDropdownOpen() {
                function visible(el) {
                    if (!el) return false;
                    var r = el.getBoundingClientRect();
                    if (r.width < 2 || r.height < 2) return false;
                    var st = parentWin.getComputedStyle(el);
                    if (st.display === 'none' || st.visibility === 'hidden' || st.opacity === '0') return false;
                    return true;
                }
                try {
                    var nodes = parentDoc.querySelectorAll(
                        '[data-baseweb="popover"], [data-baseweb="menu"], [data-baseweb="layer"], '
                        + '[data-baseweb="select"] [role="listbox"], ul[role="listbox"], '
                        + '[data-testid="stSelectboxVirtualDropdown"]'
                    );
                    for (var i = 0; i < nodes.length; i++) {
                        if (visible(nodes[i])) return true;
                    }
                } catch (eVis) {}
                return false;
            }
            function ensureSpacer(filterBox) {
                var spacers = parentDoc.querySelectorAll('#' + SPACER_ID);
                var spacer = null;
                var si;
                for (si = 0; si < spacers.length; si++) {
                    if (si === spacers.length - 1) spacer = spacers[si];
                    else { try { spacers[si].remove(); } catch (eRmSp) {} }
                }
                /* 스페이서는 필터 element-container 밖에 유지.
                   필터 슬롯을 height:0으로 접을 때 스페이서까지 같이 죽지 않게 한다. */
                if (!spacer) {
                    spacer = parentDoc.createElement('div');
                    spacer.id = SPACER_ID;
                    var slot = null;
                    try {
                        slot = filterBox
                            ? (filterBox.closest('[data-testid="stElementContainer"]') || filterBox)
                            : null;
                    } catch (eSlot0) { slot = filterBox; }
                    if (slot && slot.parentNode) {
                        slot.parentNode.insertBefore(spacer, slot);
                    } else if (filterBox && filterBox.parentNode) {
                        filterBox.parentNode.insertBefore(spacer, filterBox);
                    }
                } else {
                    try {
                        var filterSlot = filterBox
                            ? (filterBox.closest('[data-testid="stElementContainer"]') || filterBox)
                            : null;
                        if (filterSlot && filterSlot.contains(spacer) && filterSlot.parentNode) {
                            filterSlot.parentNode.insertBefore(spacer, filterSlot);
                        }
                    } catch (eMoveOut) {}
                }
                collapseAround(spacer, 5);
                return spacer;
            }
            function syncTopShield(top, rect) {
                var shield = parentDoc.getElementById(SHIELD_ID);
                if (!shield) {
                    shield = parentDoc.createElement('div');
                    shield.id = SHIELD_ID;
                    parentDoc.body.appendChild(shield);
                }
                shield.style.setProperty('display', 'block', 'important');
                shield.style.setProperty('position', 'fixed', 'important');
                shield.style.setProperty('top', '0', 'important');
                var left = rect.left;
                try {
                    var toggles = collectSidebarToggles();
                    var ti, br;
                    for (ti = 0; ti < toggles.length; ti++) {
                        br = toggles[ti].getBoundingClientRect();
                        if (br.width > 8 && br.height > 8 && br.right > left) {
                            left = Math.round(br.right + 8);
                        }
                    }
                } catch (eShL) {}
                shield.style.setProperty('left', left + 'px', 'important');
                shield.style.setProperty('width', Math.max(0, Math.round(rect.left + rect.width - left)) + 'px', 'important');
                shield.style.setProperty('height', top + 'px', 'important');
                shield.style.setProperty('background', '#F8FAFC', 'important');
                shield.style.setProperty('z-index', '989', 'important');
                shield.style.setProperty('pointer-events', 'none', 'important');
                try { ensureSidebarToggleLive(); } catch (eShT) {}
            }
            function syncIpadTopShield(topPx) {
                /* iPad: 흰 가림막이 좌 >> · 우 메뉴를 덮지 않게 숨김.
                   헤더(흰색)가 그 자리를 차지한다. */
                var shield = parentDoc.getElementById(SHIELD_ID);
                if (!shield) return;
                shield.style.setProperty('display', 'none', 'important');
                shield.style.setProperty('height', '0', 'important');
                shield.style.setProperty('z-index', '1', 'important');
                shield.style.setProperty('pointer-events', 'none', 'important');
                try { ensureIpadChromeVisible(); } catch (eCh) {}
            }
            function mountTabs(filterBox, tabList) {
                return remountLiveTabList(filterBox, tabList);
            }
            
            /* ===== iPad 전용 로직 ===== */
            function isSidebarOpen() {
                var sidebar = parentDoc.querySelector('[data-testid="stSidebar"]');
                if (!sidebar) return false;
                if (sidebar.getAttribute('aria-expanded') === 'true') return true;
                return sidebar.getBoundingClientRect().width > 100;
            }
            function cleanupIpadPortal() {
                var portal = parentDoc.getElementById('dashboard-ipad-portal');
                if (!portal) return;
                var filterBox = findFilterBox();
                if (filterBox && portal.contains(filterBox)) {
                    var spacer = parentDoc.getElementById(SPACER_ID);
                    if (spacer && spacer.parentNode) {
                        spacer.parentNode.insertBefore(filterBox, spacer.nextSibling);
                    } else {
                        parentDoc.body.appendChild(filterBox);
                    }
                }
                portal.remove();
            }
            function lockIpadFilter(ms) {
                parentWin.__dashboardIpadFilterLockUntil = Date.now() + (ms || 10000);
            }
            function markIpadScrolling() {
                parentWin.__dashboardIpadScrollLockUntil = Date.now() + 1500;
                try {
                    if (parentWin.__dashboardIpadGapTimer) {
                        clearTimeout(parentWin.__dashboardIpadGapTimer);
                    }
                    parentWin.__dashboardIpadGapTimer = setTimeout(function () {
                        try {
                            if (getIpadScrollY() > 12) return;
                            var box = parentWin.__dashboardIpadTarget || findFilterBox();
                            if (box) closeIpadBarGap(box);
                        } catch (eEnd) {}
                    }, 1600);
                } catch (eT) {}
            }
            function isIpadFilterLocked() {
                try {
                    if (Date.now() < (parentWin.__dashboardIpadScrollLockUntil || 0)) return true;
                    if (Date.now() < (parentWin.__dashboardIpadFilterLockUntil || 0)) return true;
                    return isFilterInteracting();
                } catch (eLk) {
                    return false;
                }
            }
            function applyIpad0804Hack() {
                if (parentWin.__dashboardIpadFreezeLayout) return;
                if (isIpadFilterLocked()) return;
                cleanupOrphanStickyFilters();
                cleanupIpadPortal();
                try { unpinBadFixedShells(); } catch (eUn0) {}
                try { parentDoc.documentElement.classList.add('dashboard-tabs-unified'); } catch (eU4) {}
                var dropOpen = false;
                try { dropOpen = isFilterDropdownOpen(); } catch (eDo) {}
                if (!dropOpen) {
                    try { fixDuplicateMainTabs(false); } catch (eDup) {}
                }
                var targetBox = findFilterBox();
                if (!targetBox) return;
                ipadApplyBoxStyles(targetBox);
                try { bindDashboardFilterTextInputs(); } catch (eBind) {}
            }
            function ipadScrollTabs(box) {
                /* 로컬·Cloud·iPad 공통: 프록시 탭바는 고정탭을 꼬이게 하므로 네이티브만 사용 */
                if (!box) return;
                try { ensureCloudStickyTabsNative(box); } catch (eCloudTab) {}
                try { ipadInjectTabHScrollCss(); } catch (eCss2) {}
                var staleBar = parentDoc.getElementById('dashboard-ipad-h-tabs');
                if (staleBar) { try { staleBar.remove(); } catch (eBar) {} }
                return;
                /* 아래 프록시 탭바 생성 코드는 사용하지 않음(고정탭 꼬임 방지) */
                if (!box) return;
                try { ipadInjectTabHScrollCss(); } catch (eCss2) {}
                var list = null;
                var lists = box.querySelectorAll('[role="tablist"], [data-baseweb="tab-list"]');
                var i;
                for (i = 0; i < lists.length; i++) {
                    if (isMainTabList(lists[i])) { list = lists[i]; break; }
                }
                if (!list) list = findMainTabList();
                if (!list) {
                    var oneTab = parentDoc.querySelector('[data-testid="stTab"]');
                    if (oneTab) list = oneTab.parentElement;
                }
                if (!list) return;
                var origTabs = list.querySelectorAll('[data-testid="stTab"], [role="tab"]');
                if (!origTabs.length) return;
                var bar = parentDoc.getElementById('dashboard-ipad-h-tabs');
                if (!bar) {
                    bar = parentDoc.createElement('div');
                    bar.id = 'dashboard-ipad-h-tabs';
                }
                if (bar.parentNode !== box) {
                    box.appendChild(bar);
                }
                var labels = [];
                for (i = 0; i < origTabs.length; i++) {
                    labels.push((origTabs[i].textContent || '').replace(/\\s+/g, ' ').trim());
                }
                var sig = labels.join('|');
                var listId = list.getAttribute('data-dashboard-tablist-id');
                if (!listId) {
                    listId = 'tl-' + Date.now();
                    list.setAttribute('data-dashboard-tablist-id', listId);
                }
                if (bar.getAttribute('data-bound-list-id') !== listId
                    || bar.getAttribute('data-sig') !== sig
                    || bar.childNodes.length !== origTabs.length) {
                    bar.setAttribute('data-bound-list-id', listId);
                    bar.setAttribute('data-sig', sig);
                    bar.innerHTML = '';
                    for (i = 0; i < origTabs.length; i++) {
                        (function (tabIdx, label) {
                            var b = parentDoc.createElement('button');
                            b.type = 'button';
                            b.textContent = label;
                            
                            b.addEventListener('click', function (ev) {
                                ev.preventDefault();
                                var siblings = bar.querySelectorAll('button');
                                for(var k = 0; k < siblings.length; k++) {
                                    siblings[k].classList.remove('dashboard-ipad-tab-on');
                                }
                                b.classList.add('dashboard-ipad-tab-on');
                                if (!clickStreamlitTabAtIndex(tabIdx)) {
                                    /* stale list — rebuild bar on next sync */
                                }
                            });
                            bar.appendChild(b);
                        })(i, labels[i]);
                    }
                }
                var btns = bar.querySelectorAll('button');
                for (i = 0; i < origTabs.length && i < btns.length; i++) {
                    var on = origTabs[i].getAttribute('aria-selected') === 'true'
                        || origTabs[i].hasAttribute('data-selected')
                        || origTabs[i].getAttribute('data-selected') === 'true';
                    if (on) btns[i].classList.add('dashboard-ipad-tab-on');
                    else btns[i].classList.remove('dashboard-ipad-tab-on');
                }
                list.classList.add('dashboard-ipad-hide-tabs');
                list.style.setProperty('display', 'none', 'important');
                list.style.setProperty('height', '0', 'important');
                list.style.setProperty('max-height', '0', 'important');
                list.style.setProperty('overflow', 'hidden', 'important');
            }
            function ipadApplyBoxStyles(targetBox) {
                if (!targetBox) return;
                if (isFilterDropdownOpen()) return;
                var mountLists = collectMainTabLists();
                var mountBad = !isTabMountHealthy(targetBox, mountLists);
                if (mountBad) parentWin.__dashboardIpadFreezeLayout = false;
                if (parentWin.__dashboardIpadFreezeLayout && targetBox.style.position === 'fixed' && !mountBad) {
                    try {
                        var frozenR = targetBox.getBoundingClientRect();
                        syncIpadTopShield(Math.round(frozenR.top));
                    } catch (eShF) {}
                    return;
                }
                try { ensureCloudStickyTabsNative(targetBox); } catch (eNat) {}
                try { ensureTabsNeverInvisible(); } catch (eVisI) {}
                targetBox.classList.add('dashboard-filter-sticky');
                targetBox.classList.add('dashboard-filter-sticky-touch');
                /* iPad: 최상단 >> · Share 줄을 가리지 않게 그 바로 아래에 고정바 */
                var topPx = 44;
                try {
                    var header = parentDoc.querySelector('[data-testid="stHeader"]');
                    if (header) {
                        var hb = header.getBoundingClientRect().bottom;
                        if (hb > 24 && hb < 96) topPx = Math.round(hb);
                    }
                } catch (eHd) {}
                var vv = parentWin.visualViewport;
                var vw = (vv && vv.width) ? vv.width : (parentWin.innerWidth || 0);
                var vh = (vv && vv.height) ? vv.height : (parentWin.innerHeight || 0);
                var side = (vw && vw <= 850) ? 4 : 8;
                var maxW = Math.max(120, (vw || 0) - side * 2);
                var tabList = findMainTabList();
                if (tabList) targetBox.classList.add('dashboard-filter-sticky-with-tabs');
                else targetBox.classList.remove('dashboard-filter-sticky-with-tabs');
                targetBox.style.setProperty('position', 'fixed', 'important');
                targetBox.style.setProperty('top', topPx + 'px', 'important');
                targetBox.style.setProperty('left', side + 'px', 'important');
                targetBox.style.setProperty('right', side + 'px', 'important');
                targetBox.style.setProperty('width', 'auto', 'important');
                targetBox.style.setProperty('max-width', (maxW ? (maxW + 'px') : 'calc(100vw - 16px)'), 'important');
                targetBox.style.setProperty('z-index', '999980', 'important');
                try { ensureIpadChromeVisible(); } catch (eCh2) {}
                targetBox.style.setProperty('height', 'auto', 'important');
                targetBox.style.setProperty('max-height', 'none', 'important');
                targetBox.style.setProperty('overflow', 'visible', 'important');
                targetBox.style.setProperty('-webkit-transform', 'translate3d(0, 0, 0)', 'important');
                targetBox.style.setProperty('transform', 'translate3d(0, 0, 0)', 'important');
                if (tabList && !targetBox.contains(tabList)) {
                    try { fixDuplicateMainTabs(true); } catch (eIpadMv) {}
                    tabList = findMainTabList();
                }
                try { if (tabList) ensureMainTabScrollArrows(tabList); } catch (eTabArr) {}
                try { wireHostTabScrollArrows(); } catch (eHostA3) {}
                var filterH = Math.max(48, Math.round(targetBox.getBoundingClientRect().height) || 0);
                publishBarGeometry(topPx, side, maxW || Math.max(120, (vw || 0) - side * 2), filterH);
                /* iPad만: 맥 syncFixedBar와 같이 필터 슬롯을 접어 본문 위 빈 키를 없앰 */
                try {
                    var slot = targetBox.closest('[data-testid="stElementContainer"]') || targetBox.parentElement;
                    var spChk = parentDoc.getElementById(SPACER_ID);
                    if (slot && slot !== targetBox && !(spChk && slot.contains(spChk))) {
                        slot.style.setProperty('height', '0', 'important');
                        slot.style.setProperty('min-height', '0', 'important');
                        slot.style.setProperty('max-height', '0', 'important');
                        slot.style.setProperty('margin', '0', 'important');
                        slot.style.setProperty('padding', '0', 'important');
                        slot.style.setProperty('overflow', 'visible', 'important');
                        slot.style.setProperty('border', 'none', 'important');
                    }
                } catch (eSlotI) {}
                applySpacerForBar(targetBox, filterH, true);
                try { snapContentToBar(targetBox); } catch (eSnapI) {}
                try {
                    syncIpadTopShield(topPx);
                } catch (eShI) {}
                parentWin.__dashboardIpadTarget = targetBox;
                parentWin.__dashboardIpadSpacer = parentDoc.getElementById(SPACER_ID);
                ipadFreezeLayout();
            }
            function ipadPinFilterBox() {
                var box = findFilterBox();
                if (!box) return;
                if (box.style.position === 'fixed' && parentWin.__dashboardIpadFreezeLayout) return;
                if (isFilterDropdownOpen()) return;
                parentWin.__dashboardIpadFreezeLayout = false;
                try { fixDuplicateMainTabs(false); } catch (eDup2) {}
                ipadApplyBoxStyles(box);
            }
            parentWin.__dashboardIpadPin = ipadPinFilterBox;
            
            function syncIpadWidthLoop() {
                /* 동결 후 RAF 중단. 스크롤 중 스페이서 재측정이 드드드 떨림의 원인 */
                if (parentWin.__dashboardIpadFreezeLayout) {
                    parentWin.__dashboardIpadRaf = null;
                    return;
                }
                if (!parentWin.__dashboardIpadFreezeLayout) {
                    var targetBox = parentWin.__dashboardIpadTarget || findFilterBox();
                    var spacer = parentWin.__dashboardIpadSpacer || parentDoc.getElementById(SPACER_ID);
                    
                    if (targetBox && spacer && parentDoc.body.contains(spacer)) {
                        var currentHeight = Math.round(targetBox.getBoundingClientRect().height);
                        if (currentHeight > 0) {
                            /* 부팅/동결 중에는 applySpacerForBar가 출렁임을 흡수 */
                            applySpacerForBar(targetBox, currentHeight, false);
                        }
                    }
                    
                    var now = Date.now();
                    if (!parentWin.__dashboardIpadLastWidthSync || now - parentWin.__dashboardIpadLastWidthSync >= 800) {
                        parentWin.__dashboardIpadLastWidthSync = now;
                        if (!isIpadFilterLocked()) {
                            if (!targetBox || !parentDoc.body.contains(targetBox)) {
                                applyIpad0804Hack();
                                targetBox = parentWin.__dashboardIpadTarget;
                                spacer = parentWin.__dashboardIpadSpacer;
                            }
                            if (targetBox && spacer && parentDoc.body.contains(spacer)) {
                                ipadApplyBoxStyles(targetBox);
                            }
                        }
                    }
                }
                
                try {
                    var bar = parentDoc.getElementById('dashboard-ipad-h-tabs');
                    if (bar) {
                        var list = parentDoc.querySelector('.dashboard-ipad-hide-tabs');
                        if (list) {
                            var origTabs = list.querySelectorAll('[data-testid="stTab"], [role="tab"]');
                            var btns = bar.querySelectorAll('button');
                            if (origTabs.length === btns.length) {
                                for (var i = 0; i < origTabs.length; i++) {
                                    var on = origTabs[i].getAttribute('aria-selected') === 'true'
                                        || origTabs[i].hasAttribute('data-selected')
                                        || origTabs[i].getAttribute('data-selected') === 'true';
                                    if (on) btns[i].classList.add('dashboard-ipad-tab-on');
                                    else btns[i].classList.remove('dashboard-ipad-tab-on');
                                }
                            }
                        }
                    }
                } catch(eTabSync) {}

                parentWin.__dashboardIpadRaf = parentWin.requestAnimationFrame(syncIpadWidthLoop);
            }

            function unpinBadFixedShells() {
                /* tabpanel이 들어있는 노드를 fixed로 잡으면 스크롤·본문이 죽음 → 즉시 해제 */
                var nodes = parentDoc.querySelectorAll('.dashboard-tabs-shell-fixed');
                var i, el;
                for (i = 0; i < nodes.length; i++) {
                    el = nodes[i];
                    var isList = el.getAttribute && el.getAttribute('role') === 'tablist';
                    var hasPanel = false;
                    try { hasPanel = !!(el.querySelector && el.querySelector('[role="tabpanel"]')); } catch (eP) {}
                    if (isList && !hasPanel) continue;
                    try {
                        el.classList.remove('dashboard-tabs-shell-fixed');
                        el.style.removeProperty('position');
                        el.style.removeProperty('top');
                        el.style.removeProperty('left');
                        el.style.removeProperty('width');
                        el.style.removeProperty('max-width');
                        el.style.removeProperty('z-index');
                        el.style.removeProperty('height');
                        el.style.removeProperty('max-height');
                        el.style.removeProperty('overflow');
                        el.style.removeProperty('overflow-x');
                        el.style.removeProperty('overflow-y');
                        el.style.removeProperty('transform');
                    } catch (eU) {}
                }
                var host = findMainTabsHost();
                if (host) {
                    host.classList.remove('dashboard-tabs-shell-fixed');
                    host.style.removeProperty('position');
                    host.style.removeProperty('top');
                    host.style.removeProperty('left');
                    host.style.removeProperty('width');
                    host.style.removeProperty('max-width');
                    host.style.removeProperty('height');
                    host.style.removeProperty('max-height');
                    host.style.removeProperty('overflow');
                    host.style.removeProperty('overflow-x');
                    host.style.removeProperty('overflow-y');
                    var panels = host.querySelectorAll('[role="tabpanel"]');
                    for (i = 0; i < panels.length; i++) {
                        panels[i].classList.remove('dashboard-tabs-shell-fixed');
                        panels[i].style.removeProperty('position');
                        panels[i].style.removeProperty('top');
                        panels[i].style.removeProperty('left');
                        panels[i].style.removeProperty('width');
                        panels[i].style.removeProperty('height');
                        panels[i].style.removeProperty('max-height');
                        panels[i].style.setProperty('overflow', 'visible', 'important');
                    }
                }
                /* 스크롤 컨테이너가 막혀 있으면 복구 */
                try {
                    var app = parentDoc.querySelector('[data-testid="stAppViewContainer"]');
                    if (app) {
                        app.style.setProperty('overflow-y', 'auto', 'important');
                        app.style.setProperty('overflow-x', 'hidden', 'important');
                        app.style.setProperty('-webkit-overflow-scrolling', 'touch', 'important');
                    }
                } catch (eApp) {}
            }
            parentWin.__dashboardUnpinBadFixed = unpinBadFixedShells;
            function pinTabShell(shellOrList, topPx, leftPx, widthPx) {
                /* in-filter 모드: dual-fixed 대신 필터로 재장착 */
                try { fixDuplicateMainTabs(true); } catch (ePt) {}
                var filterBox = findFilterBox();
                var list = findMainTabList();
                if (filterBox && list && filterBox.contains(list)) {
                    return Math.max(36, Math.min(56, Math.round(list.getBoundingClientRect().height) || 46));
                }
                return 46;
            }
            function syncFixedBar() {
                cleanupOrphanStickyFilters();
                try { parentDoc.documentElement.classList.add('dashboard-tabs-unified'); } catch (eU3) {}
                try { fixDuplicateMainTabs(true); } catch (eSf) {}
                if (touchMode) {
                    if (isFilterDropdownOpen()) return;
                    applyIpad0804Hack();
                    try { keepExpandBtnAlive(); } catch (eKeepT) {}
                    return;
                }
                /* Mac: 필터 fixed. 사이드바 접힘/폭은 Streamlit 기본(분기사업분석 안정 시점). */
                try { keepExpandBtnAlive(); } catch (eKeep0) {}
                var filterBox = findFilterBox();
                if (!filterBox) {
                    parentWin.__dashTabRetry = (parentWin.__dashTabRetry || 0) + 1;
                    if (parentWin.__dashTabRetry < 40) scheduleSync(120);
                    return;
                }
                parentWin.__dashTabRetry = 0;
                var rectMac = getMainRect();
                if (!rectMac) {
                    var vwFallback = parentWin.innerWidth || 1200;
                    rectMac = { left: 16, width: Math.max(320, vwFallback - 32), top: 0, bottom: 0, height: 0 };
                }
                try { if (cloudMode) rectMac = cloudAvoidSidebarOverlap(rectMac); } catch (eCloudGeo) {}
                var topMac = getTopOffsetMac();
                /* 부팅 중 top/left/width 동결 — 좌표 재계산이 고정바를 두둑 흔듦 */
                var vwNow = parentWin.innerWidth || 0;
                var geoKey = Math.round(topMac) + ':' + Math.round(rectMac.left) + ':' + Math.round(rectMac.width);
                var frozen = parentWin.__dashboardStickyGeoFrozen;
                var bootGeo = Date.now() < (stickyBootTs + STICKY_BOOT_MS);
                var vwShift = !!(lastViewportW && Math.abs(vwNow - lastViewportW) > 8);
                if (bootGeo && frozen && !vwShift && lastGeoKey) {
                    if (Math.abs(frozen.top - topMac) < 10
                        && Math.abs(frozen.left - rectMac.left) < 12
                        && Math.abs(frozen.width - rectMac.width) < 16) {
                        topMac = frozen.top;
                        rectMac = {
                            left: frozen.left,
                            width: frozen.width,
                            top: rectMac.top || 0,
                            bottom: rectMac.bottom || 0,
                            height: rectMac.height || 0
                        };
                        geoKey = lastGeoKey;
                    }
                }
                filterBox.classList.add('dashboard-filter-sticky');
                filterBox.style.setProperty('position', 'fixed', 'important');
                filterBox.style.setProperty('top', topMac + 'px', 'important');
                filterBox.style.setProperty('left', rectMac.left + 'px', 'important');
                filterBox.style.setProperty('width', rectMac.width + 'px', 'important');
                filterBox.style.setProperty('max-width', rectMac.width + 'px', 'important');
                filterBox.style.setProperty('z-index', cloudMode ? '100' : '990', 'important');
                filterBox.style.setProperty('overflow', 'visible', 'important');
                /* 필터 fixed 슬롯만 접기(스페이서가 이 슬롯 안에 있으면 접지 않음) */
                try {
                    var slot = filterBox.closest('[data-testid="stElementContainer"]') || filterBox.parentElement;
                    var spChk = parentDoc.getElementById(SPACER_ID);
                    if (slot && slot !== filterBox && !(spChk && slot.contains(spChk))) {
                        slot.style.setProperty('height', '0', 'important');
                        slot.style.setProperty('min-height', '0', 'important');
                        slot.style.setProperty('max-height', '0', 'important');
                        slot.style.setProperty('margin', '0', 'important');
                        slot.style.setProperty('padding', '0', 'important');
                        slot.style.setProperty('overflow', 'visible', 'important');
                        slot.style.setProperty('border', 'none', 'important');
                    }
                } catch (eSlot) {}
                var tabList = findMainTabList();
                if (!tabList || !filterBox.contains(tabList)) {
                    try { fixDuplicateMainTabs(true); } catch (eRm) {}
                    tabList = findMainTabList();
                }
                var mountedOk = !!(tabList && filterBox.contains(tabList));
                if (mountedOk) filterBox.classList.add('dashboard-filter-sticky-with-tabs');
                else filterBox.classList.remove('dashboard-filter-sticky-with-tabs');
                parentWin.__dashboardTabsUnifiedOk = mountedOk;
                markTabsPinned(mountedOk);
                var filterH = Math.max(48, Math.round(filterBox.getBoundingClientRect().height) || 0);
                publishBarGeometry(topMac, rectMac.left, rectMac.width, filterH);
                syncTopShield(topMac, rectMac);
                /* 로컬·Cloud 공통: 실측 스페이서 + 본문 틈 실측 제거 */
                applySpacerForBar(filterBox, filterH, false);
                try { snapContentToBar(filterBox); } catch (eSnapM) {}
                try { healBlankTopGap(filterBox); } catch (eHealM) {}
                if (mountedOk) {
                    parentWin.__dashboardStickyGeoFrozen = {
                        top: topMac, left: rectMac.left, width: rectMac.width
                    };
                    lastGeoKey = geoKey;
                }
                try { bindDashboardFilterTextInputs(); } catch (eBindMac) {}
                try { ensureCloudStickyTabsNative(filterBox); } catch (eCloudMac) {}
            }
            
            function mutationTouchesMainTabs(mutations) {
                function check(node) {
                    if (!node || node.nodeType !== 1) return false;
                    try {
                        if (node.id === 'sticky-marker' || node.id === SPACER_ID) return true;
                        if (node.getAttribute && node.getAttribute('data-testid') === 'stTabs') return true;
                        if (node.getAttribute && node.getAttribute('role') === 'tablist') return isMainTabList(node);
                        if (node.querySelector) {
                            if (node.querySelector('#sticky-marker')) return true;
                            var tl = node.querySelector('div[role="tablist"]');
                            if (tl && isMainTabList(tl)) return true;
                        }
                    } catch (eC) {}
                    return false;
                }
                for (var m = 0; m < mutations.length; m++) {
                    var rec = mutations[m];
                    if (check(rec.target)) return true;
                    var a, r;
                    for (a = 0; a < rec.addedNodes.length; a++) if (check(rec.addedNodes[a])) return true;
                    for (r = 0; r < rec.removedNodes.length; r++) if (check(rec.removedNodes[r])) return true;
                }
                return false;
            }
            function scheduleSync(ms) {
                try {
                    cleanupOrphanStickyFilters();
                    var all = collectMainTabLists();
                    var fb0 = findFilterBox();
                    var unhealthy = !isTabMountHealthy(fb0, all);
                    if (touchMode && unhealthy) {
                        parentWin.__dashboardIpadFreezeLayout = false;
                    }
                    if (touchMode && !unhealthy && (parentWin.__dashboardIpadFreezeLayout || isIpadFilterLocked())) return;
                    if (all.length > 1 || unhealthy) {
                        fixDuplicateMainTabs(true);
                        all = collectMainTabLists();
                        /* 비건강이면 딜레이 전에 즉시 한 번 더 맞춤 — Cloud 분리바 플리커 차단 */
                        if (!parentWin.__dashStickySyncing) {
                            parentWin.__dashStickySyncing = true;
                            try { syncFixedBar(); } catch (eImm) {}
                            parentWin.__dashStickySyncing = false;
                        }
                    } else {
                        fixDuplicateMainTabs(false);
                    }
                    try { ensureTabsNeverInvisible(); } catch (eVis) {}
                    if (!touchMode) {
                        var fb = findFilterBox();
                        all = collectMainTabLists();
                        var tl = findMainTabList();
                        /* 필터만 fixed이고 탭줄 unified-list가 빠지면 분리바로 보임 → 재고정 필수 */
                        if (isTabMountHealthy(fb, all) && isElementFixed(fb)
                            && tl && fb.contains(tl) && !isFilterDropdownOpen()) {
                            var hNow = fb ? computeBarHeight(fb.offsetHeight || 0) : lastH;
                            if (lastH > 0 && Math.abs(hNow - lastH) <= 3) {
                                try { ensureCloudStickyTabsNative(fb); } catch (eCt) {}
                                return;
                            }
                        }
                    }
                } catch (eFix) {}
                if (isFilterDropdownOpen() && collectMainTabLists().length <= 1) return;
                if (syncTimer) clearTimeout(syncTimer);
                var delay = ms || 40;
                var stillBad = false;
                try { stillBad = !isTabMountHealthy(findFilterBox(), collectMainTabLists()); } catch (eBad) {}
                /* Cloud 로딩 중 remount면 즉시 syncFixedBar — 분리바 플리커 차단 */
                if (stillBad && !parentWin.__dashStickySyncing) {
                    parentWin.__dashStickySyncing = true;
                    try { syncFixedBar(); } catch (eImm2) {}
                    parentWin.__dashStickySyncing = false;
                }
                if (cloudMode) delay = Math.max(delay, stillBad ? 24 : 60);
                else delay = Math.max(delay, touchMode ? 350 : 80);
                syncTimer = setTimeout(syncFixedBar, delay);
            }

            if (touchMode) {
                parentDoc.documentElement.classList.add('dashboard-touch-mode');
                try { injectIpadChromeCss(); } catch (eCh0) {}
                try { ensureIpadChromeVisible(); } catch (eCh1) {}
                
                parentDoc.addEventListener('focusin', function(e) {
                    if (e.target.tagName === 'INPUT' || e.target.tagName === 'SELECT') {
                        setTimeout(function() {
                            var box = findFilterBox();
                            if(box) {
                                box.style.setProperty('transform', 'translate3d(0,0,0)', 'important');
                                /* [중요 패치 2] iOS 키보드 입력을 튕겨내던 scrollTo 강제고정 삭제 (자연스러운 스크롤 허용) */
                            }
                        }, 100);
                    }
                }, true);

                try {
                    try { parentDoc.cookie = 'dashboard_touch=1; path=/; max-age=31536000; SameSite=Lax'; } catch (eCk) {}
                    if (!parentWin.__dashboardTouchUiSynced) {
                        parentWin.__dashboardTouchUiSynced = true;
                        var tu = new URL(parentWin.location.href);
                        if (tu.searchParams.get('touch_ui') !== '1') {
                            tu.searchParams.set('touch_ui', '1');
                            try { parentWin.history.replaceState(null, '', tu.toString()); } catch (eHs) {}
                        }
                    }
                } catch (eTu) {}
                
                var boot = 0;
                parentWin.__dashboardStickyBootInterval = setInterval(function() {
                    if (!isIpadFilterLocked() && !isFilterDropdownOpen()) applyIpad0804Hack();
                    boot++;
                    if (boot > 40) {
                        clearInterval(parentWin.__dashboardStickyBootInterval);
                        parentWin.__dashboardStickyBootInterval = null;
                    }
                }, 200);
                
                parentWin.__dashboardStickyTouchInterval = setInterval(function() {
                    if (isIpadFilterLocked() || isFilterDropdownOpen()) return;
                    var box = findFilterBox();
                    var all = collectMainTabLists();
                    if (!isTabMountHealthy(box, all)) {
                        parentWin.__dashboardIpadFreezeLayout = false;
                        try { fixDuplicateMainTabs(true); } catch (eHt) {}
                        applyIpad0804Hack();
                        return;
                    }
                    if (!parentWin.__dashboardIpadFreezeLayout) applyIpad0804Hack();
                }, 5000);
                
                var observer = new MutationObserver(function() {
                    if (isIpadFilterLocked() || isFilterDropdownOpen()) return;
                    var box = findFilterBox();
                    if (!box) return;
                    var all = collectMainTabLists();
                    /* heavy 탭 로드로 탭줄이 고정바 밖으로 빠지면 무조건 재장착 */
                    if (!isTabMountHealthy(box, all)) {
                        parentWin.__dashboardIpadFreezeLayout = false;
                        scheduleSync(40);
                        return;
                    }
                    if (box.style.position === 'fixed') return;
                    parentWin.__dashboardIpadFreezeLayout = false;
                    ipadPinFilterBox();
                });
                observer.observe(parentDoc.body, { childList: true, subtree: true });
                parentWin.__dashboardStickyObserver = observer;
                parentWin.__dashboardIpadScheduleSync = scheduleSync;
                parentWin.__dashboardFixDuplicateTabs = fixDuplicateMainTabs;
                parentWin.__dashboardStickyTouchReady = STICKY_SCRIPT_VER_IPAD;
                
                try {
                    var appScroll = parentDoc.querySelector('[data-testid="stAppViewContainer"]');
                    if (appScroll) {
                        appScroll.addEventListener('scroll', markIpadScrolling, { passive: true, capture: true });
                    }
                    parentDoc.addEventListener('scroll', markIpadScrolling, { passive: true, capture: true });
                    parentWin.addEventListener('scroll', markIpadScrolling, { passive: true, capture: true });
                    parentDoc.addEventListener('touchmove', markIpadScrolling, { passive: true, capture: true });
                } catch (eScr) {}
                parentDoc.addEventListener('pointerdown', function(e) {
                    try {
                        var t = e.target;
                        if (!t || !t.closest) return;
                        if (t.closest('[data-testid="stMultiSelect"]') ||
                            t.closest('[data-testid="stSelectbox"]') ||
                            t.closest('[data-baseweb="select"]') ||
                            t.closest('[data-baseweb="popover"]') ||
                            t.closest('[data-baseweb="menu"]') ||
                            t.closest('[data-testid="stSelectboxVirtualDropdown"]') ||
                            t.closest('ul[role="listbox"]')) {
                            lockIpadFilter(12000);
                        }
                    } catch (ePd) {}
                }, true);
                parentDoc.addEventListener('focusin', function(e) {
                    try {
                        var t = e.target;
                        if (!t || !t.closest) return;
                        if (t.closest('[data-testid="stMultiSelect"]') ||
                            t.closest('[data-testid="stSelectbox"]') ||
                            t.closest('[data-baseweb="select"]')) {
                            lockIpadFilter(12000);
                        }
                    } catch (eFi2) {}
                }, true);
                parentDoc.addEventListener('click', function(e) {
                    var tabEl = null;
                    var sideEl = false;
                    try {
                        tabEl = e.target && e.target.closest ? e.target.closest('[role="tab"]') : null;
                        sideEl = !!(e.target && e.target.closest && (
                            e.target.closest('[data-testid="collapsedControl"]') ||
                            e.target.closest('[data-testid="stSidebar"]')
                        ));
                    } catch (eHit) {}
                    if (!tabEl && !sideEl) return;
                    if (tabEl && !sideEl) {
                        try {
                            var fbTab = findFilterBox();
                            var allTab = collectMainTabLists();
                            if (isTabMountHealthy(fbTab, allTab) && fbTab && isElementFixed(fbTab)) return;
                        } catch (eTabOk) {}
                    }
                    scheduleSync(80);
                    scheduleSync(400);
                }, true);
                parentWin.addEventListener('resize', function() {
                    if (isIpadFilterLocked()) return;
                    scheduleSync(80);
                }, { passive: true });
                
                parentWin.addEventListener('orientationchange', function() {
                    parentWin.__dashboardIpadFreezeLayout = false;
                    parentWin.__dashboardIpadSpacerH = 0;
                    spacerFrozenH = 0;
                    spacerFreezeUntil = 0;
                    lastH = 0;
                    try { parentWin.__dashboardIpadLastWidthSync = 0; } catch (eLw) {}
                    try {
                        if (!parentWin.__dashboardIpadRaf) syncIpadWidthLoop();
                    } catch (eRaf2) {}

                    var delays = [50, 150, 300, 500, 900];
                    delays.forEach(function(ms) {
                        setTimeout(function() {
                            try {
                                parentWin.__dashboardIpadFreezeLayout = false;
                                fixDuplicateMainTabs(true);
                                var box = findFilterBox();
                                if (box) {
                                    try { ensureCloudStickyTabsNative(box); } catch (eNt) {}
                                    ipadApplyBoxStyles(box);
                                    var h = Math.round(box.getBoundingClientRect().height);
                                    if (h > 0) applySpacerForBar(box, h, true);
                                    box.style.setProperty('transform', 'translate3d(0,0,0)', 'important');
                                }
                            } catch (eOr) {}
                        }, ms);
                    });

                    scheduleSync(120);
                    scheduleSync(450);
                }, { passive: true });
                /* visualViewport: 가로/세로 전환만 재측정.
                   Safari 주소창 접힘(높이만 변함)은 스크롤마다 resize가 나와 고정바가 떨림. */
                if (parentWin.visualViewport && !parentWin.__dashboardIpadVvBound) {
                    parentWin.__dashboardIpadVvBound = true;
                    try {
                        parentWin.__dashboardIpadVvW = parentWin.visualViewport.width || 0;
                    } catch (eVw0) { parentWin.__dashboardIpadVvW = 0; }
                    parentWin.visualViewport.addEventListener('resize', function() {
                        if (isIpadFilterLocked()) return;
                        var w = 0;
                        try { w = parentWin.visualViewport.width || 0; } catch (eVw) {}
                        var prev = parentWin.__dashboardIpadVvW || 0;
                        parentWin.__dashboardIpadVvW = w;
                        if (prev && Math.abs(w - prev) < 24) return;
                        parentWin.__dashboardIpadFreezeLayout = false;
                        try {
                            if (!parentWin.__dashboardIpadRaf) syncIpadWidthLoop();
                        } catch (eRaf) {}
                        scheduleSync(80);
                        scheduleSync(280);
                    }, { passive: true });
                }
                applyIpad0804Hack();
                syncIpadWidthLoop(); 
            } else {
                /* Mac 전용 오리지널 환경 유지 (무손실 복원) */
                var pollCount = 0;
    parentWin.__dashboardStickyBootInterval = setInterval(function() {
                    if (!isFilterDropdownOpen()) {
                        syncFixedBar();
                        try { healBlankTopGap(findFilterBox()); } catch (eHealBoot) {}
                    }
                    pollCount++;
                    if (pollCount > 18) {
                        clearInterval(parentWin.__dashboardStickyBootInterval);
                        parentWin.__dashboardStickyBootInterval = null;
                    }
                }, 140);
                var observer = new MutationObserver(function(mutations) {
                    var fb = findFilterBox();
                    var all = collectMainTabLists();
                    var tl = findMainTabList();
                    var unhealthy = !isTabMountHealthy(fb, all);
                    var tabsTouched = mutationTouchesMainTabs(mutations);
                    /* 탭 DOM이 바뀌면 unified-list가 날아가므로 무조건 재고정 */
                    if (!unhealthy && !tabsTouched) return;
                    if (all.length > 1 || unhealthy || tabsTouched) {
                        try { fixDuplicateMainTabs(true); } catch (eObs) {}
                    }
                    if (unhealthy || tabsTouched) {
                        if (!parentWin.__dashStickySyncing) {
                            parentWin.__dashStickySyncing = true;
                            try { syncFixedBar(); } catch (eObsSync) {}
                            parentWin.__dashStickySyncing = false;
                        }
                        scheduleSync(cloudMode ? 24 : 40);
                    } else {
                        scheduleSync(160);
                    }
                });
                observer.observe(parentDoc.body, {
                    childList: true,
                    subtree: true
                });
                parentWin.__dashboardStickyObserver = observer;
                parentWin.__dashboardMacScheduleSync = scheduleSync;
                parentWin.__dashboardFixDuplicateTabs = fixDuplicateMainTabs;
                parentWin.__dashboardStickyMacReady = STICKY_SCRIPT_VER_MAC;
                try {
                    parentDoc.documentElement.setAttribute('data-dash-sticky-ver', String(STICKY_SCRIPT_VER_MAC));
                } catch (eVer2) {}
                parentWin.addEventListener('resize', function() { scheduleSync(120); }, { passive: true });
                parentWin.addEventListener('pageshow', function() { scheduleSync(120); }, { passive: true });
                if (parentWin.visualViewport) {
                    parentWin.visualViewport.addEventListener('resize', function() { scheduleSync(100); }, { passive: true });
                }
                parentDoc.addEventListener('click', function(e) {
                    try { ensureSidebarToggleLive(); } catch (eSbC) {}
                    try { keepExpandBtnAlive(); } catch (eKeep) {}
                    var tabEl = null;
                    var sideEl = false;
                    try {
                        tabEl = e.target && e.target.closest ? e.target.closest('[role="tab"]') : null;
                        sideEl = !!(e.target && e.target.closest && (
                            e.target.closest('[data-testid="collapsedControl"]') ||
                            e.target.closest('[data-testid="stExpandSidebarButton"]') ||
                            e.target.closest('[data-testid="stSidebarCollapsedControl"]') ||
                            e.target.closest('[data-testid="stSidebar"] button')
                        ));
                    } catch (eHit) {}
                    if (!tabEl && !sideEl) return;
                    /* 탭만 옮길 때는 고정바가 이미 붙어 있으면 DOM을 다시 끼우지 않는다 */
                    if (tabEl && !sideEl) {
                        try {
                            var fbTab = findFilterBox();
                            var allTab = collectMainTabLists();
                            if (isTabMountHealthy(fbTab, allTab) && fbTab && isElementFixed(fbTab)) return;
                        } catch (eTabOk) {}
                    }
                    try {
                        parentWin.__dashboardStickyGeoFrozen = null;
                        lastGeoKey = '';
                    } catch (eClr) {}
                    scheduleSync(sideEl ? 80 : 40);
                    if (sideEl) {
                        scheduleSync(220);
                        scheduleSync(500);
                    }
                }, true);
                try {
                    if (parentWin.__dashboardCollapseWatch) {
                        clearInterval(parentWin.__dashboardCollapseWatch);
                        parentWin.__dashboardCollapseWatch = null;
                    }
                } catch (eCw0) {}
                try {
                    if (parentWin.__dashboardSidebarAriaObs) {
                        parentWin.__dashboardSidebarAriaObs.disconnect();
                        parentWin.__dashboardSidebarAriaObs = null;
                    }
                } catch (eAriaClr) {}
                var sidebar = parentDoc.querySelector('[data-testid="stSidebar"]');
                if (sidebar) {
                    sidebar.addEventListener('transitionend', function() { scheduleSync(100); });
                }
                /* Cloud/로딩: 건강할 때는 스킵 — 주기 sync가 스페이서 높이를 두둑 흔들림 */
                parentWin.__dashboardStickyTouchInterval = setInterval(function() {
                    if (isFilterDropdownOpen()) return;
                    try { unpinBadFixedShells(); } catch (eUn) {}
                    try { keepExpandBtnAlive(); } catch (eKeepI) {}
                    var fb = findFilterBox();
                    var all = collectMainTabLists();
                    var healthy = false;
                    try { healthy = isTabMountHealthy(fb, all); } catch (eHt) {}
                    if (!healthy) {
                        try { fixDuplicateMainTabs(true); } catch (eMacHt) {}
                        syncFixedBar();
                        return;
                    }
                    if (fb && !isElementFixed(fb)) {
                        syncFixedBar();
                    }
                    try { ensureSidebarToggleLive(); } catch (eSbMac) {}
                }, cloudMode ? 900 : 4000);
                /* Cloud 첫 로딩: 비건강/비고정일 때만 재장착 (건강 시 rAF 스로틀 완화) */
                if (cloudMode && !parentWin.__dashboardStickyGeoRaf) {
                    var geoUntil = Date.now() + 10000;
                    var geoLast = 0;
                    function geoTick() {
                        parentWin.__dashboardStickyGeoRaf = null;
                        try {
                            var nowG = Date.now();
                            var fbG = findFilterBox();
                            var allG = collectMainTabLists();
                            var badG = !isTabMountHealthy(fbG, allG);
                            var needFix = badG || (fbG && !isElementFixed(fbG));
                            var gap = needFix ? 120 : 320;
                            if (nowG - geoLast >= gap) {
                                geoLast = nowG;
                                parentDoc.documentElement.classList.add('dashboard-tabs-unified');
                                if (badG) {
                                    try { fixDuplicateMainTabs(true); } catch (eGt) {}
                                    if (!isFilterDropdownOpen()) {
                                        try { syncFixedBar(); } catch (eGs) {}
                                    }
                                } else if (fbG && !isElementFixed(fbG) && !isFilterDropdownOpen()) {
                                    syncFixedBar();
                                }
                            }
                        } catch (eGeoT) {}
                        if (Date.now() < geoUntil) {
                            parentWin.__dashboardStickyGeoRaf = parentWin.requestAnimationFrame(geoTick);
                        }
                    }
                    parentWin.__dashboardStickyGeoRaf = parentWin.requestAnimationFrame(geoTick);
                }
                syncFixedBar();
            }
        })();
        </script>
        """.replace("__CLOUD_STICKY_MODE__", _cloud_sticky_js).replace(
            "__PY_STICKY_INJECT_VER__", str(_sticky_py_ver)
        ),
        height=0,
        width=0,
    )
# ----------------------------------------------------
# 날짜 유지용 로컬 캐시 함수 (7, 8번 탭 전용)
# ----------------------------------------------------
TAB7_DATE_FILE = os.path.join(CACHE_DIR, "tab7_date.txt")
TAB8_DATE_FILE = os.path.join(CACHE_DIR, "tab8_date.txt")
PROFIT_CACHE_FILE = os.path.join(CACHE_DIR, "profitability.json")
# 수익성분석.xlsx 기본값 (한국메티슨 시트 함수 그대로 이식)
PROFIT_DEFAULTS = {
    "project_name": "한국메티슨",
    "tank_gas": "질소",
    "tank_capacity_mode": "liters",  # liters | kg
    "tank_liters": 123763.0,  # 내용적 L (100000kg ÷ 0.808 ≈)
    "tank_spec": 100000.0,  # kg (환산값 또는 직접입력)
    "hourly_usage_mode": "kg",  # nm3 | kg
    "hourly_usage_kg": 50.0,  # 시간당 사용량 kg/h
    "hourly_usage_nm3": 39.98,  # 시간당 루베 Nm³/h (질소 50kg×0.7996)
    "operating_hours": 8.0,   # 일 가동시간 h
    "operating_days_per_month": 22.0,  # 월 가동일수 (일사용×가동일 = 월사용)
    "auto_monthly_from_cycle": False,  # 사용주기→월평균 공급량 자동반영
    "tank_price": 350_000_000.0,
    "monthly_usage_kg": 400_000.0,
    "vaporizer_capacity": 1500.0,
    "vaporizer_qty_note": "* 2ea",
    "vaporizer_price": 31_500_000.0,
    "construction_cost": 190_000_000.0,
    "purchase_unit": 120.0,
    "logistics_unit": 20.0,
    "supply_unit": 210.0,
    "interest_rate": 0.05,
    "mgmt_rate": 0.145,
    "depreciation_months": 120.0,
    "equipment_rent": 0.0,
    "rent_count": 0.0,
    "logi_km": 70.0,
    "logi_fuel_price": 1400.0,
    "logi_efficiency": 2.5,
    "logi_toll": 0.0,
    "logi_roundtrips": 10.0,
    "logi_supply_kg": 20_000.0,
    "logi_origin": "경기도 화성시 마도면 쌍송리 신일가스",
    "logi_dest": "",
}
def load_profit_inputs():
    """수익성분석 입력값 로드 (없으면 엑셀 기본값)."""
    data = dict(PROFIT_DEFAULTS)
    if os.path.exists(PROFIT_CACHE_FILE):
        try:
            with open(PROFIT_CACHE_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
            if isinstance(saved, dict):
                data.update({k: saved[k] for k in PROFIT_DEFAULTS if k in saved})
        except Exception:
            pass
    return data
def save_profit_inputs(data):
    try:
        with open(PROFIT_CACHE_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False
def compute_profitability(p):
    """엑셀 수익성분석 함수 동일 적용.
    C10=C11*12, C20=C9+C16+C18, C27=C26-(C24+C25),
    C30=H36*0.145, C35=F35*H35, C36=F36/120, H36=C11*C26,
    C37=F37*H37/12, C38=F38-H38-C30, C39=C38*3+(F39*H39),
    P18=(J18*K18/L18+M18)*N18/O18
    """
    monthly_usage = float(p.get("monthly_usage_kg") or 0)
    tank_price = float(p.get("tank_price") or 0)
    vap_price = float(p.get("vaporizer_price") or 0)
    const_cost = float(p.get("construction_cost") or 0)
    purchase = float(p.get("purchase_unit") or 0)
    logistics = float(p.get("logistics_unit") or 0)
    supply = float(p.get("supply_unit") or 0)
    rate = float(p.get("interest_rate") or 0)
    mgmt_rate = float(p.get("mgmt_rate") or 0)
    dep_m = float(p.get("depreciation_months") or 120) or 120.0
    rent = float(p.get("equipment_rent") or 0)
    rent_n = float(p.get("rent_count") or 0)
    yearly_usage = monthly_usage * 12  # C10
    total_invest = tank_price + vap_price + const_cost  # C20
    margin_kg = supply - (purchase + logistics)  # C27
    monthly_sales = monthly_usage * supply  # H36
    monthly_gross = monthly_usage * margin_kg  # C35
    depreciation = total_invest / dep_m  # C36
    finance = total_invest * rate / 12  # C37
    mgmt = monthly_sales * mgmt_rate  # C30
    invest_cost = depreciation + finance  # H38
    monthly_profit = monthly_gross - invest_cost - mgmt  # C38
    three_month = monthly_profit * 3 + (rent * rent_n)  # C39
    eff = float(p.get("logi_efficiency") or 0) or 1.0
    supply_kg = float(p.get("logi_supply_kg") or 0) or 1.0
    logi_per_kg = (
        (float(p.get("logi_km") or 0) * float(p.get("logi_fuel_price") or 0) / eff
         + float(p.get("logi_toll") or 0))
        * float(p.get("logi_roundtrips") or 0)
        / supply_kg
    )  # P18
    return {
        "yearly_usage": yearly_usage,
        "total_invest": total_invest,
        "margin_kg": margin_kg,
        "monthly_sales": monthly_sales,
        "monthly_gross": monthly_gross,
        "depreciation": depreciation,
        "finance": finance,
        "mgmt": mgmt,
        "invest_cost": invest_cost,
        "monthly_profit": monthly_profit,
        "three_month": three_month,
        "logi_per_kg": logi_per_kg,
    }
@st.cache_data(show_spinner=False, max_entries=8)
def _cached_profitability_report_excel(p_json, r_json, route_json, diesel_json):
    """동일 입력 반복 시 엑셀 재생성 생략 (Tab9 입력 체감 속도)."""
    return build_profitability_report_excel(
        json.loads(p_json),
        json.loads(r_json),
        route_info=json.loads(route_json),
        diesel_info=json.loads(diesel_json),
    )
def build_profitability_report_excel(p, r, route_info=None, diesel_info=None):
    """스크린샷형 수익성 분석 보고서 엑셀(bytes). Tab9 전용."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "수익성분석"
    # 열 폭 (보고서 가독성)
    for col, w in enumerate([3, 38, 28, 28, 28, 3], start=1):
        ws.column_dimensions[get_column_letter(col)].width = w

    thin = Border(
        left=Side(style="thin", color="94A3B8"),
        right=Side(style="thin", color="94A3B8"),
        top=Side(style="thin", color="94A3B8"),
        bottom=Side(style="thin", color="94A3B8"),
    )
    dash = Border(
        left=Side(style="dashed", color="94A3B8"),
        right=Side(style="dashed", color="94A3B8"),
        top=Side(style="dashed", color="94A3B8"),
        bottom=Side(style="dashed", color="94A3B8"),
    )
    title_fill = PatternFill("solid", fgColor="F1F5F9")
    green_fill = PatternFill("solid", fgColor="DCFCE7")
    note_font = Font(name="맑은 고딕", size=8, color="64748B")
    body_font = Font(name="맑은 고딕", size=11, color="0F172A")
    bold_font = Font(name="맑은 고딕", size=11, bold=True, color="0F172A")
    head_font = Font(name="맑은 고딕", size=12, bold=True, color="0F172A")
    title_font = Font(name="맑은 고딕", size=16, bold=True, color="0F172A")
    green_font = Font(name="맑은 고딕", size=9, bold=True, color="166534")
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def _won(v):
        try:
            return f"{float(v):,.0f}"
        except Exception:
            return "0"

    def _num(v, d=1):
        try:
            return f"{float(v):,.{d}f}"
        except Exception:
            return "0"

    def put(row, col, text, font=None, align=None, fill=None, border=None, merge_to=None):
        cell = ws.cell(row=row, column=col, value=text)
        cell.font = font or body_font
        cell.alignment = align or left_align
        if fill:
            cell.fill = fill
        if border:
            cell.border = border
        if merge_to:
            ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=merge_to)
            for c in range(col, merge_to + 1):
                ws.cell(row=row, column=c).border = border or Border()
                ws.cell(row=row, column=c).fill = fill or PatternFill()
                ws.cell(row=row, column=c).alignment = align or left_align
        return cell

    name = str(p.get("project_name") or "프로젝트")
    dep_m = float(p.get("depreciation_months") or 120) or 120.0
    dep_years = dep_m / 12.0
    rate = float(p.get("interest_rate") or 0)
    mgmt_rate = float(p.get("mgmt_rate") or 0)
    route_info = route_info or {}
    diesel_info = diesel_info or {}

    # 1) 제목
    put(2, 2, "수익성 분석", font=title_font, align=center, fill=title_fill, border=thin, merge_to=5)
    ws.row_dimensions[2].height = 32

    # 2) 보고 헤더
    put(4, 2, f"◆ [{name}] 투자대비 수익성 분석 보고", font=head_font, merge_to=5)
    put(
        5, 2,
        f"TANK: {p.get('tank_gas','')} {float(p.get('tank_liters') or 0):,.0f} L → "
        f"{parse_tank_capacity_kg(p.get('tank_spec')):,.0f} kg · 기화기 {float(p.get('vaporizer_capacity') or 0):,.0f} Nm3/hr "
        f"{p.get('vaporizer_qty_note','')} · 년 사용량(자동) {_won(r['yearly_usage'])} kg",
        font=note_font, merge_to=5,
    )

    # 3) 장비 투자비
    row = 7
    put(row, 2, "○ 장비 투자비", font=bold_font, merge_to=5)
    row = 8
    _xlsx_kg = parse_tank_capacity_kg(p.get("tank_spec"))
    _xlsx_gas = str(p.get("tank_gas") or "질소")
    _xlsx_nm3 = tank_kg_to_nm3(_xlsx_kg, _xlsx_gas)
    put(
        row, 2,
        f"1. TANK 구매 : {_xlsx_gas} {float(p.get('tank_liters') or 0):,.0f} L "
        f"→ {_xlsx_kg:,.0f} kg · 기체환산 {_xlsx_nm3:,.1f} Nm³",
        font=body_font, merge_to=5,
    )
    row = 9
    put(row, 2, f"   구입가: {_won(p.get('tank_price'))} 원", font=body_font)
    put(row, 3, f"년 사용량: {_won(r['yearly_usage'])} kg", font=body_font)
    put(row, 4, f"월평균 공급량: {_won(p.get('monthly_usage_kg'))} kg", font=body_font)
    row = 10
    put(row, 2, f"2. 기화기 구매 : {float(p.get('vaporizer_capacity') or 0):,.0f} Nm3/hr {p.get('vaporizer_qty_note','')}", font=body_font, merge_to=5)
    row = 11
    put(row, 2, f"   구입가: {_won(p.get('vaporizer_price'))} 원", font=body_font, merge_to=5)
    row = 12
    put(row, 2, f"3. 공사비용: {_won(p.get('construction_cost'))} 원", font=body_font, merge_to=5)
    row = 13
    put(row, 2, f"총 투자금액: {_won(r['total_invest'])} 원", font=bold_font, merge_to=5)
    row = 14
    put(row, 2, "합계 = TANK + 기화기 + 공사비용", font=note_font, merge_to=5)

    # 4) 단가
    row = 16
    put(row, 2, "○ 단가", font=bold_font, merge_to=5)
    row = 17
    put(row, 2, f"1. 매입단가: {_num(p.get('purchase_unit'), 1)} 원/kg", font=body_font, merge_to=3)
    put(row, 4, f"2. 물류비: {_num(p.get('logistics_unit'), 2)} 원/kg", font=body_font, merge_to=5)
    row = 18
    put(row, 2, f"3. 공급단가: {_num(p.get('supply_unit'), 1)} 원/kg", font=body_font, merge_to=3)
    put(row, 4, f"4. 매출이익: {_num(r['margin_kg'], 1)} 원/kg", font=body_font, merge_to=5)
    row = 19
    put(row, 2, "매출이익 = 공급단가 − (매입단가 + 물류비)", font=note_font, merge_to=5)

    # 5) 일반관리비
    row = 21
    put(row, 2, "○ 일반관리비", font=bold_font)
    put(row, 3, f"{_won(r['mgmt'])} 원/월", font=bold_font)
    put(row, 4, f"(월 매출 {mgmt_rate*100:.1f}%)", font=note_font, merge_to=5)
    row = 22
    put(row, 2, "일반관리비 = 월매출 × 관리비율  ·  월매출 = 월평균공급량 × 공급단가", font=note_font, merge_to=5)

    # 6) 사용량 대비 영업이익 표
    row = 24
    put(row, 2, "○ 사용량 대비 영업이익", font=bold_font, merge_to=5)
    table = [
        [
            f"월평균 매출이익: {_won(r['monthly_gross'])} 원/월",
            f"월 사용량(kg): {_won(p.get('monthly_usage_kg'))}",
            f"매출마진: {_num(r['margin_kg'], 1)}",
        ],
        [
            "월사용량 × 매출이익",
            "프로젝트 월 평균 공급량",
            "공급 − (매입 + 물류)",
        ],
        [
            f"장비 감가상각비({dep_years:.0f}년): {_won(r['depreciation'])} 원/월",
            f"투자총액: {_won(r['total_invest'])}",
            f"월 매출: {_won(r['monthly_sales'])}",
        ],
        [
            f"투자합계 ÷ {dep_m:.0f}개월",
            "TANK+기화기+공사",
            "월사용량 × 공급단가",
        ],
        [
            f"금융비: {_won(r['finance'])} 원/월",
            f"원금: {_won(r['total_invest'])}",
            f"이자율: {rate*100:.1f}%",
        ],
        [
            "원금 × 이자율 ÷ 12",
            "총 투자금액",
            "입력 이자율",
        ],
        [
            f"월평균 이익금: {_won(r['monthly_profit'])} 원/월",
            f"투자비용: {_won(r['invest_cost'])}",
            f"일반관리비: {_won(r['mgmt'])}",
        ],
        [
            "매출이익 − 투자비용 − 관리비",
            "감가상각 + 금융비",
            f"월매출 × {mgmt_rate*100:.1f}%",
        ],
        [
            f"최근 3개월 매출 실이익: {_won(r['three_month'])} 원",
            f"장비 임대료: {_won(p.get('equipment_rent'))}",
            f"부가횟수: {_num(p.get('rent_count'), 0)}",
        ],
        [
            "월이익×3 + 임대료×횟수",
            "입력 임대료",
            "입력 부가횟수",
        ],
    ]
    t_row = 25
    for i, cells in enumerate(table):
        is_note = (i % 2 == 1)
        for j, text in enumerate(cells):
            c = put(
                t_row, 2 + j, text,
                font=note_font if is_note else body_font,
                border=dash,
                align=left_align,
            )
            if not is_note:
                c.font = bold_font if j == 0 and ("이익금" in text or "실이익" in text or "매출이익" in text) else body_font
        ws.row_dimensions[t_row].height = 18 if is_note else 22
        t_row += 1

    # 7) 물류비 계산 설명 (스크린샷 작은글씨 전부)
    t_row += 1
    put(t_row, 2, "○ 물류비 계산 상세 (20톤 벌크로리 · 경유)", font=bold_font, merge_to=5)
    t_row += 1
    put(
        t_row, 2,
        f"거리 { _num(p.get('logi_km'), 1) } km · 유류비 {_num(p.get('logi_fuel_price'), 2)} 원/L · "
        f"연비 {_num(p.get('logi_efficiency'), 1)} km/L · 통행료(편도·5종) {_won(p.get('logi_toll'))} 원 · "
        f"왕복 {_num(p.get('logi_roundtrips'), 0)} 회 · 월평균공급량 {_won(p.get('logi_supply_kg'))} kg",
        font=note_font, merge_to=5,
    )
    t_row += 1
    put(
        t_row, 2,
        f"물류비(원/kg) = ((거리 × 유류비 ÷ 연비) + 통행료) × 왕복 ÷ 월평균공급량  =  {_num(r['logi_per_kg'], 2)} 원/kg",
        font=note_font, merge_to=5,
    )
    t_row += 1
    _rt_xlsx = compute_roundtrips_from_tank(
        p.get("monthly_usage_kg"), p.get("tank_spec"), fill_ratio=0.8
    )
    put(
        t_row, 2,
        _rt_xlsx.get("message")
        or "왕복횟수 = ceil(월평균공급량 ÷ (탱크총용량kg × 80%))",
        font=note_font, merge_to=5,
    )
    t_row += 1
    route_msg = str(route_info.get("message") or "")
    if route_msg:
        put(t_row, 2, route_msg, font=green_font, fill=green_fill, border=thin, merge_to=5)
        ws.row_dimensions[t_row].height = 22
        t_row += 1
    o_lab = route_info.get("origin_label") or p.get("logi_origin") or ""
    d_lab = route_info.get("dest_label") or p.get("logi_dest") or ""
    if o_lab or d_lab:
        put(
            t_row, 2,
            f"출발: {o_lab}  →  도착: {d_lab}"
            + (f"  ·  {route_msg}" if route_msg else ""),
            font=note_font, merge_to=5,
        )
        t_row += 1
    if diesel_info.get("ok"):
        put(
            t_row, 2,
            f"경유 시장가 {_num(diesel_info.get('price'), 2)} 원/L  ·  "
            f"{diesel_info.get('source','')}  ·  기준일 {diesel_info.get('asof','')}  ·  "
            f"{diesel_info.get('month', datetime.date.today().strftime('%Y-%m'))} 자동반영",
            font=note_font, merge_to=5,
        )
        t_row += 1
    elif diesel_info.get("message"):
        put(t_row, 2, str(diesel_info.get("message")), font=note_font, merge_to=5)
        t_row += 1

    t_row += 1
    put(
        t_row, 2,
        "적용 함수: 년사용량=월×12 · 합계=탱크+기화기+공사 · 매출이익=공급−(매입+물류) · "
        "관리비=월매출×비율 · 감가=투자÷개월 · 금융=원금×이자÷12 · "
        "월이익=매출이익−(감가+금융)−관리비 · 3개월=월이익×3+(임대×횟수) · "
        "통행료=카카오1종×2.5(20톤벌크 5종)",
        font=note_font, merge_to=5,
    )
    t_row += 2
    put(t_row, 2, "1/1페이지", font=note_font, align=center, fill=title_fill, border=thin, merge_to=5)

    ws.print_title_rows = "1:2"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
def get_saved_date(file_path):
    if os.path.exists(file_path):
        try:
            with open(file_path, "r", encoding="utf-8") as f:
                return datetime.datetime.strptime(f.read().strip(), "%Y-%m-%d").date()
        except:
            pass
    return datetime.date.today()
def set_saved_date(file_path, date_val):
    with open(file_path, "w", encoding="utf-8") as f:
        f.write(date_val.strftime("%Y-%m-%d"))
# ==========================================
# ★ 탭 전체 적용 표 합계행 렌더링 유틸리티 (무손실 보존) ★
# ==========================================
def get_display_df_with_sum(df, sum_label="연간 합계", text_cols=None):
    if df is None or df.empty:
        return df
    disp = df.copy()
    text_cols = [c for c in (text_cols or []) if c in disp.columns]
    numeric_cols = [
        c for c in disp.select_dtypes(include=[np.number]).columns if c not in text_cols
    ]
    sum_row = {}
    for col in disp.columns:
        if col in text_cols:
            sum_row[col] = "총 합계"
        elif col in numeric_cols:
            sum_row[col] = disp[col].sum()
        else:
            sum_row[col] = ""
    sum_df = pd.DataFrame([sum_row], index=[sum_label])
    for col in text_cols:
        sum_df[col] = sum_df[col].astype(str)
    return pd.concat([disp, sum_df])
def style_with_sum(disp_df, fmt_str, cmap=None, subset_cols=None, axis=None):
    if disp_df.empty:
        return disp_df.style
    if subset_cols is None:
        subset_cols = list(disp_df.select_dtypes(include=[np.number]).columns)
    else:
        subset_cols = [c for c in subset_cols if c in disp_df.columns]
    grad_subset = pd.IndexSlice[disp_df.index[:-1], subset_cols]
    styled = disp_df.style
    if subset_cols:
        styled = styled.format(fmt_str, subset=subset_cols)
    if cmap and len(subset_cols):
        styled = styled.background_gradient(cmap=cmap, axis=axis, subset=grad_subset)
    styled = styled.apply(
        lambda s: ['font-weight: 800; background-color: #E2E8F0; color: #0F172A;'] * len(s),
        subset=pd.IndexSlice[disp_df.index[-1], :],
        axis=1,
    )
    return styled
def inject_top30_month_bridge():
    """iframe(월 헤더 클릭) → 부모 URL query 갱신 + iPad Top30 도넛 스택. sticky/맥 로직 분리."""
    components.html(
        """
        <script>
        (function () {
            var parentWin = window.parent;
            if (!parentWin) return;
            var parentDoc = parentWin.document;
            function isTouchPad() {
                try {
                    var ua = parentWin.navigator.userAgent || "";
                    var ios = /iPad|iPhone|iPod/.test(ua);
                    var ipadOs = parentWin.navigator.platform === "MacIntel" && parentWin.navigator.maxTouchPoints > 1;
                    return ios || ipadOs || parentDoc.documentElement.classList.contains("dashboard-touch-mode");
                } catch (e) { return false; }
            }
            /* iPad touch_ui: 세션당 1회 reload만. 맥에서 touch_ui 삭제 reload 금지(루프 방지) */
            try {
                var touch = isTouchPad();
                if (touch) {
                    try { parentDoc.cookie = "dashboard_touch=1; path=/; max-age=31536000; SameSite=Lax"; } catch (eCk2) {}
                }
                if (!parentWin.__dashboardTouchUiSynced) {
                    parentWin.__dashboardTouchUiSynced = true;
                    var url = new URL(parentWin.location.href);
                    var cur = url.searchParams.get("touch_ui");
                    if (touch && cur !== "1") {
                        url.searchParams.set("touch_ui", "1");
                        try { parentWin.history.replaceState(null, "", url.toString()); } catch (eHs2) {}
                        try {
                            /* 서버가 이미 터치로 그렸으면 재로드는 흰 화면만 만든다 */
                            if (!__SERVER_TOUCH__ && parentWin.sessionStorage.getItem("__dash_touch_boot") !== "1") {
                                parentWin.sessionStorage.setItem("__dash_touch_boot", "1");
                                parentWin.location.replace(url.toString());
                                return;
                            }
                        } catch (eSs2) {}
                    }
                }
            } catch (eSync) {}
            if (!parentWin.__dashboardTop30MonthBridge) {
                parentWin.__dashboardTop30MonthBridge = true;
                parentWin.addEventListener("message", function (e) {
                    try {
                        var d = e.data;
                        if (!d || d.type !== "dashboard-top30-month" || !d.month) return;
                        var url2 = new URL(parentWin.location.href);
                        url2.searchParams.set("top30_month", d.month);
                        parentWin.location.href = url2.toString();
                    } catch (err) {}
                });
            }
            /* iPad(touch-mode)만: Top30 표+도넛 행을 세로 100% 폭 — 맥은 즉시 return */
            function forceFullWidth(el) {
                if (!el || !el.style) return;
                el.style.setProperty("width", "100%", "important");
                el.style.setProperty("min-width", "100%", "important");
                el.style.setProperty("max-width", "100%", "important");
                el.style.setProperty("box-sizing", "border-box", "important");
                var portrait = false;
                try { portrait = !!parentWin.matchMedia("(orientation: portrait)").matches; } catch (ePor) {}
                if (portrait) {
                    el.style.setProperty("flex", "0 0 auto", "important");
                    el.style.setProperty("height", "auto", "important");
                    el.style.setProperty("min-height", "0", "important");
                    el.style.setProperty("justify-content", "flex-start", "important");
                } else {
                    el.style.setProperty("flex", "1 1 100%", "important");
                }
            }
            function applyTop30FullWidthRow(row) {
                row.classList.add("top30-touch-row");
                row.style.setProperty("display", "flex", "important");
                row.style.setProperty("flex-direction", "column", "important");
                row.style.setProperty("flex-wrap", "nowrap", "important");
                row.style.setProperty("align-items", "stretch", "important");
                row.style.setProperty("width", "100%", "important");
                row.style.setProperty("max-width", "100%", "important");
                Array.prototype.forEach.call(row.children, forceFullWidth);
                /* 직계(표|도넛) 칼럼만 — 중첩 칼럼에 min-width:100% 금지 */
                var topCols = row.querySelectorAll(':scope > [data-testid="column"], :scope > [data-testid="stColumn"], :scope > div > [data-testid="column"], :scope > div > [data-testid="stColumn"]');
                if (!topCols.length) {
                    topCols = [];
                    Array.prototype.forEach.call(row.children, function (ch) {
                        if (ch.matches && (ch.matches('[data-testid="column"]') || ch.matches('[data-testid="stColumn"]'))) {
                            topCols.push(ch);
                        } else if (ch.querySelector) {
                            var inner = ch.querySelector(':scope > [data-testid="column"], :scope > [data-testid="stColumn"]');
                            if (inner) topCols.push(inner);
                        }
                    });
                }
                Array.prototype.forEach.call(topCols, forceFullWidth);
                row.querySelectorAll("iframe").forEach(function (f) {
                    f.style.setProperty("width", "100%", "important");
                    f.style.setProperty("max-width", "100%", "important");
                    try { f.setAttribute("width", "100%"); } catch (e0) {}
                });
                var plots = row.querySelectorAll('[data-testid="stPlotlyChart"]');
                plots.forEach(function (p) {
                    p.style.setProperty("width", "100%", "important");
                    p.style.setProperty("min-height", "420px", "important");
                    p.style.setProperty("height", "420px", "important");
                });
                try { parentWin.dispatchEvent(new Event("resize")); } catch (e1) {}
                setTimeout(function () {
                    try { parentWin.dispatchEvent(new Event("resize")); } catch (e2) {}
                    plots.forEach(function (p) {
                        var ifr = p.querySelector("iframe");
                        if (!ifr) return;
                        try {
                            var pw = ifr.contentWindow;
                            if (pw && pw.Plotly) {
                                var gds = ifr.contentDocument.querySelectorAll(".js-plotly-plot");
                                for (var g = 0; g < gds.length; g++) {
                                    try { pw.Plotly.Plots.resize(gds[g]); } catch (e3) {}
                                }
                            }
                        } catch (e4) {}
                    });
                }, 250);
            }
            function stackTop30DonutRow() {
                try {
                    if (!isTouchPad()) return;
                    var flag = parentDoc.querySelector(".top30-section-flag");
                    if (!flag) return;
                    var scope = flag.closest('[data-testid="stVerticalBlock"]') || flag.parentElement;
                    if (!scope) return;
                    scope.classList.add("top30-touch-scope");
                    forceFullWidth(scope);
                    var rows = scope.querySelectorAll('[data-testid="stHorizontalBlock"]');
                    for (var i = 0; i < rows.length; i++) {
                        var row = rows[i];
                        var cols = row.querySelectorAll(':scope > [data-testid="column"], :scope > [data-testid="stColumn"], :scope > div > [data-testid="column"], :scope > div > [data-testid="stColumn"]');
                        if (!cols.length) {
                            cols = row.querySelectorAll('[data-testid="column"], [data-testid="stColumn"]');
                        }
                        /* 표|도넛(플롯 포함) 행만 풀폭 — 월 버튼 12칸 행은 제외 */
                        if (cols.length === 12) continue;
                        var hasPlot = !!row.querySelector('[data-testid="stPlotlyChart"]');
                        if (hasPlot) {
                            applyTop30FullWidthRow(row);
                        }
                    }
                } catch (err) {}
            }
            stackTop30DonutRow();
            if (!parentWin.__dashboardTop30StackTimer) {
                parentWin.__dashboardTop30StackTimer = parentWin.setInterval(stackTop30DonutRow, 600);
            }
        })();
        </script>
        """.replace("__SERVER_TOUCH__", "true" if is_touch_ui() else "false"),
        height=0,
    )
def is_touch_ui():
    """iPad UI 분기. query touch_ui / cookie / UA / session. 맥 데스크톱은 False."""
    try:
        if st.session_state.get("force_touch_ui") is True:
            return True
        v = st.query_params.get("touch_ui", "")
        if isinstance(v, list):
            v = v[0] if v else ""
        if str(v) == "1":
            st.session_state["force_touch_ui"] = True
            return True
    except Exception:
        pass
    try:
        cookies = getattr(st.context, "cookies", None)
        if cookies is not None and str(cookies.get("dashboard_touch", "")) == "1":
            st.session_state["force_touch_ui"] = True
            return True
    except Exception:
        pass
    # Safari iPad는 쿠키/query 전에 UA로도 인식 (로딩 분기·감사 추출 지연에 사용)
    try:
        headers = getattr(st.context, "headers", None)
        ua = ""
        if headers is not None:
            ua = str(headers.get("User-Agent") or headers.get("user-agent") or "")
        if ua and (
            re.search(r"iPad|iPhone|iPod", ua)
            or ("Macintosh" in ua and "Mobile" in ua)
        ):
            st.session_state["force_touch_ui"] = True
            return True
    except Exception:
        pass
    return bool(st.session_state.get("force_touch_ui"))
def render_plotly_chart(fig, *, key=None, use_container_width=True, allow_drag=False, height=None, **kwargs):
    """맥: st.plotly_chart 무손실.
    iPad: components.html 직접 렌더 → 컨트롤바는 그래프 탭 시에만 표시.
    """
    if not is_touch_ui():
        st.plotly_chart(fig, use_container_width=use_container_width, key=key, **kwargs)
        return
    try:
        layout_h = fig.layout.height
    except Exception:
        layout_h = None
    try:
        h = int(height or layout_h or 450)
    except Exception:
        h = 450
    try:
        updates = {
            "clickmode": "none",
            "margin": dict(t=56, r=12, b=12, l=12),
            "modebar": dict(
                orientation="h",
                bgcolor="rgba(15, 23, 42, 0.92)",
                color="#E2E8F0",
                activecolor="#38BDF8",
            ),
        }
        if not allow_drag:
            updates["dragmode"] = False
        fig.update_layout(**updates)
    except Exception:
        pass
    config = {
        "displayModeBar": True,
        "displaylogo": False,
        "responsive": True,
        "scrollZoom": False,
        "doubleClick": "reset",
        "modeBarButtonsToRemove": ["lasso2d", "select2d"],
    }
    try:
        inner = fig.to_html(include_plotlyjs="cdn", full_html=False, config=config)
    except Exception:
        st.plotly_chart(fig, use_container_width=use_container_width, key=key, config=config, **kwargs)
        return
    page_html = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<style>
  html, body {{ margin:0; padding:0; background:#fff; overflow:hidden; }}
  .wrap {{ position:relative; width:100%; }}
  .modebar-container, .modebar {{
    opacity:0 !important;
    visibility:hidden !important;
    pointer-events:none !important;
    transition: opacity .15s ease;
    z-index:9999 !important;
  }}
  body.mb-show .modebar-container,
  body.mb-show .modebar {{
    opacity:1 !important;
    visibility:visible !important;
    display:flex !important;
    pointer-events:auto !important;
  }}
  .modebar-container {{
    top:8px !important; right:8px !important; left:auto !important;
  }}
  .modebar {{
    background:rgba(15,23,42,.94) !important;
    border-radius:8px !important; padding:4px !important;
  }}
  .modebar-btn {{ min-width:32px !important; min-height:32px !important; }}
</style></head>
<body>
<div class="wrap" id="plot-wrap">
  {inner}
</div>
<script>
(function() {{
  var body = document.body;
  function showBar() {{ body.classList.add("mb-show"); }}
  function onTap(e) {{
    if (e.target && e.target.closest && e.target.closest(".modebar")) return;
    showBar();
  }}
  document.addEventListener("click", onTap, true);
  document.addEventListener("touchend", onTap, true);
}})();
</script>
</body></html>"""
    components.html(page_html, height=h + 8, scrolling=False)
def inject_ipad_plotly_controls():
    """iPad: touch cookie/query 동기화 + 예전 원복 플로팅 버튼 제거. 맥 무손실."""
    components.html(
        """
        <script>
        (function () {
            var parentWin = window.parent;
            if (!parentWin) return;
            var parentDoc = parentWin.document;
            function isTouchPad() {
                try {
                    var ua = parentWin.navigator.userAgent || "";
                    var ios = /iPad|iPhone|iPod/.test(ua);
                    var ipadOs = parentWin.navigator.platform === "MacIntel" && parentWin.navigator.maxTouchPoints > 1;
                    return ios || ipadOs || parentDoc.documentElement.classList.contains("dashboard-touch-mode");
                } catch (e) { return false; }
            }
            try {
                var old = parentDoc.getElementById("dashboard-ipad-plotly-reset");
                if (old) old.remove();
            } catch (e0) {}
            if (!isTouchPad()) return;
            try {
                parentDoc.cookie = "dashboard_touch=1; path=/; max-age=31536000; SameSite=Lax";
            } catch (e1) {}
            try {
                if (!parentWin.__dashboardTouchUiSynced) {
                    parentWin.__dashboardTouchUiSynced = true;
                    var url = new URL(parentWin.location.href);
                    if (url.searchParams.get("touch_ui") !== "1") {
                        url.searchParams.set("touch_ui", "1");
                        try { parentWin.history.replaceState(null, "", url.toString()); } catch (eHs3) {}
                        try {
                            /* 서버가 이미 터치로 그렸으면 재로드는 흰 화면만 만든다 */
                            if (!__SERVER_TOUCH__ && parentWin.sessionStorage.getItem("__dash_touch_boot") !== "1") {
                                parentWin.sessionStorage.setItem("__dash_touch_boot", "1");
                                parentWin.location.replace(url.toString());
                                return;
                            }
                        } catch (eSs3) {}
                    }
                }
            } catch (e2) {}
        })();
        </script>
        """.replace("__SERVER_TOUCH__", "true" if is_touch_ui() else "false"),
        height=0,
    )
def render_frozen_styler_html(
    styled,
    height=450,
    freeze_left_n=2,
    freeze_widths=None,
    clickable_cols=None,
    query_param=None,
    active_col=None,
):
    """Styler HTML 렌더 + 헤더/좌측열 틀고정 (데이터·스타일 무손실)."""
    widths = freeze_widths or ([44, 160] if freeze_left_n >= 2 else [160])
    left_css = []
    left = 0
    for i in range(freeze_left_n):
        w = widths[i] if i < len(widths) else 100
        n = i + 1
        left_css.append(
            f"""
            table thead tr th:nth-child({n}),
            table tbody tr th:nth-child({n}),
            table tbody tr td:nth-child({n}) {{
                position: sticky;
                left: {left}px;
                z-index: 4;
                min-width: {w}px;
                max-width: {w}px;
                box-shadow: 2px 0 0 #CBD5E1;
            }}
            table thead tr th:nth-child({n}) {{
                z-index: 8;
                background: #F0F2F6 !important;
            }}
            table tbody tr th:nth-child({n}),
            table tbody tr td:nth-child({n}) {{
                background-color: #FFFFFF;
                z-index: 5;
            }}
            table tbody tr:last-child th:nth-child({n}),
            table tbody tr:last-child td:nth-child({n}) {{
                background-color: #E2E8F0 !important;
            }}
            """
        )
        left += w
    table_html = styled.to_html()
    click_js = ""
    if clickable_cols and query_param:
        def _link_thead(match):
            block = match.group(0)
            for col in clickable_cols:
                active = "color:#B91C1C;font-weight:700;" if active_col == col else "color:inherit;font-weight:600;"
                block = re.sub(
                    rf"(<th[^>]*>)\s*{re.escape(str(col))}\s*(</th>)",
                    rf'\1<a href="#" role="button" data-top30-month="{col}" '
                    rf'style="text-decoration:none;cursor:pointer;display:block;{active}" '
                    rf'title="클릭: {col} 매출 순위·그래프 적용">{col}</a>\2',
                    block,
                )
            return block
        table_html = re.sub(r"<thead>.*?</thead>", _link_thead, table_html, count=1, flags=re.DOTALL)
        click_js = """
        <script>
        (function () {
            function notify(month) {
                try {
                    window.parent.postMessage({ type: "dashboard-top30-month", month: month }, "*");
                } catch (err) {}
            }
            document.querySelectorAll("a[data-top30-month]").forEach(function (a) {
                a.addEventListener("click", function (e) {
                    e.preventDefault();
                    e.stopPropagation();
                    notify(a.getAttribute("data-top30-month"));
                });
            });
        })();
        </script>
        """
    # 영업종합요약 st.dataframe(히트맵)과 동일 계열 글꼴·크기
    page_html = f"""
    <!DOCTYPE html>
    <html><head><meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Source+Sans+3:wght@400;600;700&display=swap">
    <style>
        html, body {{
            margin: 0; height: 100%; overflow: hidden;
            font-family: "Source Sans 3", "Source Sans Pro", "Segoe UI", Roboto,
                "Helvetica Neue", Arial, "Apple SD Gothic Neo", "Noto Sans KR", sans-serif;
            font-size: 13px; color: #31333F;
            -webkit-font-smoothing: antialiased;
        }}
        .wrap {{
            height: 100%; overflow: auto;
            -webkit-overflow-scrolling: touch;
            border: 1px solid #E2E8F0; border-radius: 4px; background: #fff;
        }}
        table {{
            border-collapse: separate; border-spacing: 0;
            width: max-content; min-width: 100%;
            font-family: inherit;
            font-size: 13px;
        }}
        th, td {{
            padding: 6px 8px; white-space: nowrap;
            border-bottom: 1px solid #E2E8F0;
            font-family: inherit;
            font-size: 13px;
            font-weight: 400;
            font-variant-numeric: tabular-nums;
            text-align: center;
            vertical-align: middle;
            line-height: 1.35;
        }}
        thead th {{
            position: sticky; top: 0; z-index: 6;
            background: #F0F2F6 !important;
            box-shadow: 0 1px 0 #CBD5E1;
            font-weight: 600; text-align: center;
            font-size: 13px;
        }}
        table thead tr th:nth-child(1),
        table thead tr th:nth-child(2),
        table tbody tr th:nth-child(1),
        table tbody tr th:nth-child(2),
        table tbody tr td:nth-child(1),
        table tbody tr td:nth-child(2) {{
            text-align: left;
        }}
        thead th a:hover {{ text-decoration: underline !important; }}
        {''.join(left_css)}
    </style></head>
    <body><div class="wrap">{table_html}</div>
    <script>
    (function () {{
      /* 상단 st.dataframe과 동일 글꼴 우선 적용 */
      try {{
        var pDoc = window.parent && window.parent.document;
        if (pDoc) {{
          var pf = window.parent.getComputedStyle(pDoc.body).fontFamily;
          if (pf) document.body.style.fontFamily = '"Source Sans 3",' + pf;
        }}
      }} catch (e0) {{}}
      /* 어두운 히트맵 칸 → 흰 글씨 (상단 st.dataframe Blues와 동일 가독성) */
      function parseRgb(c) {{
        if (!c) return null;
        c = String(c).trim();
        if (c.indexOf("rgb") === 0) {{
          var m = c.match(/rgba?\\((\\d+),\\s*(\\d+),\\s*(\\d+)/);
          return m ? [+m[1], +m[2], +m[3]] : null;
        }}
        if (c.charAt(0) === "#" && (c.length === 7 || c.length === 4)) {{
          if (c.length === 4) c = "#" + c[1]+c[1]+c[2]+c[2]+c[3]+c[3];
          return [parseInt(c.slice(1,3),16), parseInt(c.slice(3,5),16), parseInt(c.slice(5,7),16)];
        }}
        return null;
      }}
      function applyContrast(el) {{
        /* 선택 월(빨강) 강조는 유지 */
        var inline = (el.getAttribute("style") || "").toLowerCase();
        if (inline.indexOf("#b91c1c") >= 0 || inline.indexOf("rgb(185, 28, 28)") >= 0) return;
        var bg = el.style.backgroundColor || window.getComputedStyle(el).backgroundColor;
        var rgb = parseRgb(bg);
        if (!rgb) return;
        var lum = (0.299*rgb[0] + 0.587*rgb[1] + 0.114*rgb[2]) / 255;
        if (lum < 0.55) el.style.color = "#FFFFFF";
      }}
      document.querySelectorAll("td, th").forEach(applyContrast);
    }})();
    </script>
    {click_js}</body></html>
    """
    components.html(page_html, height=height, scrolling=True)


def _dash_consume_deferred_cloud_drive_sync() -> None:
    """1pass UI를 유지한 채 Drive를 한 번만 확인. 매출·주소 등이 바뀐 경우에만 전체 rerun."""
    if not _is_streamlit_cloud():
        return
    if st.session_state.get("_drive_deferred_sync_ran"):
        st.session_state.pop("_drive_deferred_sync_pending", None)
        return
    if not st.session_state.get("_drive_deferred_sync_pending"):
        return
    if not st.session_state.get("_drive_deferred_sync_armed"):
        st.session_state["_drive_deferred_sync_armed"] = True
        return
    if sync_dashboard_copy_on_boot is None:
        st.session_state["_drive_deferred_sync_ran"] = True
        st.session_state["_drive_copy_boot_sync_done"] = True
        st.session_state.pop("_drive_deferred_sync_pending", None)
        return
    # 동기화 전에 표시 — 끝나기 전 fragment가 또 돌면 Drive 호출이 겹쳐 무한 로딩처럼 보임
    st.session_state["_drive_deferred_sync_ran"] = True
    try:
        # 클라우드 원격 로드는 Drive md5Checksum(없으면 size)으로 내용을 비교하므로
        # (drive_remote_fetch) 실제로 바뀐 파일만 받아온다. force_refresh 불필요:
        # 변경이 없으면 다운로드도, 아래 rerun/재렌더도 생기지 않아 부팅이 가볍다.
        res = sync_dashboard_copy_on_boot(
            CACHE_DIR,
            force_refresh=False,
            include_worklog=False,
        )
    except Exception as exc:
        res = {"ok": False, "error": str(exc), "copied": []}
    st.session_state["_drive_copy_boot_sync_done"] = True
    st.session_state.pop("_drive_deferred_sync_pending", None)
    copied = (res or {}).get("copied") or []
    if (
        isinstance(res, dict)
        and res.get("ok")
        and copied
        and _drive_boot_copy_affects_dashboard(copied)
        and not st.session_state.get("_drive_copy_boot_rerun")
    ):
        try:
            load_uploaded_files_from_meta.clear()
            load_uploaded_files_from_bytes.clear()
        except Exception:
            pass
        st.session_state["_dash_sales_cache_cleared"] = True
        st.session_state["_drive_copy_boot_rerun"] = True
        # 고정바 스크립트를 강제 재주입하지 않는다. 재주입은 부팅 중 잘못된 높이 측정으로
        # 본문이 고정바 밑으로 밀려 들어가고 로딩감을 키운다. 스티키 스크립트의
        # MutationObserver/interval 이 데이터 갱신 후 DOM 변화를 스스로 재측정한다.
        st.rerun()


@st.fragment(run_every=datetime.timedelta(seconds=2))
def _dash_cloud_drive_followup_fragment() -> None:
    """첫 화면을 그린 뒤 2초 후 Drive smart sync. 캐시가 최신이면 재로딩 없음."""
    _dash_consume_deferred_cloud_drive_sync()


def inject_cloud_clip_fix_css():
    """Cloud 전용: 고정 탭바 아래 거래처 분석 제목/버튼이 가리지 않게.
    이 함수는 Cloud에서만 호출되므로 여기 선택자는 로컬에 적용되지 않는다."""
    st.markdown(
        """
        <style>
        /* 스페이서 height는 JS만 잡는다. CSS로 키우면 측정↔재동기화가 무한 로딩처럼 보임 */
        .dashboard-filter-sticky [role="tablist"].dashboard-tabs-in-filter {
            transform: none !important;
        }
        .dashboard-tabs-host-compact [role="tabpanel"]:not([hidden]),
        [data-testid="stTabs"] [role="tabpanel"]:not([hidden]) {
            padding-top: 15px !important;
        }
        .st-key-tab2_action_btns {
            margin-top: 0 !important;
            padding-top: 0 !important;
        }
        .dashboard-cloud-tab2-head-gap {
            height: 0 !important;
            width: 100% !important;
            flex-shrink: 0 !important;
        }
        /* Cloud만: 사이드바를 고정바(인라인 z-index) 위에. 로컬 inject_custom_css는 그대로 */
        [data-testid="stSidebar"],
        section[data-testid="stSidebar"] {
            z-index: 100000 !important;
            isolation: isolate !important;
        }
        [data-testid="stSidebarCollapsedControl"],
        [data-testid="collapsedControl"] {
            z-index: 100001 !important;
        }
        .dashboard-filter-sticky,
        [data-testid="stVerticalBlockBorderWrapper"]:has(#sticky-marker) {
            z-index: 100 !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


# ==========================================
# 5. 메인 실행 흐름 및 영구 캐싱 관리
# ==========================================
inject_custom_css()
if _is_streamlit_cloud():
    inject_cloud_clip_fix_css()
st.sidebar.header("📁 데이터 업로드 및 유지")
_render_cloud_sync_banner()
# git/Drive가 예전 CSV로 바꿔도 잠긴 최신본을 먼저 되돌린 뒤 동기화한다.
# 매 rerun(거래처 버튼 등)마다 전 매출 CSV를 읽지 않는다.
if restore_locked_latest is not None and not st.session_state.get("_data_lock_restored_once"):
    try:
        _lock_restored = restore_locked_latest(CACHE_DIR)
        st.session_state["_data_lock_restored_once"] = True
        if _lock_restored:
            try:
                load_uploaded_files_from_meta.clear()
                load_uploaded_files_from_bytes.clear()
                load_debt_file.clear()
            except Exception:
                pass
            st.session_state["_dash_sales_cache_cleared"] = True
            clear_debt_runtime_caches()
    except Exception:
        pass
# Drive「dashboard 복사본/uproad」→ uploaded_cache (재시작·재부팅 시 최신 우선)
_drive_autoload_res = None
_on_cloud_boot = _is_streamlit_cloud()
if (
    _on_cloud_boot
    and not st.session_state.get("_drive_copy_boot_sync_done")
    and not st.session_state.get("_drive_deferred_sync_ran")
    and _cache_has_dashboard_data(CACHE_DIR)
):
    # 1pass: 캐시로 전 탭 즉시 표시. Drive는 fragment가 2초 뒤 확인(불필요 rerun 금지).
    st.session_state["_drive_copy_boot_sync_done"] = True
    st.session_state["_drive_deferred_sync_pending"] = True
elif not st.session_state.get("_drive_copy_boot_sync_done") and sync_dashboard_copy_on_boot is not None:
    _cloud_2pass_sync = (
        _on_cloud_boot
        and st.session_state.get("_drive_deferred_sync_ran")
        and not st.session_state.get("_drive_copy_boot_sync_done")
    )
    try:
        # 클라우드는 md5 비교(drive_remote_fetch)로 변경분만 받아오므로 force_refresh 불필요.
        # 맥(로컬)은 기존과 동일하게 Drive 마운트에서 강제 반영(not _on_cloud_boot=True).
        _drive_autoload_res = sync_dashboard_copy_on_boot(
            CACHE_DIR,
            force_refresh=not _on_cloud_boot,
            include_worklog=not _cloud_2pass_sync,
        )
        st.session_state["_drive_copy_boot_sync_done"] = True
        if _on_cloud_boot:
            st.session_state["_drive_deferred_sync_ran"] = True
    except Exception as _dae:
        _drive_autoload_res = {"ok": False, "error": str(_dae)}
        st.session_state["_drive_copy_boot_sync_done"] = True
        if _on_cloud_boot:
            st.session_state["_drive_deferred_sync_ran"] = True
if isinstance(_drive_autoload_res, dict):
    if _drive_autoload_res.get("ok") and _drive_autoload_res.get("source"):
        _n = len(_drive_autoload_res.get("copied") or [])
        _src = _drive_autoload_res.get("source") or ""
        st.sidebar.caption(
            f"Drive 복사본 자동로드"
            + (f" · 갱신 {_n}개" if _n else " · 최신 확인")
            + (" (Cloud API)" if _drive_autoload_res.get("remote") else "")
        )
        if _src and _n:
            st.sidebar.caption(f"출처: {_src}")
        _copied_list = _drive_autoload_res.get("copied") or []
        if (
            _n
            and _drive_boot_copy_affects_dashboard(_copied_list)
            and not st.session_state.get("_drive_copy_boot_rerun")
        ):
            try:
                load_uploaded_files_from_meta.clear()
                load_uploaded_files_from_bytes.clear()
            except Exception:
                pass
            st.session_state["_dash_sales_cache_cleared"] = True
            st.session_state["_drive_copy_boot_rerun"] = True
            # 고정바 강제 재주입 안 함(스티키 observer가 자체 재측정). 본문이 바 밑으로
            # 밀리는 문제와 로딩감 증가 방지.
            st.rerun()
    elif _drive_autoload_res.get("ok") and _drive_autoload_res.get("skipped"):
        _note = _drive_autoload_res.get("note") or _drive_autoload_res.get("error") or ""
        if _note:
            st.sidebar.caption(f"Drive 복사본: {_note}")
        else:
            st.sidebar.caption("Drive 복사본 경로 없음 — 시드 캐시 사용")
    elif not _drive_autoload_res.get("ok"):
        st.sidebar.warning(
            f"Drive 자동로드 실패: {_drive_autoload_res.get('error') or '알 수 없음'}"
        )

if st.session_state.pop("_drive_restore_after_clear", False):
    if sync_dashboard_copy_on_boot is not None:
        try:
            _restore = sync_dashboard_copy_on_boot(
                CACHE_DIR, force_refresh=False, include_worklog=False
            )
            _n = len((_restore or {}).get("copied") or [])
            if _n:
                try:
                    load_uploaded_files_from_meta.clear()
                    load_uploaded_files_from_bytes.clear()
                except Exception:
                    pass
                st.session_state["_dash_sales_cache_cleared"] = True
                st.sidebar.success(f"Drive 복사본에서 복구 · {_n}개")
                st.rerun()
            else:
                st.sidebar.warning(
                    "로컬 캐시를 지웠습니다. 맥에서 ☁️ Drive 복사본으로 동기화 후 다시 시도하세요."
                )
        except Exception as _re:
            st.sidebar.warning(f"Drive 복구 실패: {_re}")

def _sidebar_run_connected_load(slot: str) -> None:
    """로컬 사이드바 칸: uproad/Drive 경로 파일을 캐시로 넣고 화면을 다시 연다."""
    try:
        from drive_autoload import load_sidebar_slot_from_connected_path as _load_slot
        res = _load_slot(slot, CACHE_DIR)
    except Exception as e:
        st.session_state["_sb_slot_msg"] = ("err", str(e))
        st.rerun()
        return
    if slot in ("sales", "debt"):
        try:
            load_uploaded_files_from_meta.clear()
            load_uploaded_files_from_bytes.clear()
            load_debt_file.clear()
        except Exception:
            pass
        clear_debt_runtime_caches()
        st.session_state.pop("_debt_applied_sha", None)
        st.session_state["_dash_sales_cache_cleared"] = True
        for _pk in ("_dash_base_pivot_store", "_dash_pivot_store"):
            st.session_state.pop(_pk, None)
    if slot == "address":
        clear_address_runtime_caches()
        # ERP 다중열·제목행 CSV를 파싱한 뒤 표준 거래처,주소 로 캐시에 다시 씀
        try:
            _ap = os.path.join(CACHE_DIR, "address.csv")
            if os.path.isfile(_ap):
                with open(_ap, "rb") as _af:
                    _raw_addr = _af.read()
                clear_address_runtime_caches()
                _ad = load_address_file(_raw_addr)
                if _ad:
                    _norm = _normalized_address_csv_bytes(_ad)
                    with open(_ap, "wb") as _af:
                        _af.write(_norm)
                    clear_address_runtime_caches()
                res = dict(res or {})
                res["address_count"] = len(_ad or {})
                res["has_daechang"] = bool(_ad and "가스코아산(대창)" in _ad)
                res["has_yeongsin"] = bool(
                    _ad and resolve_client_address("영신방재", _ad)
                )
                if _ad:
                    res["sample_keys"] = list(_ad.keys())[:3]
        except Exception:
            pass
    st.session_state["_sb_slot_msg"] = res
    st.rerun()


def _sidebar_slot_load_button(slot: str, src_name: str) -> None:
    """수동 업로드칸은 그대로 두고, 로컬에서만 작은 경로 불러오기 버튼을 붙인다."""
    if _is_streamlit_cloud():
        return
    cap, btn = st.sidebar.columns([2.3, 1])
    cap.caption(f"경로 `{src_name}`")
    if btn.button("불러오기", key=f"sb_slot_{slot}", help=f"uproad/{src_name} 자동 로드"):
        _sidebar_run_connected_load(slot)


_sb_slot_out = st.session_state.pop("_sb_slot_msg", None)
if isinstance(_sb_slot_out, dict):
    _copied = [x for x in (_sb_slot_out.get("copied") or []) if x]
    if _sb_slot_out.get("ok") and _copied:
        st.sidebar.success(f"경로에서 {len(_copied)}개 불러옴")
        if _sb_slot_out.get("source"):
            st.sidebar.caption(f"출처: {_sb_slot_out.get('source')}")
        if _sb_slot_out.get("slot") == "address" and _sb_slot_out.get("address_count") is not None:
            _n = int(_sb_slot_out.get("address_count") or 0)
            _bits = []
            if _sb_slot_out.get("has_daechang"):
                _bits.append("대창")
            if _sb_slot_out.get("has_yeongsin"):
                _bits.append("영신방재")
            _dc = (" · " + ",".join(_bits)) if _bits else ""
            if _n:
                st.sidebar.caption(f"주소록 파싱: {_n:,}곳{_dc}")
                if not _bits and _sb_slot_out.get("sample_keys"):
                    st.sidebar.caption(
                        "키 예시: " + ", ".join(map(str, _sb_slot_out.get("sample_keys") or []))
                    )
            else:
                st.sidebar.warning(
                    "주소.csv는 복사됐지만 사업체명·주소 열을 못 찾았습니다. "
                    "파일 상단 제목/열 이름을 확인하세요."
                )
    elif _sb_slot_out.get("ok") and _sb_slot_out.get("note"):
        st.sidebar.info(_sb_slot_out.get("note"))
    elif _sb_slot_out.get("ok") and int(_sb_slot_out.get("blocked") or 0) > 0:
        st.sidebar.warning(
            "저장소 파일이 잠긴 최신본보다 예전이라 유지했습니다. "
            "같은 달 새 파일은 불러와야 합니다."
        )
    elif _sb_slot_out.get("ok"):
        st.sidebar.info("경로와 캐시가 같거나 이미 최신입니다.")
    else:
        st.sidebar.warning(_sb_slot_out.get("error") or "경로 불러오기 실패")
elif isinstance(_sb_slot_out, tuple) and len(_sb_slot_out) == 2:
    st.sidebar.warning(str(_sb_slot_out[1]))

address_file_up = st.sidebar.file_uploader(
    "거래처 주소록 (CSV)",
    type=["csv", "xlsx", "xls"],
    help="uproad/주소.csv — 사업체명·주소 열 (제목행 있어도 됨). 가스코아산(대창) 등",
)
_sidebar_slot_load_button("address", "주소.csv")
industry_file_up = st.sidebar.file_uploader("🏢 거래처 업종 분류 (CSV)", type=["csv"])
_sidebar_slot_load_button("industry", "업체대분류.csv")
if "_debt_uploader_nonce" not in st.session_state:
    st.session_state["_debt_uploader_nonce"] = 0
debt_file_up = st.sidebar.file_uploader(
    "채권 데이터 (채권.csv)",
    type=["csv"],
    key=f"debt_csv_uploader_{st.session_state['_debt_uploader_nonce']}",
    help="같은 이름(채권.csv)을 다시 올려도 새 내용으로 교체합니다. 이전 캐시는 버립니다.",
)
_sidebar_slot_load_button("debt", "채권.csv")
uploaded_files_up = st.sidebar.file_uploader("매출 데이터 (다중 업로드)", type=["csv"], accept_multiple_files=True)
_sidebar_slot_load_button("sales", "20xx.csv")
st.sidebar.markdown("---")
st.sidebar.subheader("🏭 설비 재고 관리 (선택)")
tank_file_up = st.sidebar.file_uploader("탱크 재고현황 (CSV/Excel)", type=["csv", "xlsx"])
_sidebar_slot_load_button("tank", "탱크.csv")
vaporizer_file_up = st.sidebar.file_uploader("기화기 재고현황 (CSV/Excel)", type=["csv", "xlsx"])
_sidebar_slot_load_button("vaporizer", "기화기.csv")
st.sidebar.markdown("---")
st.sidebar.subheader("🛢️ 통합 탱크 재고")
local_int_path = "통합탱크재고.csv"
int_bytes = None
int_name = ""
if os.path.exists(local_int_path):
    st.sidebar.success(f"✅ '{local_int_path}' 자동 로드됨")
    with open(local_int_path, "rb") as f:
        int_bytes = f.read()
    int_name = local_int_path
    _sidebar_slot_load_button("integrated", "통합탱크재고.csv")
else:
    integrated_file_up = st.sidebar.file_uploader("통합 탱크 재고현황 (CSV)", type=["csv"])
    _sidebar_slot_load_button("integrated", "통합탱크재고.csv")
    if integrated_file_up is not None:
        int_bytes = integrated_file_up.getvalue()
        int_name = integrated_file_up.name
@st.cache_data(show_spinner="설비 데이터를 읽어오는 중입니다...")
def load_equipment_file(file_bytes, file_name):
    if not file_bytes:
        return pd.DataFrame()
    try:
        if file_name.endswith('.csv'):
            decoded = None
            for enc in ['utf-8-sig', 'utf-8', 'cp949', 'euc-kr']:
                try:
                    decoded = file_bytes.decode(enc)
                    break
                except UnicodeDecodeError:
                    continue
            
            if decoded is None:
                decoded = file_bytes.decode('utf-8', errors='replace')
            
            lines = [line.strip().strip('"') for line in decoded.splitlines() if line.strip()]
            
            df = pd.read_csv(io.StringIO("\n".join(lines)), on_bad_lines='skip', engine='python')
            return df
        else:
            return pd.read_excel(io.BytesIO(file_bytes))
    except Exception as e:
        st.sidebar.error(f"파일 읽기 오류 ({file_name}): {e}")
        return pd.DataFrame()
st.sidebar.markdown("---")
st.sidebar.subheader("🔑 Open DART API 설정")
API_KEY_FILE = os.path.join(CACHE_DIR, "dart_api_key.txt")
API_KEY_DESKTOP = os.path.expanduser("~/Desktop/uploaded_cache/dart_api_key.txt")
DART_KEY_COOKIE = "dashboard_dart_api_key"


def _read_dart_key_file(path):
    try:
        if path and os.path.exists(path):
            with open(path, "r", encoding="utf-8") as f:
                return f.read().strip()
    except Exception:
        return ""
    return ""


def _write_dart_key_file(path, key):
    try:
        if not path or not key:
            return
        parent = os.path.dirname(path)
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            f.write(key.strip())
    except Exception:
        pass


def _read_dart_key_cookie():
    try:
        cookies = getattr(st.context, "cookies", None)
        if cookies is None:
            return ""
        return str(cookies.get(DART_KEY_COOKIE, "") or "").strip()
    except Exception:
        return ""


def _sync_dart_key_cookie(key):
    """브라우저 쿠키에 API 키 저장 — 맥/iPad 재시작·새로고침 후 자동 복원."""
    if not key:
        return
    safe = (
        str(key)
        .strip()
        .replace("\\", "\\\\")
        .replace("'", "\\'")
        .replace("\n", "")
        .replace("\r", "")
    )
    if not safe:
        return
    components.html(
        f"""
        <script>
        (function() {{
            try {{
                var k = '{safe}';
                var parentDoc = window.parent.document;
                parentDoc.cookie = "{DART_KEY_COOKIE}=" + encodeURIComponent(k)
                    + "; path=/; max-age=31536000; SameSite=Lax";
                try {{ window.parent.localStorage.setItem("{DART_KEY_COOKIE}", k); }} catch (e) {{}}
            }} catch (e) {{}}
        }})();
        </script>
        """,
        height=0,
    )


def _load_saved_dart_api_key():
    """파일 → 데스크톱 캐시 → 브라우저 쿠키 순으로 복원."""
    for path in (API_KEY_FILE, API_KEY_DESKTOP):
        v = _read_dart_key_file(path)
        if v:
            return v
    return _read_dart_key_cookie()


def _persist_dart_api_key(key):
    key = (key or "").strip()
    if not key:
        return
    _write_dart_key_file(API_KEY_FILE, key)
    _write_dart_key_file(API_KEY_DESKTOP, key)
    _sync_dart_key_cookie(key)


saved_api_key = _load_saved_dart_api_key()
# 쿠키/데스크톱에서만 온 키면 서버 파일에도 동기화
if saved_api_key and not _read_dart_key_file(API_KEY_FILE):
    _write_dart_key_file(API_KEY_FILE, saved_api_key)
# localStorage → 쿠키만 세팅 (reload 금지). iframe은 세션당 1회만 (iPad 새로고침 부담 완화)
if not saved_api_key and not st.session_state.get("_dart_ls_cookie_tried"):
    st.session_state["_dart_ls_cookie_tried"] = True
    components.html(
        f"""
        <script>
        (function() {{
            try {{
                var name = "{DART_KEY_COOKIE}";
                var parentWin = window.parent;
                var parentDoc = parentWin.document;
                var fromLs = "";
                try {{ fromLs = parentWin.localStorage.getItem(name) || ""; }} catch (e) {{}}
                if (!fromLs) return;
                var hasCookie = (parentDoc.cookie || "").indexOf(name + "=") >= 0;
                if (hasCookie) return;
                parentDoc.cookie = name + "=" + encodeURIComponent(fromLs)
                    + "; path=/; max-age=31536000; SameSite=Lax";
            }} catch (e) {{}}
        }})();
        </script>
        """,
        height=0,
    )
# text_input key 세션과 저장된 키 동기화 (재시작 자동 입력)
if "sidebar_dart_api_key" not in st.session_state:
    st.session_state["sidebar_dart_api_key"] = saved_api_key
elif saved_api_key and not str(st.session_state.get("sidebar_dart_api_key") or "").strip():
    st.session_state["sidebar_dart_api_key"] = saved_api_key
dart_api_key = st.sidebar.text_input(
    "DART API 키 (재무정보 연동용)",
    type="password",
    help="금융감독원 Open DART API 키. 파일+브라우저에 저장되어 맥/iPad 재시작 후에도 유지됩니다.",
    key="sidebar_dart_api_key",
)
# 키가 바뀌었을 때만 저장/쿠키 동기화 (매 rerun HTML 주입 방지)
if dart_api_key and dart_api_key != saved_api_key:
    _persist_dart_api_key(dart_api_key)
elif dart_api_key and not _read_dart_key_file(API_KEY_FILE):
    _write_dart_key_file(API_KEY_FILE, dart_api_key)
if OpenDartReader is None:
    if is_touch_ui():
        st.sidebar.caption("DART 재무연동은 선택 사항입니다. (미연결 시 해당 기능만 비활성)")
    else:     
        pass
elif dart_api_key:
    st.sidebar.caption("✓ DART 연동 준비됨 (거래처 분석 → 기업 재무정보)")
else:
    st.sidebar.caption("API 키 입력 시 매출액·영업이익 조회 가능")
addr_cache_path = os.path.join(CACHE_DIR, "address.csv")
industry_cache_path = os.path.join(CACHE_DIR, "industry.csv")
debt_cache_path = os.path.join(CACHE_DIR, "debt.csv")
tank_cache_path = os.path.join(CACHE_DIR, "tank_cache.dat")
vaporizer_cache_path = os.path.join(CACHE_DIR, "vaporizer_cache.dat")
integrated_cache_path = os.path.join(CACHE_DIR, "integrated_cache.dat")
sales_cache_dir = os.path.join(CACHE_DIR, "sales")
os.makedirs(sales_cache_dir, exist_ok=True)
if address_file_up is not None:
    _addr_up_raw = address_file_up.getvalue()
    # 엑셀 원본도 파싱 후 표준 주소.csv 로 저장 (이후 경로·캐시와 동일 형식)
    clear_address_runtime_caches()
    _addr_parsed = load_address_file(_addr_up_raw)
    if _addr_parsed:
        addr_bytes = _normalized_address_csv_bytes(_addr_parsed)
    else:
        addr_bytes = _addr_up_raw
    with open(addr_cache_path, "wb") as f:
        f.write(addr_bytes)
    # 원본 엑셀은 별도 보관 (재파싱·확인용)
    _up_name = str(getattr(address_file_up, "name", "") or "").lower()
    if _up_name.endswith((".xlsx", ".xls")):
        try:
            with open(os.path.join(CACHE_DIR, "address_source.xlsx"), "wb") as f:
                f.write(_addr_up_raw)
        except Exception:
            pass
    _addr_sha = hashlib.sha256(addr_bytes).hexdigest() if addr_bytes else ""
    if _addr_sha and _addr_sha != st.session_state.get("_addr_applied_sha"):
        st.session_state["_addr_applied_sha"] = _addr_sha
        try:
            from drive_autoload import resolve_local_uproad_dir as _addr_up_dir

            _up = _addr_up_dir()
            if _up and os.path.isdir(_up):
                with open(os.path.join(_up, "주소.csv"), "wb") as f:
                    f.write(addr_bytes)
        except Exception:
            pass
        if _addr_parsed:
            st.sidebar.success(
                f"주소록 반영: {len(_addr_parsed):,}곳"
                + (
                    " · 가스코아산(대창) 포함"
                    if "가스코아산(대창)" in _addr_parsed
                    else ""
                )
            )
        else:
            st.sidebar.warning(
                "파일을 읽었지만 사업체명·주소 열을 찾지 못했습니다. "
                "원본 엑셀(사업체명/주소)인지 확인하세요."
            )
elif os.path.exists(addr_cache_path):
    with open(addr_cache_path, "rb") as f: addr_bytes = f.read()
elif os.path.exists("주소.csv"):
    with open("주소.csv", "rb") as f: addr_bytes = f.read()
else:
    # Desktop 쪽 예전 캐시 경로 자동 복구
    _desktop_addr = os.path.expanduser("~/Desktop/uploaded_cache/address.csv")
    if os.path.exists(_desktop_addr):
        with open(_desktop_addr, "rb") as f:
            addr_bytes = f.read()
        with open(addr_cache_path, "wb") as f:
            f.write(addr_bytes)
    else:
        addr_bytes = None
if industry_file_up is not None:
    ind_bytes = industry_file_up.getvalue()
    with open(industry_cache_path, "wb") as f: f.write(ind_bytes)
elif os.path.exists(industry_cache_path):
    with open(industry_cache_path, "rb") as f: ind_bytes = f.read()
elif os.path.exists("업체대분류.csv"):
    with open("업체대분류.csv", "rb") as f: ind_bytes = f.read()
else:
    ind_bytes = None
if debt_file_up is not None:
    _debt_up_bytes = debt_file_up.getvalue()
    _debt_sha = debt_bytes_fingerprint(_debt_up_bytes)
    _debt_prev = st.session_state.get("_debt_applied_sha")
    _debt_wrote = persist_debt_bytes(_debt_up_bytes, debt_cache_path, "채권.csv")
    if not _debt_wrote:
        st.sidebar.warning(
            "채권 파일이 잠긴 최신본보다 예전이라 적용하지 않았습니다. "
            "더 최근 월 자료만 받습니다."
        )
        debt_bytes, _debt_label = resolve_cached_debt_bytes(debt_cache_path, "채권.csv")
        _debt_sha = debt_bytes_fingerprint(debt_bytes)
        st.session_state["_debt_source"] = (
            f"{_debt_label} · {(_debt_sha or '')[:8]}"
        )
        st.session_state["_debt_uploader_nonce"] = int(
            st.session_state.get("_debt_uploader_nonce") or 0
        ) + 1
        st.rerun()
    else:
        debt_bytes = _debt_up_bytes
    if _debt_wrote and _debt_sha != _debt_prev:
        clear_debt_runtime_caches()
        st.session_state["_debt_applied_sha"] = _debt_sha
        st.session_state["_debt_uploader_nonce"] = int(
            st.session_state.get("_debt_uploader_nonce") or 0
        ) + 1
        # 같은 파일명 재업로드가 옛 위젯 내용을 붙잡는 것 방지 + Drive에 새 본 반영
        if sync_cache_to_drive_copy is not None:
            try:
                sync_cache_to_drive_copy(CACHE_DIR, force=False)
            except Exception:
                pass
            st.session_state["_drive_synced_this_upload"] = True
        st.session_state["_debt_source"] = (
            f"업로드:{getattr(debt_file_up, 'name', '채권.csv')} · {_debt_sha[:8]}"
        )
        st.rerun()
    st.session_state["_debt_source"] = (
        f"업로드:{getattr(debt_file_up, 'name', '채권.csv')} · {_debt_sha[:8]}"
    )
else:
    # 업로드 위젯이 비면 캐시(debt.csv)만 읽는다. 다른 채권*.csv mtime에 끌려가지 않음.
    debt_bytes, _debt_label = resolve_cached_debt_bytes(debt_cache_path, "채권.csv")
    _debt_sha = debt_bytes_fingerprint(debt_bytes)
    if _debt_sha and _debt_sha != st.session_state.get("_debt_applied_sha"):
        clear_debt_runtime_caches()
        st.session_state["_debt_applied_sha"] = _debt_sha
    if debt_bytes:
        st.session_state["_debt_source"] = (
            f"{_debt_label} · {len(debt_bytes):,}B · {_debt_sha[:8]}"
        )
    else:
        st.session_state["_debt_source"] = "없음"
if tank_file_up is not None:
    tank_bytes = tank_file_up.getvalue()
    tank_name = tank_file_up.name
    with open(tank_cache_path, "wb") as f: f.write(tank_bytes)
    with open(tank_cache_path + "_name.txt", "w", encoding="utf-8") as f: f.write(tank_name)
elif os.path.exists(tank_cache_path) and os.path.exists(tank_cache_path + "_name.txt"):
    with open(tank_cache_path, "rb") as f: tank_bytes = f.read()
    with open(tank_cache_path + "_name.txt", "r", encoding="utf-8") as f: tank_name = f.read().strip()
elif os.path.exists("탱크.csv"):
    with open("탱크.csv", "rb") as f: tank_bytes = f.read()
    tank_name = "탱크.csv"
else:
    tank_bytes = None
    tank_name = ""
if vaporizer_file_up is not None:
    vaporizer_bytes = vaporizer_file_up.getvalue()
    vaporizer_name = vaporizer_file_up.name
    with open(vaporizer_cache_path, "wb") as f: f.write(vaporizer_bytes)
    with open(vaporizer_cache_path + "_name.txt", "w", encoding="utf-8") as f: f.write(vaporizer_name)
elif os.path.exists(vaporizer_cache_path) and os.path.exists(vaporizer_cache_path + "_name.txt"):
    with open(vaporizer_cache_path, "rb") as f: vaporizer_bytes = f.read()
    with open(vaporizer_cache_path + "_name.txt", "r", encoding="utf-8") as f: vaporizer_name = f.read().strip()
elif os.path.exists("기화기.csv"):
    with open("기화기.csv", "rb") as f: vaporizer_bytes = f.read()
    vaporizer_name = "기화기.csv"
else:
    vaporizer_bytes = None
    vaporizer_name = ""
if int_bytes is not None:
    with open(integrated_cache_path, "wb") as f: f.write(int_bytes)
    with open(integrated_cache_path + "_name.txt", "w", encoding="utf-8") as f: f.write(int_name)
elif os.path.exists(integrated_cache_path) and os.path.exists(integrated_cache_path + "_name.txt"):
    with open(integrated_cache_path, "rb") as f: int_bytes = f.read()
    with open(integrated_cache_path + "_name.txt", "r", encoding="utf-8") as f: int_name = f.read().strip()
else:
    int_bytes = None
    int_name = ""
sales_file_meta = []
_sales_blocked = []
if uploaded_files_up and len(uploaded_files_up) > 0:
    for f in uploaded_files_up:
        dest_name = os.path.basename(str(getattr(f, "name", "") or "")).strip()
        if not dest_name:
            continue
        f_bytes = f.getvalue()
        f_path = os.path.join(sales_cache_dir, dest_name)
        applied = False
        if write_bytes_if_newer is not None:
            wrote, reason = write_bytes_if_newer(
                CACHE_DIR, f"sales/{dest_name}", f_bytes, kind="sales", name=dest_name
            )
            if reason == "blocked_older":
                _sales_blocked.append(dest_name)
                continue
            applied = reason == "wrote"
        else:
            with open(f_path, "wb") as sf:
                sf.write(f_bytes)
            applied = True
        if applied:
            try:
                load_uploaded_files_from_meta.clear()
                load_uploaded_files_from_bytes.clear()
            except Exception:
                pass
            st.session_state["_dash_sales_cache_cleared"] = True
    if _sales_blocked:
        st.sidebar.warning(
            "예전 매출 파일은 적용하지 않음: " + ", ".join(_sales_blocked)
        )
    if os.path.exists(sales_cache_dir):
        for f_name in sorted(os.listdir(sales_cache_dir)):
            if f_name.endswith(".csv"):
                f_path = os.path.join(sales_cache_dir, f_name)
                try:
                    st_info = os.stat(f_path)
                    sales_file_meta.append(
                        (f_name, f_path, int(st_info.st_mtime), int(st_info.st_size))
                    )
                except Exception:
                    continue
else:
    # Drive 자동로드·시드 캐시 우선, 없으면 루트 20xx.csv
    if os.path.exists(sales_cache_dir):
        for f_name in sorted(os.listdir(sales_cache_dir)):
            if f_name.endswith(".csv"):
                f_path = os.path.join(sales_cache_dir, f_name)
                try:
                    st_info = os.stat(f_path)
                    sales_file_meta.append(
                        (f_name, f_path, int(st_info.st_mtime), int(st_info.st_size))
                    )
                except Exception:
                    continue
    if not sales_file_meta:
        for f_name in sorted(os.listdir(".")):
            if re.match(r"^20\d{2}.*\.csv$", f_name):
                f_path = os.path.abspath(f_name)
                try:
                    st_info = os.stat(f_path)
                    sales_file_meta.append(
                        (f_name, f_path, int(st_info.st_mtime), int(st_info.st_size))
                    )
                except Exception:
                    continue
sales_file_meta = _dedupe_sales_file_meta(sales_file_meta)
sales_file_meta = tuple(sales_file_meta)
if sales_file_meta:
    st.sidebar.caption(
        "매출 파일: " + ", ".join(x[0] for x in sales_file_meta)
    )
if lock_status_caption is not None:
    try:
        _lock_cap = lock_status_caption(CACHE_DIR)
        if _lock_cap:
            st.sidebar.caption(_lock_cap)
    except Exception:
        pass

# 맥 사이드바 업로드 → Drive「dashboard 복사본」반영 (아이패드 Drive 폴더용)
_integrated_up = None
try:
    _integrated_up = integrated_file_up
except NameError:
    _integrated_up = None
_drive_upload_hit = bool(
    address_file_up
    or industry_file_up
    or debt_file_up
    or (uploaded_files_up and len(uploaded_files_up) > 0)
    or tank_file_up
    or vaporizer_file_up
    or _integrated_up
)

def _run_cache_to_drive_sync(*, force: bool = False):
    if sync_cache_to_drive_copy is None:
        return None
    if not force and st.session_state.get("_drive_synced_this_upload"):
        return None
    try:
        res = sync_cache_to_drive_copy(CACHE_DIR, force=force)
    except Exception as e:
        res = {"ok": False, "error": str(e)}
    st.session_state["_drive_synced_this_upload"] = True
    st.session_state["_drive_sync_out_msg"] = res
    return res

if _drive_upload_hit and sync_cache_to_drive_copy is not None:
    if not st.session_state.get("_drive_synced_this_upload"):
        _run_cache_to_drive_sync(force=False)
elif not _drive_upload_hit:
    st.session_state.pop("_drive_synced_this_upload", None)

if not _is_streamlit_cloud():
    if st.sidebar.button(
        "☁️ Drive 복사본으로 동기화",
        help="로컬 데이터는 Drive로, 코드는 Cloud(office/main)로 같이 올립니다.",
    ):
        st.session_state.pop("_drive_synced_this_upload", None)
        _pull = None
        if sync_local_uproad_into_cache is not None:
            try:
                _pull = sync_local_uproad_into_cache(
                    CACHE_DIR, include_worklog=True, force_apply=True
                )
            except Exception as _pe:
                _pull = {"ok": False, "skipped": False, "copied": [], "error": str(_pe)}
        else:
            _pull = {"ok": False, "skipped": True, "copied": [], "error": "로컬 uproad 동기화 함수 없음"}
        try:
            load_uploaded_files_from_meta.clear()
            load_uploaded_files_from_bytes.clear()
            load_debt_file.clear()
        except Exception:
            pass
        clear_debt_runtime_caches()
        st.session_state.pop("_debt_applied_sha", None)
        st.session_state["_dash_sales_cache_cleared"] = True
        for _pk in ("_dash_base_pivot_store", "_dash_pivot_store"):
            st.session_state.pop(_pk, None)
        _push = None
        if isinstance(_pull, dict) and _pull.get("ok") and sync_cache_to_drive_copy is not None:
            try:
                _push = sync_cache_to_drive_copy(CACHE_DIR, force=True)
            except Exception as _dpe:
                _push = {"ok": False, "error": str(_dpe)}
        _msg = dict(_pull or {})
        _msg["local_uproad"] = True
        _msg["drive_push"] = _push
        _code = None
        try:
            from office_code_push import push_office_code

            with st.spinner("코드를 Cloud에 올리는 중..."):
                _code = push_office_code()
        except Exception as _ce:
            _code = {"ok": False, "error": str(_ce)}
        _msg["code_push"] = _code
        st.session_state["_drive_sync_out_msg"] = _msg
        st.rerun()
else:
    if st.sidebar.button(
        "↻ Drive 복사본에서 가져오기",
        help="Google Drive uproad 폴더 → 캐시. Cloud에서 최신 반영.",
    ):
        if sync_dashboard_copy_on_boot is not None:
            try:
                # md5로 바뀐 CSV만 받는다. force_refresh=True 는 연간 매출·일지를
                # 전부 다시 받아 클라우드에서 무한 로딩처럼 보인다.
                with st.spinner("Drive 복사본에서 변경된 파일만 가져오는 중..."):
                    _dr = sync_dashboard_copy_on_boot(
                        CACHE_DIR,
                        force_refresh=False,
                        include_worklog=True,
                        protect_newer_local=False,
                    )
                try:
                    load_uploaded_files_from_meta.clear()
                    load_uploaded_files_from_bytes.clear()
                    load_debt_file.clear()
                except Exception:
                    pass
                clear_debt_runtime_caches()
                st.session_state.pop("_debt_applied_sha", None)
                st.session_state["_dash_sales_cache_cleared"] = True
                for _pk in ("_dash_base_pivot_store", "_dash_pivot_store"):
                    st.session_state.pop(_pk, None)
                _dn = len((_dr or {}).get("copied") or [])
                if isinstance(_dr, dict) and _dr.get("error"):
                    st.session_state["_drive_pull_msg"] = ("error", str(_dr.get("error")))
                elif _dn > 0:
                    st.session_state["_drive_pull_msg"] = ("ok", _dn)
                else:
                    st.session_state["_drive_pull_msg"] = ("same", None)
                st.rerun()
            except Exception as _de:
                st.sidebar.warning(str(_de))

_drive_out = st.session_state.pop("_drive_sync_out_msg", None)
if isinstance(_drive_out, dict):
    _copied = [x for x in (_drive_out.get("copied") or []) if not str(x).startswith("-")]
    _nc = len(_copied)
    _checked = int(_drive_out.get("checked") or 0)
    _src = _drive_out.get("source") or ""
    if _drive_out.get("local_uproad"):
        if _drive_out.get("ok") and _nc:
            st.sidebar.success(f"로컬 uproad에서 {_nc}개 가져옴")
            if _src:
                st.sidebar.caption(f"출처: {_src}")
            _push = _drive_out.get("drive_push") or {}
            if isinstance(_push, dict) and _push.get("ok") and not _push.get("skipped"):
                _pn = len([x for x in (_push.get("copied") or []) if not str(x).startswith("-")])
                if _pn:
                    st.sidebar.caption(f"Drive 복사본에도 {_pn}개 반영")
        elif _drive_out.get("ok"):
            st.sidebar.info("로컬 uproad와 캐시가 같거나 가져올 파일이 없습니다.")
            if _src:
                st.sidebar.caption(f"출처: {_src}")
        else:
            st.sidebar.warning(f"로컬 uproad 동기화 실패: {_drive_out.get('error') or '알 수 없음'}")
    elif _drive_out.get("ok") and not _drive_out.get("skipped"):
        if _nc:
            st.sidebar.success(f"Drive 복사본 반영 완료 · {_nc}개")
        elif _checked:
            st.sidebar.info(f"Drive 복사본과 동일 · {_checked}개 확인 (변경 없음)")
        else:
            st.sidebar.warning("동기화할 캐시 파일이 없습니다. 사이드바에서 CSV를 먼저 업로드하세요.")
        if _src:
            st.sidebar.caption(f"저장 위치: {_src}")
    elif _drive_out.get("skipped"):
        st.sidebar.caption("Drive 경로 없음 — 맥에서 Google Drive 앱 확인")
    elif not _drive_out.get("ok"):
        st.sidebar.warning(f"Drive 동기화 실패: {_drive_out.get('error') or '알 수 없음'}")
    _code_push = _drive_out.get("code_push")
    if isinstance(_code_push, dict):
        if _code_push.get("ok") and _code_push.get("committed"):
            st.sidebar.caption("코드도 Cloud에 올렸습니다.")
        elif _code_push.get("ok"):
            st.sidebar.caption(
                str(_code_push.get("note") or "코드는 이미 Cloud와 같습니다.")
            )
        elif _code_push.get("error"):
            st.sidebar.warning(f"코드 올리기 실패: {_code_push.get('error')}")

_drive_pull = st.session_state.pop("_drive_pull_msg", None)
if isinstance(_drive_pull, tuple) and len(_drive_pull) == 2:
    _kind, _val = _drive_pull
    if _kind == "error":
        st.sidebar.warning(str(_val))
    elif _kind == "ok":
        st.sidebar.success(f"Drive 복사본에서 {_val}개 받음 · 화면 새로고침됨")
    elif _kind == "same":
        st.sidebar.info("Drive 복사본과 동일 · 파싱 캐시 새로고침")

if st.sidebar.button(
    "🗑️ 저장된 캐시 데이터 초기화",
    help="로컬 CSV/캐시만 삭제합니다. Cloud에서는 Drive 복사본에서 자동 복구를 시도합니다.",
):
    for p in [addr_cache_path, industry_cache_path, debt_cache_path, 
              tank_cache_path, tank_cache_path + "_name.txt", 
              vaporizer_cache_path, vaporizer_cache_path + "_name.txt",
              integrated_cache_path, integrated_cache_path + "_name.txt",
              TAB7_DATE_FILE, TAB8_DATE_FILE]:
        if os.path.exists(p): os.remove(p)
    # DART API 키는 캐시 초기화에서 제외 (맥/iPad 재입력 방지)
    for f_name in os.listdir(sales_cache_dir):
        os.remove(os.path.join(sales_cache_dir, f_name))
    try:
        load_uploaded_files_from_meta.clear()
        load_uploaded_files_from_bytes.clear()
    except Exception:
        pass
    st.session_state["_dash_sales_cache_cleared"] = True
    for _pk in ("_dash_base_pivot_store", "_dash_pivot_store"):
        st.session_state.pop(_pk, None)
    st.session_state.pop("_debt_applied_sha", None)
    try:
        _stamp = os.path.join(CACHE_DIR, ".debt_upload_stamp.json")
        if os.path.exists(_stamp):
            os.remove(_stamp)
    except Exception:
        pass
    if clear_data_lock is not None:
        try:
            clear_data_lock(CACHE_DIR)
        except Exception:
            pass
    clear_debt_runtime_caches()
    if _is_streamlit_cloud():
        st.session_state["_drive_restore_after_clear"] = True
    st.rerun()
addr_dict = load_merged_address_dict(addr_bytes, CACHE_DIR)
if addr_dict:
    st.sidebar.caption(f"주소록 로드됨: {len(addr_dict):,}곳")
elif addr_bytes:
    st.sidebar.warning(
        "주소록 파일을 읽었지만 주소를 찾지 못했습니다. "
        "CSV에 '거래처'(또는 사업체명)·'주소' 열이 있는지 확인하세요."
    )
else:
    st.sidebar.caption("주소록 없음 · 사이드바에서 주소.csv 업로드/불러오기")
industry_dict = load_industry_file(ind_bytes) if ind_bytes else {}
industry_dict = _merge_industry_dict_with_manual(industry_dict)
industry_staff_map = load_industry_staff_map(ind_bytes) if ind_bytes else {}
debt_df = load_debt_file(debt_bytes) if debt_bytes else pd.DataFrame()
if not debt_df.empty:
    debt_df = dedupe_debt_client_gubun(debt_df)
    _src = st.session_state.get("_debt_source") or ""
    st.sidebar.caption(
        f"채권 로드됨: {len(debt_df):,}행 · 거래처 {debt_df['거래처'].nunique():,}곳"
        + (f" · 출처 {_src}" if _src else "")
    )
elif debt_bytes:
    st.sidebar.warning(
        "채권 파일을 읽었지만 표로 변환하지 못했습니다. "
        "CSV에 '거래처','구분' 열이 있는지 확인하세요."
    )
df_tank = load_equipment_file(tank_bytes, tank_name) if tank_bytes else pd.DataFrame()
df_vaporizer = load_equipment_file(vaporizer_bytes, vaporizer_name) if vaporizer_bytes else pd.DataFrame()
df_integrated = load_equipment_file(int_bytes, int_name) if int_bytes else pd.DataFrame()
# ===== [초고속 데이터 전처리 캐시 엔진 (기존 로직 100% 무손실 보존)] =====
@st.cache_data(show_spinner=False)
def get_fast_processed_full_df(meta_data, staff_token, ind_dict, ind_staff_dict=None):
    """필터 클릭 시 매번 발생하는 무거운 텍스트 연산(정규식, 매핑)을 1회로 압축"""
    # 1. 유저의 기존 고급 로드 기능 완벽 유지
    temp_df = (
        load_uploaded_files_from_meta(meta_data, staff_token, 8)
        if meta_data else pd.DataFrame()
    )
    
    # 2. 무거운 데이터 정제 작업을 캐시 안으로 이동 (한 번만 실행됨)
    if not temp_df.empty:
        # 업체대분류 영업담당자 → 미지정만 채움 (월별 CSV에 담당자 열 없을 때 담당거래처 누락 방지)
        temp_df = _apply_industry_staff_mapping(temp_df, ind_staff_dict or {})
        temp_df = _apply_manual_staff_mapping(temp_df)
        _client_s = temp_df["거래처"].astype(str).str.strip()
        mask_closed = _client_s.str.match(r"^[zZ]", na=False)
        if mask_closed.any():
            temp_df.loc[mask_closed, "담당자"] = "거래종료"
            
        is_deposit_row = temp_df["품목명"].astype(str).str.contains("입금", na=False)
        temp_df = temp_df[~is_deposit_row].copy()
        temp_df["업종"] = temp_df["거래처"].map(ind_dict).fillna("미분류")
        # 업종 매핑은 원본명 기준으로도 보강 (종속처 포엠주식회사(카드결재) 등)
        if "거래처_원본" in temp_df.columns:
            miss = temp_df["업종"].eq("미분류")
            if miss.any():
                temp_df.loc[miss, "업종"] = (
                    temp_df.loc[miss, "거래처_원본"].map(ind_dict).fillna("미분류")
                )
        temp_df["업종"] = temp_df["업종"].map(_normalize_industry_label)
        
    return temp_df

# 캐시 초기화·Drive 수동 가져오기 직후 — 파싱/피벗 캐시까지 무효화
if st.session_state.pop("_dash_sales_cache_cleared", False):
    try:
        get_fast_processed_full_df.clear()
        cached_tab3_pivots.clear()
    except Exception:
        pass

# 단 0.01초 만에 메모리에서 정제 완료된 데이터를 즉시 꺼내옴
full_df = get_fast_processed_full_df(
    sales_file_meta,
    (_manual_staff_map_cache_token(), _manual_industry_map_cache_token()),
    industry_dict,
    industry_staff_map,
)
# ====================================================================
target_items = [
    "CO2 (kg, Bulk)",
    "N2 (kg, Bulk)",
    "O2 (kg, Bulk)",
    "AR (kg, Bulk)",
]
latest_update_str = "데이터 없음"
selected_staff = []
selected_item = []
selected_client = "전체 거래처"
selected_client_names = []
df_base = pd.DataFrame()
df_client_filtered = pd.DataFrame()
df_f = pd.DataFrame()
pivot_m_total = pd.DataFrame()
client_item_qty_pivot = pd.DataFrame()
sales_p = pd.DataFrame()
qty_p = pd.DataFrame()
unit_price_p = pd.DataFrame()
staff_pivot = pd.DataFrame()
df_detail = pd.DataFrame()
all_months = [f"{i:02d}월" for i in range(1, 13)]
years = ["2026"]
@st.fragment
def _dash_filter_and_tabs_fragment() -> None:
    """Top filter + tabs; fragment rerun skips file/Drive reload."""
    _dash_vat_chip_css()
    global latest_update_str, selected_staff, selected_item, selected_client, selected_client_names
    global df_base, df_client_filtered, df_f
    global pivot_m_total, client_item_qty_pivot, sales_p, qty_p, unit_price_p
    global staff_pivot, df_detail, years, desired_order
    global cur_month_sales_total, prev_month_sales_total, mom_rate_total
    global avg_monthly_sales_total, avg_rate_total, latest_month_str_total
    global cur_month_sales_client, prev_month_sales_client, mom_rate_client
    global avg_monthly_sales_client, avg_rate_client, latest_month_str_client
    global pivot_m_client, staff_debt_df, filtered_debt_df, client_addr
    _dash_consume_filter_clear_cookie()
    if not full_df.empty:
        latest_dt_overall = full_df["매출일_dt"].max()
        if pd.notnull(latest_dt_overall):
            latest_update_str = latest_dt_overall.strftime("%Y-%m-%d")
        # ==============================================================
        # 필터 영역 (상단 고정은 inject_sticky_tabs_script에서 처리)
        # 맥·iPad·Cloud 공통: 선택 즉시 반영. sticky 재기동 억제로 로딩감 완화.
        # ==============================================================
        st.markdown("<div id='dashboard-sticky-spacer'></div>", unsafe_allow_html=True)
        try:
            filter_container = st.container(border=True)
        except TypeError:
            filter_container = st.container()

        def _dash_parse_filter_dates(start_s, end_s):
            _sd = pd.to_datetime(start_s, format="%y%m%d", errors="coerce")
            _ed = pd.to_datetime(end_s, format="%y%m%d", errors="coerce")
            if pd.isna(_sd):
                _sd = pd.Timestamp("2000-01-01")
            if pd.isna(_ed):
                _ed = pd.Timestamp("2099-12-31")
            return _sd, _ed

        def _dash_staff_opts_from(df_src):
            _staff_raw = (
                sorted(df_src["담당자"].dropna().astype(str).unique())
                if not df_src.empty and "담당자" in df_src.columns
                else []
            )
            _staff_opts = [s for s in _staff_raw if s != "거래종료"]
            return ["거래종료"] + _staff_opts

        with filter_container:
            st.markdown(
                '<div id="dashboard-filter-bar" class="notranslate" translate="no" lang="ko"></div>',
                unsafe_allow_html=True,
            )
            st.markdown("<div id='sticky-marker' style='display:none;'></div>", unsafe_allow_html=True)
            st.markdown(
                """<style>
                div[class*="st-key-_dash_filter_clear_"],
                div[class*="st-key-_dash_reload_tab_"],
                div[class*="st-key-_dash_remember_tab_"],
                div[class*="st-key-_dash_repaint_tab_"] {
                  display: none !important; height: 0 !important; margin: 0 !important; padding: 0 !important;
                }
                </style>""",
                unsafe_allow_html=True,
            )
            st.button(
                "필터지우기적용",
                key="_dash_filter_clear_rerun_btn",
                on_click=_dash_on_filter_clear_rerun,
            )
            st.button(
                "필터지우기_담당자",
                key="_dash_filter_clear_staff_btn",
                on_click=_dash_on_filter_clear_staff,
            )
            st.button(
                "필터지우기_거래처",
                key="_dash_filter_clear_client_btn",
                on_click=_dash_on_filter_clear_client,
            )
            st.button(
                "필터지우기_품목",
                key="_dash_filter_clear_item_btn",
                on_click=_dash_on_filter_clear_item,
            )
            fc1, fc2, fc3, fc4, fc5 = st.columns([1, 1, 1.15, 1.35, 1.15])
            start_date = fc1.text_input("📅 조회 시작", "200101", key="dash_filter_start")
            end_date = fc2.text_input("📅 조회 종료", "261231", key="dash_filter_end")
            # 날짜 슬라이스: 담당자·거래처·품목만 바꿀 때 재필터하지 않음 (로직 동일, 로딩만 감소)
            _date_slice_sig = (
                start_date,
                end_date,
                sales_file_meta,
                _manual_staff_map_cache_token(),
            )
            if st.session_state.get("_dash_date_slice_sig") != _date_slice_sig:
                st.session_state["_dash_date_slice_sig"] = _date_slice_sig
                start_dt, end_dt = _dash_parse_filter_dates(start_date, end_date)
                st.session_state["_dash_date_slice_df"] = full_df[
                    (full_df["매출일_dt"] >= start_dt) & (full_df["매출일_dt"] <= end_dt)
                ]
            df_base_opts = st.session_state.get("_dash_date_slice_df", full_df)
            # 담당자 옵션: 날짜 슬라이스(+행수) 동일하면 재계산 생략. 빈 캐시로 고착되지 않게 행수 포함.
            _staff_opts_sig = (_date_slice_sig, int(len(df_base_opts)))
            if st.session_state.get("_dash_staff_opts_sig") != _staff_opts_sig:
                st.session_state["_dash_staff_opts_sig"] = _staff_opts_sig
                st.session_state["_dash_staff_opts_list"] = _dash_staff_opts_from(df_base_opts)
            _staff_opts = list(st.session_state.get("_dash_staff_opts_list") or [])

            @st.fragment
            def _dash_name_filter_fragment():
                """담당자·거래처·품목만 고친다. 보고 있는 탭 숫자만 다시 맞춘다."""
                global selected_staff, selected_client, selected_item, selected_client_names
                _dash_prepare_filter_widgets()
                _dash_reset_select_if_invalid(
                    _DASH_FILTER_STAFF_KEY, set(_staff_opts), _DASH_FILTER_ALL_STAFF
                )
                _staff_picked = fc3.selectbox(
                    "👤 담당자",
                    options=_staff_opts or [""],
                    index=None,
                    placeholder="담당자명 입력",
                    key=_DASH_FILTER_STAFF_KEY,
                    help="목록에서 고르세요. X로 지웁니다.",
                )
                selected_staff = (
                    []
                    if not _staff_picked or _staff_picked == _DASH_FILTER_ALL_STAFF
                    else [_staff_picked]
                )
                # 구 리스트 키와 동기화(다른 로직 호환, 위젯 키는 건드리지 않음)
                st.session_state["dash_filter_staff"] = list(selected_staff)
                _staff_slice_sig = (_date_slice_sig, tuple(selected_staff or ()))
                if st.session_state.get("_dash_staff_slice_sig") != _staff_slice_sig:
                    st.session_state["_dash_staff_slice_sig"] = _staff_slice_sig
                    st.session_state["_dash_staff_slice_df"] = (
                        df_base_opts[df_base_opts["담당자"].isin(selected_staff)]
                        if selected_staff
                        else df_base_opts
                    )
                df_staff_for_opts = st.session_state.get("_dash_staff_slice_df", df_base_opts)
                _client_opts_sig = (start_date, end_date, tuple(selected_staff or ()), int(len(df_staff_for_opts)))
                if st.session_state.get("_dash_client_opts_sig") != _client_opts_sig:
                    st.session_state["_dash_client_opts_sig"] = _client_opts_sig
                    if df_staff_for_opts.empty:
                        _client_opts = []
                    else:
                        _client_opts = list_filter_client_options(df_staff_for_opts)
                    if selected_staff and industry_staff_map:
                        _ind_clients = {
                            c
                            for c, s in industry_staff_map.items()
                            if s in selected_staff and c and not str(c).startswith(("z", "Z"))
                        }
                        if _ind_clients:
                            _client_opts = sorted(set(_client_opts) | _ind_clients)
                    st.session_state["_dash_client_opts_tuple"] = tuple(_client_opts)
                all_clients = st.session_state.get("_dash_client_opts_tuple") or ()
                _dash_coerce_multi_value(
                    _DASH_FILTER_CLIENT_KEY, _DASH_FILTER_ALL_CLIENT, all_clients
                )
                selected_client_raw = fc4.multiselect(
                    "🏢 거래처",
                    options=list(all_clients),
                    placeholder="거래처명 입력",
                    key=_DASH_FILTER_CLIENT_KEY,
                    help="여러 곳이면 합산합니다. 비우면 전체. 영업 종합 요약은 전체 그대로입니다.",
                )
                selected_client_names = _dash_clean_multi(
                    selected_client_raw, _DASH_FILTER_ALL_CLIENT
                )
                selected_client = _dash_client_label(selected_client_names)
                st.session_state["dash_filter_client"] = selected_client
                st.session_state["dash_filter_clients"] = list(selected_client_names)
                _client_slice_sig = (_staff_slice_sig, tuple(selected_client_names))
                if st.session_state.get("_dash_client_slice_sig") != _client_slice_sig:
                    st.session_state["_dash_client_slice_sig"] = _client_slice_sig
                    st.session_state["_dash_client_slice_df"] = (
                        filter_df_by_selected_client(df_staff_for_opts, selected_client_names)
                        if selected_client_names
                        else df_staff_for_opts
                    )
                df_client_for_opts = st.session_state.get("_dash_client_slice_df", df_staff_for_opts)
                # 품목 옵션 캐시 (담당자+거래처+행수)
                _item_opts_sig = (
                    _client_opts_sig,
                    tuple(selected_client_names),
                    int(len(df_client_for_opts)),
                )
                if st.session_state.get("_dash_item_opts_sig") != _item_opts_sig:
                    st.session_state["_dash_item_opts_sig"] = _item_opts_sig
                    if df_client_for_opts.empty or "품목명" not in df_client_for_opts.columns:
                        st.session_state["_dash_item_opts_tuple"] = ()
                    else:
                        st.session_state["_dash_item_opts_tuple"] = tuple(
                            sorted(df_client_for_opts["품목명"].astype(str).unique())
                        )
                available_items = list(st.session_state.get("_dash_item_opts_tuple", ()))
                _dash_coerce_multi_value(
                    _DASH_FILTER_ITEM_KEY, _DASH_FILTER_ALL_ITEM, available_items
                )
                _item_picked = fc5.multiselect(
                    "📦 품목명",
                    options=available_items,
                    placeholder="품목명 입력",
                    key=_DASH_FILTER_ITEM_KEY,
                    help="여러 품목이면 합산합니다. 비우면 전체. 영업 종합 요약은 전체 그대로입니다.",
                )
                selected_item = _dash_clean_multi(_item_picked, _DASH_FILTER_ALL_ITEM)
                st.session_state["dash_filter_items"] = list(selected_item)
                try:
                    from streamlit.runtime.scriptrunner_utils.script_run_context import (
                        ThreadState,
                        get_script_run_ctx,
                    )

                    _ctx = get_script_run_ctx()
                    _queue = list(getattr(_ctx, "fragment_ids_this_run", None) or [])
                    _fid = ThreadState.get().fragment_id
                except Exception:
                    _queue, _fid = [], None
                if _fid and _fid in _queue:
                    _dash_refresh_name_view(
                        selected_staff, selected_client, selected_item
                    )
                    _dash_replay_open_tab(
                        selected_staff, selected_client, selected_item
                    )
                else:
                    st.session_state["_dash_name_replay_prev"] = (
                        tuple(selected_staff or ()),
                        selected_client or "전체 거래처",
                        tuple(selected_item or ()),
                    )
                return selected_staff, selected_client, selected_item, df_client_for_opts

            (
                selected_staff,
                selected_client,
                selected_item,
                df_client_for_opts,
            ) = _dash_name_filter_fragment()
            if _is_streamlit_cloud():
                dev_caption(
                    f"Cloud · 로컬동일 · nativeTabs · Mini가로세로 · expand-all · bind{_DASH_FILTER_BIND_VER}"
                )
            else:
                dev_caption(
                    f"Local · 통합12탭 · nativeTabs · Mini가로세로 · expand-all · bind{_DASH_FILTER_BIND_VER}"
                )

            df_base = df_base_opts
            # 영업 종합 요약은 df_base(날짜만)와 공통 피벗을 쓴다. 거래처·품목 다중 선택은 넣지 않는다.
            # df_staff_for_opts 와 동일 조건 → 거래처 필터 1회만 (중복 연산 제거, 결과 동일)
            df_client_filtered = df_client_for_opts
            df_f = (
                df_client_filtered[df_client_filtered["품목명"].isin(selected_item)]
                if selected_item
                else df_client_filtered
            )
            _manual_tok = _manual_staff_map_cache_token()
            # 공통(날짜) 피벗: 거래처·담당자·품목 변경 시 재사용
            _base_ck = _dash_base_pivot_cache_key(
                start_date, end_date, sales_file_meta, _manual_tok
            )
            _base_store = st.session_state.setdefault("_dash_base_pivot_store", {})
            if _base_ck not in _base_store:
                _base_store[_base_ck] = _dash_compute_base_pivot_bundle(
                    df_base, full_df, all_months
                )
                while len(_base_store) > 8:
                    _base_store.pop(next(iter(_base_store)))
            _bb = _base_store[_base_ck]
            # 거래처·품목 피벗만 필터 조합별 캐시
            _pivot_ck = _dash_pivot_cache_key(
                _dash_client_cache_token(selected_client_names),
                selected_staff,
                selected_item,
                start_date,
                end_date,
                sales_file_meta,
                _manual_tok,
            )
            _pivot_store = st.session_state.setdefault("_dash_pivot_store", {})
            if _pivot_ck not in _pivot_store:
                _pivot_store[_pivot_ck] = _dash_compute_client_pivot_bundle(
                    df_client_filtered, df_f, _bb["years"], all_months
                )
                while len(_pivot_store) > 32:
                    _pivot_store.pop(next(iter(_pivot_store)))
            _cb = _pivot_store[_pivot_ck]
            _pb = dict(_bb)
            _pb.update(_cb)
            years = _pb["years"]
            desired_order = _pb["desired_order"]
            pivot_m_total = _pb["pivot_m_total"]
            client_item_qty_pivot = _pb["client_item_qty_pivot"]
            sales_p = _pb["sales_p"]
            qty_p = _pb["qty_p"]
            unit_price_p = _pb["unit_price_p"]
            pivot_m_client = _pb.get("pivot_m_client")
            if pivot_m_client is None:
                pivot_m_client = _yearly_monthly_pivot(
                    df_client_filtered, all_months, years
                )
                _cb["pivot_m_client"] = pivot_m_client
            staff_pivot = _pb["staff_pivot"]
            df_detail = _pb["df_detail"]
            cur_month_sales_total = _pb["cur_month_sales_total"]
            prev_month_sales_total = _pb["prev_month_sales_total"]
            mom_rate_total = _pb["mom_rate_total"]
            avg_monthly_sales_total = _pb["avg_monthly_sales_total"]
            avg_rate_total = _pb["avg_rate_total"]
            latest_month_str_total = _pb["latest_month_str_total"]
            cur_month_sales_client = _pb["cur_month_sales_client"]
            prev_month_sales_client = _pb["prev_month_sales_client"]
            mom_rate_client = _pb["mom_rate_client"]
            avg_monthly_sales_client = _pb["avg_monthly_sales_client"]
            avg_rate_client = _pb["avg_rate_client"]
            latest_month_str_client = _pb["latest_month_str_client"]
    else:
        cur_month_sales_total = prev_month_sales_total = mom_rate_total = avg_monthly_sales_total = avg_rate_total = 0.0
        latest_month_str_total = "-"
        cur_month_sales_client = prev_month_sales_client = mom_rate_client = avg_monthly_sales_client = avg_rate_client = 0.0
        latest_month_str_client = "-"
    # 담당자 채권은 거래처와 무관. 거래처만 바꿀 때 full_df 재스캔하지 않는다.
    _debt_data_sig = (
        st.session_state.get("_debt_applied_sha") or debt_bytes_fingerprint(debt_bytes),
        debt_frame_fingerprint(debt_df),
    )
    _debt_staff_sig = (tuple(selected_staff or ()), _debt_data_sig)
    # 표 키가 없으면 sig가 같아도 재구성 (불러오기 후 빈화면 방지)
    _debt_staff_missing = "_dash_staff_debt_df" not in st.session_state
    if (
        st.session_state.get("_dash_debt_staff_sig") != _debt_staff_sig
        or _debt_staff_missing
    ):
        st.session_state["_dash_debt_staff_sig"] = _debt_staff_sig
        if not debt_df.empty:
            if selected_staff:
                valid_staff_clients = full_df[full_df["담당자"].isin(selected_staff)]["거래처"].unique()
                st.session_state["_dash_staff_debt_df"] = debt_df[
                    debt_df["거래처"].isin(valid_staff_clients)
                ]
            else:
                st.session_state["_dash_staff_debt_df"] = debt_df
        else:
            st.session_state["_dash_staff_debt_df"] = pd.DataFrame()
    staff_debt_df = st.session_state.get("_dash_staff_debt_df", pd.DataFrame())
    _debt_filter_sig = (_debt_staff_sig, tuple(selected_client_names or ()))
    _debt_filter_missing = "_dash_filtered_debt_df" not in st.session_state
    if (
        st.session_state.get("_dash_debt_filter_sig") != _debt_filter_sig
        or _debt_filter_missing
    ):
        st.session_state["_dash_debt_filter_sig"] = _debt_filter_sig
        st.session_state["_dash_filtered_debt_df"] = _dash_slice_debt(
            staff_debt_df, selected_client_names
        )
    filtered_debt_df = st.session_state.get("_dash_filtered_debt_df", pd.DataFrame())
    client_addr = _dash_format_client_address(selected_client_names, addr_dict)
    st.sidebar.markdown("---")
    st.sidebar.subheader("📥 엑셀 내보내기")
    _excel_sig = (
        selected_client,
        tuple(selected_staff or []),
        tuple(selected_item or []),
        str(st.session_state.get("dash_filter_start", "")),
        str(st.session_state.get("dash_filter_end", "")),
        latest_update_str,
        int(len(df_base)),
        float(df_base["매출액"].sum()) if not df_base.empty else 0.0,
        int(len(filtered_debt_df)),
    )
    if st.session_state.get("_dash_excel_sig") != _excel_sig:
        st.session_state.pop("_dash_excel_bytes", None)
    _excel_ready = bool(
        st.session_state.get("_dash_excel_sig") == _excel_sig
        and st.session_state.get("_dash_excel_bytes")
    )
    if st.sidebar.button(
        "📊 엑셀 파일 준비",
        key="dash_excel_prepare",
        use_container_width=True,
        help="현재 검색 조건으로 시트별 엑셀을 만듭니다.",
    ):
        with st.spinner("엑셀 생성 중…"):
            _sheets_dict = {
                "연도별_월매출(만원)": (pivot_m_total, True),
                "거래처별_품목별사용량": (client_item_qty_pivot, True),
                "선택거래처_품목별_매출액(만원)": (sales_p / 10000, True),
                "선택거래처_품목별_출고량": (qty_p, True),
                "선택거래처_품목별_적용단가": (unit_price_p, True),
                "담당자별_매출(만원)": (staff_pivot, True),
                "상세거래내역": (df_detail, False),
            }
            if not filtered_debt_df.empty:
                _sheets_dict["채권관리_현황"] = (filtered_debt_df, False)
            st.session_state["_dash_excel_sig"] = _excel_sig
            st.session_state["_dash_excel_bytes"] = convert_dfs_to_excel(_sheets_dict)
            _excel_ready = True
    if _excel_ready:
        st.sidebar.download_button(
            label="⬇️ 전체 분석 시트별 엑셀 다운로드",
            data=st.session_state["_dash_excel_bytes"],
            file_name="통합영업분석_시트별보고서.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    elif st.session_state.get("_dash_excel_sig") and st.session_state.get("_dash_excel_sig") != _excel_sig:
        st.sidebar.caption("검색 조건이 바뀌었습니다. 「엑셀 파일 준비」를 다시 눌러 주세요.")
    else:
        st.sidebar.caption("엑셀은 「엑셀 파일 준비」 후 다운로드 (거래처 지정 시 자동 생성 안 함)")
    st.sidebar.subheader("📽️ PPT 내보내기")
    _ppt_sig = (
        selected_client,
        tuple(sorted(selected_staff)),
        latest_update_str,
        latest_month_str_total,
    )
    if st.session_state.get("ppt_gen_sig") != _ppt_sig:
        st.session_state["ppt_ready_bytes"] = None
    try:
        if st.sidebar.button("📽️ PPT 생성", key="gen_dashboard_ppt", use_container_width=True):
            with st.spinner("PPT 파일 생성 중..."):
                tot_sales_val_export = df_base["매출액"].sum() / 10000 if not df_base.empty else 0.0
                cur_sales_val_export = cur_month_sales_total / 10000
                pivot_m_client_export = (
                    pivot_m_client
                    if pivot_m_client is not None
                    else _yearly_monthly_pivot(df_client_filtered, all_months, years)
                )
                st.session_state["ppt_ready_bytes"] = convert_dashboard_to_ppt(
                    latest_update_str,
                    selected_client,
                    tuple(selected_staff),
                    latest_month_str_total,
                    tot_sales_val_export,
                    cur_sales_val_export,
                    mom_rate_total,
                    avg_rate_total,
                    pivot_m_total,
                    pivot_m_client_export,
                    client_item_qty_pivot,
                    sales_p,
                    qty_p,
                    staff_pivot,
                    df_detail,
                    filtered_debt_df,
                    df_base,
                    df_tank,
                    df_vaporizer,
                    df_integrated,
                    tuple(all_months),
                    tuple(years),
                    tuple(target_items),
                )
                st.session_state["ppt_gen_sig"] = _ppt_sig
        if st.session_state.get("ppt_ready_bytes") and st.session_state.get("ppt_gen_sig") == _ppt_sig:
            st.sidebar.download_button(
                label="⬇️ PPT 다운로드",
                data=st.session_state["ppt_ready_bytes"],
                file_name=f"통합영업분석_전체탭_{datetime.date.today().strftime('%Y%m%d')}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True,
                key="dl_dashboard_ppt",
            )
        elif st.session_state.get("ppt_gen_sig") and st.session_state.get("ppt_gen_sig") != _ppt_sig:
            st.sidebar.caption("검색 조건이 변경되었습니다. PPT를 다시 생성해 주세요.")
    except ImportError:
        st.sidebar.warning("PPT 내보내기: `pip install python-pptx kaleido` 설치 후 이용하세요.")
    except Exception as exc:
        st.sidebar.error(f"PPT 생성 오류: {exc}")
    # 담당자·거래처·품목 필터가 바뀌면 보고 있는 관련 탭만 다시 그린다. 나머지는 탭 이동 때 연다.
    _dash_note_filter_change_for_heavy_tabs()
    _dash_mark_tabs_skipped(bool(st.session_state.get("_dash_filter_changed_flag")))
    _DASH_CLOUD_TABS = _dash_cloud_merged_tabs()
    _biz_local = not _is_streamlit_cloud()
    _dash_tab_labels = [
        "📌 영업 종합 요약",
        "🏢 거래처 분석",
        "📦 품목 및 단가 분석",
        "👤 담당자 & 상세내역",
        "📌 채권 관리",
        "📍 카카오맵",
        "🏭 설비 재고 현황",
        "🛢️ 통합 탱크 재고",
        "📈 수익성 분석",
        "📝 일일업무일지",
        "🔎 시장조사",
        "📨 메일",
        "📆 구글캘린더",
    ]
    if _biz_local:
        _dash_tab_labels.append("📄 견적서")
        _dash_tab_labels.append("📊 분기 사업분석")
        _dash_tab_labels.append("📑 사업계획서")
    for _dash_i in range(len(_dash_tab_labels)):
        st.button(
            "탭불러오기",
            key=f"_dash_reload_tab_{_dash_i}",
            on_click=_dash_force_open_tab,
            args=(_dash_i,),
        )
    _dash_tab_objs = st.tabs(_dash_tab_labels)
    tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8, tab9, tab10, tab11, tab12, tab13 = _dash_tab_objs[:13]
    tab_quote = _dash_tab_objs[13] if _biz_local else None
    tab_biz = _dash_tab_objs[14] if _biz_local else None
    tab_proposal = _dash_tab_objs[15] if _biz_local else None
    # sticky/plotly 스크립트: 필터 rerun마다 재주입하면 로딩감 증가 → 버전 1회만 (맥·iPad 동일, UI 무손실)
    # 활성 탭 cookie 스크립트도 1회만 (리스너는 parent document에 유지)
    _STICKY_INJECT_VER = 101
    _ACTIVE_TAB_INJECT_VER = 23
    if st.session_state.pop("_dash_after_drive_boot", False):
        st.session_state["_dash_sticky_inject_ver"] = None
    if st.session_state.get("_dash_sticky_inject_ver") != _STICKY_INJECT_VER:
        inject_sticky_tabs_script()
        inject_ipad_plotly_controls()
        st.session_state["_dash_sticky_inject_ver"] = _STICKY_INJECT_VER
        st.session_state["_ipad_sticky_injected"] = True
        st.session_state["_ipad_sticky_ver"] = 47
    if st.session_state.get("_dash_active_tab_inject_ver") != _ACTIVE_TAB_INJECT_VER:
        inject_dash_active_tab_cookie_script(
            min_tabs=13, heavy_indices=(9, 10, 11)
        )
        st.session_state["_dash_active_tab_inject_ver"] = _ACTIVE_TAB_INJECT_VER
        st.session_state["_dash_cloud_active_tab_inject_ver"] = _ACTIVE_TAB_INJECT_VER
    # Tab 1: 📌 영업 종합 요약
    with tab1:
        if _dash_skip_inactive_on_filter(0):
            _dash_inactive_tab_keep(0)
        else:
            def _dash_body_0():
                def _tab1_vat_main() -> None:
                    """부가세 칩+매출 금액. 필터 fragment 안에서 그려 클릭 시 탭 금액이 같이 바뀐다."""
                    _cur_year_total = str(years[0]) if years else ""
                    if not df_base.empty and _cur_year_total and "연도" in df_base.columns:
                        _cur_year_sales_total = df_base.loc[df_base["연도"].astype(str) == _cur_year_total, "매출액"].sum()
                    else:
                        _cur_year_sales_total = 0.0
                    _vat_lbl = "부가세 포함" if _dash_vat_mode() == "inclusive" else "부가세 별도"
                    tot_sales_val = _scale_sales_money(_cur_year_sales_total / 10000)
                    _tot_label_total = (
                        f"{_cur_year_total}년 누적 매출 ({_vat_lbl})"
                        if _cur_year_total
                        else f"당해년도 누적 매출 ({_vat_lbl})"
                    )
                    cur_sales_val = _scale_sales_money(cur_month_sales_total / 10000)
                    t1_c1, t1_c2 = st.columns([1.2, 1.8], vertical_alignment="center")
                    with t1_c1:
                        _dash_label_with_xlsx(
                            "<div class='sub-header dashboard-tab-panel-head'>📊 전체 영업 주요 실적 지표</div>",
                            key="t1_kpi",
                            df=pd.DataFrame(
                                {
                                    "지표": [
                                        _tot_label_total,
                                        f"최근 월 매출 ({latest_month_str_total})",
                                        "전월 대비 (MoM)",
                                        "월평균 대비 증감",
                                    ],
                                    "값": [
                                        f"{tot_sales_val:,.0f} 만원",
                                        f"{cur_sales_val:,.0f} 만원",
                                        f"{mom_rate_total:+.0f}%",
                                        f"{avg_rate_total:+.0f}%",
                                    ],
                                }
                            ),
                            file_name="T1_주요실적지표.xlsx",
                            hide_index=True,
                            sheet="주요실적",
                        )
                    with t1_c2:
                        _render_vat_chips(latest_update_str, "t1")

                    m1, m2, m3, m4 = st.columns(4)
                    m1.markdown(f"<div class='metric-box'><div class='metric-label'>{_tot_label_total}</div><div class='metric-value'>{tot_sales_val:,.0f} 만원</div></div>", unsafe_allow_html=True)
                    m2.markdown(f"<div class='metric-box'><div class='metric-label'>최근 월 매출 ({latest_month_str_total})</div><div class='metric-value'>{cur_sales_val:,.0f} 만원</div></div>", unsafe_allow_html=True)
                    m3.markdown(f"<div class='metric-box'><div class='metric-label'>전월 대비 (MoM)</div><div class='metric-value' style='color:{'#E11D48' if mom_rate_total < 0 else '#2563EB'};'>{mom_rate_total:+.0f}%</div></div>", unsafe_allow_html=True)
                    m4.markdown(f"<div class='metric-box'><div class='metric-label'>월평균 대비 증감</div><div class='metric-value' style='color:{'#E11D48' if avg_rate_total < 0 else '#2563EB'};'>{avg_rate_total:+.0f}%</div></div>", unsafe_allow_html=True)
                    _pvt_show = _scale_sales_money(pivot_m_total)
                    pivot_m_total_disp = get_display_df_with_sum(_pvt_show, "연간 합계")
                    _t1_month_styled = style_with_sum(pivot_m_total_disp, "{:,.0f}", "Blues", axis=None)
                    _t1_month_fig = create_stacked_bar_chart(_pvt_show, title_text="")
                    _dash_label_with_xlsx(
                        f"<div class='sub-header dashboard-tab-panel-head'>📊 전체 영업 연도별 월 매출 추이 ({_vat_lbl}, 만원)</div>",
                        key="t1_month",
                        styler=_t1_month_styled,
                        file_name="연도별_월매출.xlsx",
                        sheet="연도별월매출",
                        fig=_t1_month_fig,
                        graph_name="연도별_월매출.png",
                    )
                    col_left, col_right = st.columns([1, 1])
                    with col_left:
                        st.dataframe(_t1_month_styled, use_container_width=True, height=460)
                    with col_right:
                        render_plotly_chart(
                            _t1_month_fig,
                            use_container_width=True, key="tab1_total_chart"
                        )

    
                    st.markdown("---")
                    _tab1_bulk4_ensure_pack(
                        df_base,
                        target_items,
                        all_months,
                        years,
                        latest_update_str,
                    )
                    render_tab1_bulk4_item_panel()

                    st.markdown("---")
                    st.markdown(
                        f"<div class='sub-header dashboard-tab-panel-head'>🏭 업종별(분류별) 상세 분석 ({_vat_lbl})</div>",
                        unsafe_allow_html=True,
                    )

                    if "업종" in df_base.columns:
                        # 담당자 지정 UI와 동일 패턴 — 미분류 거래처를 표에서 골라 업종 지정
                        _ind_editor_src = full_df if (full_df is not None and not full_df.empty) else df_base
                        _render_industry_classification_editors(
                            _ind_editor_src, ind_dict=industry_dict
                        )

                        available_industries = sorted(list(df_base["업종"].unique()))
    
                        if len(available_industries) == 1 and available_industries[0] == "미분류":
                            st.info("💡 현재 모든 거래처가 '미분류' 상태입니다. 왼쪽 사이드바에서 '🏢 거래처 업종 분류 (CSV)' 파일을 업로드하시면 정확한 업종별 상세 분석이 가능합니다.")
        
                        if available_industries:
                            ind_col1, ind_col2 = st.columns([1, 1])
                            with ind_col1:
                                selected_industry = st.selectbox("🔍 분석할 업종(분류) 선택", available_industries, key="industry_selectbox")
                            with ind_col2:
                                selected_ind_metric = st.radio("📊 분석 지표 선택", ["매출액 (만원)", "출고량", "총매출 대비 비중 (%)"], horizontal=True, key="industry_metric_radio")
        
                            ind_pivot = _dash_memo(
                                "_dash_ind_pivot",
                                (
                                    selected_industry,
                                    selected_ind_metric,
                                    tuple(all_months),
                                    tuple(str(y) for y in years),
                                    str(start_date),
                                    str(end_date),
                                    sales_file_meta,
                                    int(len(df_base)),
                                ),
                                lambda: _industry_pivot_compute(
                                    df_base,
                                    selected_industry,
                                    selected_ind_metric,
                                    all_months,
                                    years,
                                ),
                            )
            
                            if "매출액" in selected_ind_metric:
                                ind_pivot = _scale_sales_money(ind_pivot)
                            ind_pivot_disp = get_display_df_with_sum(ind_pivot, "연간 합계")
                            if "비중" in selected_ind_metric:
                                _ind_styled = style_with_sum(ind_pivot_disp, "{:,.1f}%", "Purples", axis=None)
                                y_suf_i, y_fmt_i = "%", ",.1f"
                                _ind_tbl_key = "ind_table_pct"
                            elif "출고량" in selected_ind_metric:
                                _ind_styled = style_with_sum(ind_pivot_disp, "{:,.1f}", "Greens", axis=None)
                                y_suf_i, y_fmt_i = " 천", ",.1f"
                                _ind_tbl_key = "ind_table_qty"
                            else:
                                _ind_styled = style_with_sum(ind_pivot_disp, "{:,.0f}", "Blues", axis=None)
                                y_suf_i, y_fmt_i = " 만원", ",.0f"
                                _ind_tbl_key = "ind_table_amt"
                            _ind_fig = create_stacked_bar_chart(
                                ind_pivot, title_text="", y_suffix=y_suf_i, y_format=y_fmt_i
                            )
                            _ind_metric_lbl = selected_ind_metric
                            if "매출액" in str(selected_ind_metric):
                                _ind_metric_lbl = f"{selected_ind_metric} · {_vat_lbl}"
                            _dash_label_with_xlsx(
                                f"<div style='font-size:14px;font-weight:700;color:#334155;margin:0 0 6px'>"
                                f"{html.escape(str(selected_industry))} · {html.escape(str(_ind_metric_lbl))}</div>",
                                key="t1_ind",
                                styler=_ind_styled,
                                file_name="T1_업종별상세.xlsx",
                                sheet="업종별",
                                fig=_ind_fig,
                                graph_name="T1_업종별상세.png",
                            )
                            i_col_left2, i_col_right2 = st.columns([1, 1])
                            with i_col_left2:
                                st.caption("💡 표의 행(월)을 클릭하면 아래 '업종별 매출 비중' 도넛 차트의 기준 월이 변경됩니다.")
                                def _on_ind_row_select() -> None:
                                    ev = st.session_state.get(_ind_tbl_key)
                                    try:
                                        rows = list(getattr(getattr(ev, "selection", None), "rows", None) or [])
                                    except Exception:
                                        rows = []
                                    if not rows:
                                        return
                                    try:
                                        sel_month = ind_pivot_disp.index[rows[0]]
                                    except Exception:
                                        return
                                    if sel_month in all_months:
                                        st.session_state["top30_month"] = sel_month
                                        try:
                                            st.query_params["top30_month"] = sel_month
                                        except Exception:
                                            pass

                                ind_ev = st.dataframe(
                                    _ind_styled,
                                    use_container_width=True,
                                    height=460,
                                    on_select=_on_ind_row_select,
                                    selection_mode="single-row",
                                    key=_ind_tbl_key,
                                )
                    
                                # 행(월) 클릭 시 도넛 차트 월(top30_month) 강제 업데이트
                                if ind_ev and ind_ev.selection.rows:
                                    sel_idx = ind_ev.selection.rows[0]
                                    sel_month = ind_pivot_disp.index[sel_idx]
                    
                                    if sel_month in all_months and st.session_state.get("top30_month") != sel_month:
                                        st.session_state["top30_month"] = sel_month
                                        try:
                                            st.query_params["top30_month"] = sel_month
                                        except Exception:
                                            pass
                        
                            with i_col_right2:
                                render_plotly_chart(
                                    _ind_fig,
                                    use_container_width=True, key="tab1_industry_chart"
                                )
                            st.markdown("<br>", unsafe_allow_html=True)
                            with st.expander(f"📂 [{selected_industry}] 소속 거래처 상세 데이터 파보기 (클릭하여 펼치기)", expanded=False):
                                df_ind_detail = df_base[df_base["업종"] == selected_industry]
            
                                if not df_ind_detail.empty:
                                    ind_client_pivot = _scale_sales_money(
                                    df_ind_detail.pivot_table(index="거래처", columns="연도", values="매출액", aggfunc="sum").fillna(0) / 10000
                                )
                
                                    avail_years_ind = sorted([y for y in ind_client_pivot.columns if str(y).isdigit()])
                                    ind_client_pivot = ind_client_pivot.reindex(columns=avail_years_ind, fill_value=0)
                                    ind_client_pivot["총 누적매출"] = ind_client_pivot.sum(axis=1)
                                    ind_client_pivot = ind_client_pivot.sort_values(by="총 누적매출", ascending=False)
                
                                    ind_client_pivot_disp = get_display_df_with_sum(ind_client_pivot, "합계")
                                    st.dataframe(style_with_sum(ind_client_pivot_disp, "{:,.0f}", "Blues", axis=None), use_container_width=True, height=280)
                
                                    st.markdown("<hr style='margin: 15px 0px; border-top: 1px dashed #E2E8F0;'>", unsafe_allow_html=True)
                
                                    ind_clients = _industry_detail_client_options(
                                        selected_industry, df_ind_detail["거래처"].unique()
                                    )
                                    ind_all_label = _industry_all_client_label(selected_industry)
                
                                    c1, c2, c3 = st.columns([1, 1, 1])
                                    with c1:
                                        sel_ind_client = st.selectbox(
                                            f"🏢 [{selected_industry}] 거래처 선택",
                                            ind_clients,
                                            key="ind_client_sel",
                                            help=f"맨 위 '{ind_all_label}'을 고르면 이 업종 소속 전체를 합산합니다.",
                                        )
                                    df_target_client = _industry_detail_target_df(
                                        df_ind_detail, selected_industry, sel_ind_client
                                    )
                                    with c2:
                                        client_items = sorted(
                                            df_target_client["품목명"].dropna().astype(str).unique()
                                        ) if df_target_client is not None and not df_target_client.empty else []
                                        sel_ind_item = st.selectbox(
                                            "📦 품목 선택",
                                            client_items if client_items else ["없음"],
                                            key="ind_item_sel",
                                        )
                                    with c3:
                                        sel_ind_sub_metric = st.radio(
                                            "📊 지표 선택",
                                            ["매출액 (만원)", "출고량", "총매출 대비 비중 (%)"],
                                            horizontal=True,
                                            key="ind_sub_metric",
                                        )

                                    # 거래처(전체)일 때만 · 고른 품목을 쓰는 거래처로 한 번 더 좁힌다.
                                    sel_item_user = ind_all_label
                                    if (
                                        sel_ind_client == ind_all_label
                                        and client_items
                                        and str(sel_ind_item or "") not in ("", "없음")
                                    ):
                                        item_users = _industry_item_user_clients(
                                            df_target_client, sel_ind_item
                                        )
                                        item_user_opts = _industry_item_user_options(
                                            selected_industry, item_users
                                        )
                                        _item_user_search = st.text_input(
                                            f"🔍 [{sel_ind_item}] 사용 거래처 검색",
                                            value="",
                                            placeholder="예: 코오롱글로벌",
                                            key="ind_item_user_search",
                                            help="목록이 길 때 거래처명으로 좁힙니다.",
                                        )
                                        _iu_q = str(_item_user_search or "").strip()
                                        _item_user_opts_view = item_user_opts
                                        if _iu_q:
                                            _item_user_opts_view = [
                                                item_user_opts[0]
                                            ] + [
                                                n
                                                for n in item_user_opts[1:]
                                                if _iu_q.lower() in str(n).lower()
                                            ]
                                            st.caption(
                                                f"검색 결과: **{max(len(_item_user_opts_view) - 1, 0)}** / "
                                                f"전체 {max(len(item_user_opts) - 1, 0)}곳"
                                            )
                                            if len(_item_user_opts_view) <= 1:
                                                # 현재 필터 목록에 없을 때 · 업종 전체(필터 전)에서 같은 품목 사용처 힌트
                                                _hint_users = []
                                                try:
                                                    _hint_users = _industry_item_user_clients(
                                                        df_ind_detail, sel_ind_item
                                                    )
                                                    if not _hint_users and full_df is not None and not full_df.empty:
                                                        _full_ind = full_df[
                                                            full_df["업종"].astype(str).str.strip()
                                                            == str(selected_industry).strip()
                                                        ]
                                                        _hint_users = _industry_item_user_clients(
                                                            _full_ind, sel_ind_item
                                                        )
                                                except Exception:
                                                    _hint_users = []
                                                _hint_hits = [
                                                    n
                                                    for n in _hint_users
                                                    if _iu_q.lower() in str(n).lower()
                                                ]
                                                if _hint_hits:
                                                    st.warning(
                                                        "현재 「사용 거래처」 목록에는 없지만, "
                                                        f"업종·품목 데이터에는 있습니다: {', '.join(_hint_hits[:8])}. "
                                                        "상단 기간/담당자 필터를 확인하거나 "
                                                        "『업종 미반영·누락 의심 거래처』에서 이름을 보정하세요."
                                                    )
                                                else:
                                                    st.warning(
                                                        f"'{_iu_q}' 검색 결과가 없습니다. "
                                                        "『이미 지정된 기존 거래처』·『업종 미반영·누락 의심』에서 "
                                                        "업종/거래처명 불일치를 확인하세요."
                                                    )
                                        _cur_iu = st.session_state.get("ind_item_user_sel")
                                        if _cur_iu not in _item_user_opts_view:
                                            st.session_state["ind_item_user_sel"] = _item_user_opts_view[0]
                                        sel_item_user = st.selectbox(
                                            f"🏢 [{sel_ind_item}] 사용 거래처",
                                            _item_user_opts_view,
                                            key="ind_item_user_sel",
                                            help=(
                                                f"'{ind_all_label}'일 때만 나옵니다. "
                                                "이 품목을 쓰는 거래처만 보여 줍니다."
                                            ),
                                        )
                                        if sel_item_user != ind_all_label:
                                            df_target_client = df_target_client[
                                                df_target_client["거래처"] == sel_item_user
                                            ]

                                    if sel_ind_client == ind_all_label:
                                        if sel_item_user == ind_all_label:
                                            st.caption(
                                                f"📌 **{ind_all_label}** · 소속 거래처를 합산한 품목별 월 매출·출고량입니다."
                                            )
                                        else:
                                            st.caption(
                                                f"📌 **{ind_all_label}** → **{sel_item_user}** · "
                                                f"품목 [{sel_ind_item}] 사용 거래처만 표시합니다."
                                            )
                                    if client_items:
                                        sub_item_pivot = cached_get_item_pivot(
                                            df_target_client,
                                            sel_ind_item,
                                            sel_ind_sub_metric,
                                            all_months,
                                            years,
                                        )
                                        if "매출액" in sel_ind_sub_metric:
                                            sub_item_pivot = _scale_sales_money(sub_item_pivot)

                                        sc1, sc2 = st.columns([1, 1])
                                        with sc1:
                                            sub_item_pivot_disp = get_display_df_with_sum(sub_item_pivot, "연간 합계")
                                            if "비중" in sel_ind_sub_metric:
                                                st.dataframe(style_with_sum(sub_item_pivot_disp, "{:,.1f}%", "Purples", axis=None), use_container_width=True, height=410)
                                                y_suf_sub, y_fmt_sub = "%", ",.1f"
                                            elif "출고량" in sel_ind_sub_metric:
                                                if sel_ind_item in target_items:
                                                    y_suf_sub, y_fmt_sub = " 천kg", ",.1f"
                                                elif "LPG" in str(sel_ind_item).upper():
                                                    y_suf_sub, y_fmt_sub = " kg", ",.0f"
                                                else:
                                                    y_suf_sub, y_fmt_sub = " 개(병)", ",.0f"
                                                st.dataframe(style_with_sum(sub_item_pivot_disp, f"{{:{y_fmt_sub}}}", "Greens", axis=None), use_container_width=True, height=410)
                                            else:
                                                st.dataframe(style_with_sum(sub_item_pivot_disp, "{:,.0f}", "Blues", axis=None), use_container_width=True, height=410)
                                                y_suf_sub, y_fmt_sub = " 만원", ",.0f"
                            
                                        with sc2:
                                            render_plotly_chart(
                                                create_stacked_bar_chart(sub_item_pivot, title_text="", y_suffix=y_suf_sub, y_format=y_fmt_sub),
                                                use_container_width=True, key="ind_client_sub_chart"
                                            )
                    st.markdown("---")
                    st.markdown(
                        "<div class='sub-header dashboard-tab-panel-head'>🏆 당해년도 상위 30위 거래처 실적 (1월~12월) 및 업종 비중 · 월 헤더 클릭</div>",
                        unsafe_allow_html=True,
                    )

                    if not df_base.empty:
                        current_year_str = str(df_base["연도"].max())
                        df_curr_year = df_base[df_base["연도"] == current_year_str]
                        if not df_curr_year.empty:
                            latest_dt = df_curr_year["매출일_dt"].max()
                            latest_m = latest_dt.strftime("%m월")
                            # 월 선택 → 해당 월 순위·도넛만 변경 (집계 로직 무손실)
                            inject_top30_month_bridge()
                            if "top30_month" not in st.session_state:
                                st.session_state["top30_month"] = latest_m
                            try:
                                qp_m = st.query_params.get("top30_month", None)
                                if isinstance(qp_m, list):
                                    qp_m = qp_m[0] if qp_m else None
                                if qp_m is not None:
                                    qp_m = urllib.parse.unquote(str(qp_m))
                                    if qp_m in all_months:
                                        st.session_state["top30_month"] = qp_m
                            except Exception:
                                pass
                            if st.session_state.get("top30_month") not in all_months:
                                st.session_state["top30_month"] = latest_m
                            rank_m = st.session_state["top30_month"]
                            rank_month_label = f"{current_year_str}년 {rank_m}"
                            # top30-section-flag: iPad CSS 스택용 마커 (맥 레이아웃/데이터 무손실)
                            # 상단 연도별 월매출 표·그래프와 동일: 1:1 열, 높이 460
                            _TOP30_H = 460
                            with st.container():
                                st.markdown("<div class='top30-section-flag' style='display:none'></div>", unsafe_allow_html=True)
                                p_col1, p_col2 = st.columns([1, 1])
                                with p_col1:
                                    st.markdown(
                                        f"<div style='font-size: 14px; font-weight: 600; color: #334155; margin: 0 0 8px; min-height: 22px; line-height: 1.4;'>"
                                        f"🥇 [{rank_month_label} 기준] 상위 30위 거래처 월별 실적 ({_vat_lbl}, 만원)"
                                        f"<span style='font-size:12px;font-weight:500;color:#64748B;margin-left:8px;'>"
                                        f"{'← 월 선택 또는 표 헤더 클릭' if is_touch_ui() else '← 월 버튼 또는 표 헤더 클릭'}"
                                        f"</span></div>",
                                        unsafe_allow_html=True,
                                    )
                                    # 맥: 이전 가로 월버튼 / iPad(touch_ui=1): 현재 selectbox
                                    if is_touch_ui():
                                        _m_idx = all_months.index(rank_m) if rank_m in all_months else 0

                                        def _on_top30_month_select() -> None:
                                            picked = st.session_state.get("top30_month_select")
                                            st.session_state["top30_month"] = picked
                                            try:
                                                st.query_params["top30_month"] = picked
                                            except Exception:
                                                pass

                                        st.selectbox(
                                            "기준 월",
                                            all_months,
                                            index=_m_idx,
                                            key="top30_month_select",
                                            label_visibility="collapsed",
                                            on_change=_on_top30_month_select,
                                        )
                                    else:
                                        def _on_top30_month_btn(m: str) -> None:
                                            st.session_state["top30_month"] = m
                                            try:
                                                st.query_params["top30_month"] = m
                                            except Exception:
                                                pass

                                        m_cols = st.columns(12, gap="small")
                                        for _i, _m in enumerate(all_months):
                                            with m_cols[_i]:
                                                st.button(
                                                    _m,
                                                    key=f"top30_month_btn_{_m}",
                                                    type="primary" if _m == rank_m else "secondary",
                                                    width="stretch",
                                                    on_click=_on_top30_month_btn,
                                                    args=(_m,),
                                                )
                                    rank_m = st.session_state["top30_month"]
                                    rank_month_label = f"{current_year_str}년 {rank_m}"
                
                                    pvt_curr = _scale_sales_money(
                                    df_curr_year.pivot_table(index="거래처", columns="월", values="매출액", aggfunc="sum").fillna(0) / 10000
                                )
                                    pvt_curr = pvt_curr.reindex(columns=all_months, fill_value=0)
                
                                    if rank_m in pvt_curr.columns:
                                        pvt_curr = pvt_curr.sort_values(by=rank_m, ascending=False)
                                    top30_pvt = pvt_curr.head(30).reset_index()
                
                                    top30_pvt.index = range(1, len(top30_pvt) + 1)
                
                                    top30_pvt_disp = get_display_df_with_sum(top30_pvt, sum_label="합계", text_cols=["거래처"])
                
                                    fmt_dict = {m: "{:,.0f}" for m in all_months}
                                    styled_top30 = style_with_sum(top30_pvt_disp, fmt_dict, "Blues", subset_cols=all_months, axis=0)
                
                                    if rank_m in all_months:
                                        styled_top30 = styled_top30.apply(
                                            lambda s: ['color: #B91C1C; font-weight: bold; background-color: #DBEAFE;'] * len(s),
                                            subset=[rank_m],
                                            axis=0
                                        )
                                    _dash_label_with_xlsx(
                                        f"<div style='font-size:14px;font-weight:700;color:#334155;margin:0 0 6px'>"
                                        f"🥇 [{html.escape(rank_month_label)} 기준] 상위 30위 거래처 월별 실적</div>",
                                        key="t1_top30",
                                        styler=styled_top30,
                                        file_name="T1_상위30거래처.xlsx",
                                        sheet="상위30",
                                    )
                                    render_frozen_styler_html(
                                        styled_top30,
                                        height=_TOP30_H,
                                        freeze_left_n=2,
                                        freeze_widths=[44, 160],
                                        clickable_cols=all_months,
                                        query_param="top30_month",
                                        active_col=rank_m,
                                    )
                                with p_col2:
                                    st.markdown(
                                        f"<div style='font-size: 14px; font-weight: 600; color: #334155; margin: 0 0 8px; min-height: 22px; line-height: 1.4;'>"
                                        f"🍩 [{rank_month_label}] 업종별 매출 비중</div>",
                                        unsafe_allow_html=True,
                                    )
                                    # 왼쪽 월 선택 줄과 높이를 맞춰 표·그래프 상단 정렬
                                    _ctrl_h = 42 if is_touch_ui() else 40
                                    st.markdown(
                                        f"<div style='height:{_ctrl_h}px;margin:0 0 8px;' aria-hidden='true'></div>",
                                        unsafe_allow_html=True,
                                    )
                
                                df_rank_month = df_curr_year[df_curr_year["월"] == rank_m]
                                ind_sales = df_rank_month.groupby("업종")["매출액"].sum().reset_index()
                                ind_sales = ind_sales[ind_sales["매출액"] > 0]
                                if not ind_sales.empty:
                                    ind_sales = ind_sales.copy()
                                    ind_sales["매출액"] = _scale_sales_money(ind_sales["매출액"])
                
                                    if ind_sales.empty:
                                        st.info(f"{rank_month_label} 업종별 매출 데이터가 없습니다.")
                                    else:
                                        fig_donut = px.pie(
                                            ind_sales, 
                                            values='매출액', 
                                            names='업종', 
                                            hole=0.4,
                                            color_discrete_sequence=px.colors.qualitative.Pastel
                                        )
                                        fig_donut.update_traces(
                                            textposition='inside',
                                            textinfo='percent+label',
                                            textfont_size=12,
                                        )
                                        fig_donut.update_layout(
                                            showlegend=True,
                                            legend=dict(
                                                orientation="h",
                                                yanchor="top",
                                                y=-0.02,
                                                xanchor="center",
                                                x=0.5,
                                                font=dict(size=11),
                                            ),
                                            margin=dict(l=8, r=8, t=8, b=72),
                                            height=_TOP30_H,
                                            autosize=True,
                                            paper_bgcolor="rgba(0,0,0,0)",
                                            plot_bgcolor="rgba(0,0,0,0)",
                                        )
                                        _dash_label_with_xlsx(
                                            "",
                                            key="t1_donut",
                                            df=ind_sales,
                                            hide_index=True,
                                            sheet="업종비중",
                                            file_name="T1_업종비중.xlsx",
                                            fig=fig_donut,
                                            graph_name="T1_업종비중.png",
                                        )
                                        render_plotly_chart(
                                            fig_donut,
                                            key=f"top30_donut_{rank_m}",
                                            height=_TOP30_H,
                                        )
                        else:
                            st.info("당해년도 매출 데이터가 없습니다.")
                    st.markdown("---")
                    if not df_base.empty and '매출일_dt' in df_base.columns:
                        latest_period = df_base["매출일_dt"].dt.to_period("M").max()
                        prev_period = latest_period - 1
    
                        curr_m_label = latest_period.strftime("%m월")
                        prev_m_label = prev_period.strftime("%m월")
    
                        _t1_mom_title = (
                            f"<div class='sub-header dashboard-tab-panel-head'>📊 전월 대비 실적 증감 및 신규/이탈 분석 "
                            f"({html.escape(prev_m_label)} vs {html.escape(curr_m_label)})</div>"
                        )
    
                        df_prev = df_base[df_base["매출일_dt"].dt.to_period("M") == prev_period].groupby("거래처")["매출액"].sum().reset_index().rename(columns={"매출액": f"{prev_m_label} 매출"})
                        df_curr = df_base[df_base["매출일_dt"].dt.to_period("M") == latest_period].groupby("거래처")["매출액"].sum().reset_index().rename(columns={"매출액": f"{curr_m_label} 매출"})
                        df_diff = pd.merge(df_prev, df_curr, on="거래처", how="outer").fillna(0)
                        df_diff["매출 증감액"] = df_diff[f"{curr_m_label} 매출"] - df_diff[f"{prev_m_label} 매출"]
    
                        df_diff[[f"{prev_m_label} 매출", f"{curr_m_label} 매출", "매출 증감액"]] = _scale_sales_money(
                        (df_diff[[f"{prev_m_label} 매출", f"{curr_m_label} 매출", "매출 증감액"]]) / 10000
                    )
                        top_gains = df_diff[(df_diff[f"{prev_m_label} 매출"] > 0) & (df_diff["매출 증감액"] > 0)].sort_values(by="매출 증감액", ascending=False).head(10)
                        top_drops = df_diff[(df_diff[f"{prev_m_label} 매출"] > 0) & (df_diff[f"{curr_m_label} 매출"] > 0) & (df_diff["매출 증감액"] < 0)].sort_values(by="매출 증감액", ascending=True).head(10)
                        new_clients = df_diff[(df_diff[f"{prev_m_label} 매출"] == 0) & (df_diff[f"{curr_m_label} 매출"] > 0)].sort_values(by=f"{curr_m_label} 매출", ascending=False)
                        lost_clients = df_diff[(df_diff[f"{prev_m_label} 매출"] > 0) & (df_diff[f"{curr_m_label} 매출"] == 0)].sort_values(by=f"{prev_m_label} 매출", ascending=False)
                        st.markdown(_t1_mom_title, unsafe_allow_html=True)
                        mom_view = st.radio(
                            "전월 대비 분석 보기",
                            ["🚀 상승 Top 10", "📉 하락 Top 10", "🎉 신규/재개 거래처", "⚠️ 미거래/이탈 의심"],
                            horizontal=True,
                            key="tab1_mom_view",
                            label_visibility="collapsed",
                        )
                        if mom_view == "🚀 상승 Top 10":
                            _mom_styler = None
                            if not top_gains.empty:
                                _mom_styler = (
                                    top_gains.style.format({f"{prev_m_label} 매출": "{:,.0f}", f"{curr_m_label} 매출": "{:,.0f}", "매출 증감액": "{:,.0f}"})
                                    .apply(lambda s: ['color: #2563EB; font-weight: bold;' if v > 0 else '' for v in s], subset=['매출 증감액'])
                                )
                            _dash_label_with_xlsx(
                                "",
                                key="t1_mom",
                                styler=_mom_styler,
                                file_name="T1_전월대비상승.xlsx",
                                hide_index=True,
                                sheet="전월대비",
                            )
                            st.markdown(f"**🔥 기존 거래처 중 매출이 가장 많이 [상승]한 10곳 (단위: 만원, {_vat_lbl})**")
                            if top_gains.empty:
                                st.info("해당 조건에 맞는 상승 거래처가 없습니다.")
                            else:
                                st.dataframe(
                                    _mom_styler,
                                    use_container_width=True, hide_index=True, height=min(420, 38 + len(top_gains) * 35)
                                )
                        elif mom_view == "📉 하락 Top 10":
                            _mom_styler = None
                            if not top_drops.empty:
                                _mom_styler = (
                                    top_drops.style.format({f"{prev_m_label} 매출": "{:,.0f}", f"{curr_m_label} 매출": "{:,.0f}", "매출 증감액": "{:,.0f}"})
                                    .apply(lambda s: ['color: #B91C1C; font-weight: bold;' if v < 0 else '' for v in s], subset=['매출 증감액'])
                                )
                            _dash_label_with_xlsx(
                                "",
                                key="t1_mom",
                                styler=_mom_styler,
                                file_name="T1_전월대비하락.xlsx",
                                hide_index=True,
                                sheet="전월대비",
                            )
                            st.markdown(f"**📉 기존 거래처 중 매출이 가장 많이 [하락]한 10곳 (단위: 만원, {_vat_lbl})**")
                            if top_drops.empty:
                                st.info("해당 조건에 맞는 하락 거래처가 없습니다.")
                            else:
                                st.dataframe(
                                    _mom_styler,
                                    use_container_width=True, hide_index=True, height=min(420, 38 + len(top_drops) * 35)
                                )
                        elif mom_view == "🎉 신규/재개 거래처":
                            _mom_view_df = new_clients[["거래처", f"{curr_m_label} 매출"]] if not new_clients.empty else None
                            _mom_styler = (
                                _mom_view_df.style.format({f"{curr_m_label} 매출": "{:,.0f}"})
                                if _mom_view_df is not None else None
                            )
                            _dash_label_with_xlsx(
                                "",
                                key="t1_mom",
                                styler=_mom_styler,
                                file_name="T1_전월대비신규.xlsx",
                                hide_index=True,
                                sheet="전월대비",
                            )
                            st.markdown(f"**🎉 {prev_m_label}엔 거래가 없었으나 {curr_m_label}에 새롭게 매출이 발생한 곳 (총 {len(new_clients)}곳, 단위: 만원, {_vat_lbl})**")
                            if new_clients.empty:
                                st.info("신규/재개 거래처가 없습니다.")
                            else:
                                st.dataframe(
                                    _mom_styler,
                                    use_container_width=True, hide_index=True, height=min(480, 38 + len(new_clients) * 35)
                                )
                        else:
                            _mom_view_df = lost_clients[["거래처", f"{prev_m_label} 매출"]] if not lost_clients.empty else None
                            _mom_styler = (
                                _mom_view_df.style.format({f"{prev_m_label} 매출": "{:,.0f}"})
                                if _mom_view_df is not None else None
                            )
                            _dash_label_with_xlsx(
                                "",
                                key="t1_mom",
                                styler=_mom_styler,
                                file_name="T1_전월대비이탈.xlsx",
                                hide_index=True,
                                sheet="전월대비",
                            )
                            st.markdown(f"**⚠️ {prev_m_label}엔 매출이 있었으나 {curr_m_label}엔 거래가 없는 곳 (총 {len(lost_clients)}곳, 단위: 만원, {_vat_lbl})**")
                            if lost_clients.empty:
                                st.info("미거래/이탈 의심 거래처가 없습니다.")
                            else:
                                st.dataframe(
                                    _mom_styler,
                                    use_container_width=True, hide_index=True, height=min(480, 38 + len(lost_clients) * 35)
                                )

                _tab1_vat_main()
            _dash_mount_tab_paint(0, _dash_body_0)

    # Tab 2: 🏢 거래처 분석
    with tab2:
        if _dash_skip_inactive_on_filter(1):
            _dash_inactive_tab_keep(1)
        else:
            def _dash_body_1():
                global pivot_m_client
                if _is_streamlit_cloud():
                    st.markdown(
                        "<div class='dashboard-cloud-tab2-head-gap' aria-hidden='true'></div>",
                        unsafe_allow_html=True,
                    )

                if "show_corp_info" not in st.session_state:
                    st.session_state.show_corp_info = False

                # [핵심 패치] 거래처 필터를 바꿀 때 기업정보 창이 열려있으면 자동으로 닫아서 API 무한 로딩(프리징) 완벽 방지
                if "last_opened_client" not in st.session_state:
                    st.session_state.last_opened_client = selected_client
                if st.session_state.show_corp_info and st.session_state.last_opened_client != selected_client:
                    st.session_state.show_corp_info = False
                st.session_state.last_opened_client = selected_client

                def _tab2_vat_main() -> None:
                    """부가세 칩+거래처 KPI."""
                    _cur_year_c = str(years[0]) if years else ""
                    if (
                        not df_client_filtered.empty
                        and _cur_year_c
                        and "연도" in df_client_filtered.columns
                    ):
                        tot_sales_c = (
                            df_client_filtered.loc[
                                df_client_filtered["연도"].astype(str) == _cur_year_c, "매출액"
                            ].sum()
                            / 10000
                        )
                    else:
                        tot_sales_c = (
                            df_client_filtered["매출액"].sum() / 10000
                            if not df_client_filtered.empty
                            else 0.0
                        )
                    tot_sales_c = _scale_sales_money(tot_sales_c)
                    _vat_lbl_c = "부가세 포함" if _dash_vat_mode() == "inclusive" else "부가세 별도"
                    _tot_label_c = (
                        f"{_cur_year_c}년 누적 매출 ({_vat_lbl_c})"
                        if _cur_year_c
                        else f"당해년도 누적 매출 ({_vat_lbl_c})"
                    )
                    cur_sales_c = _scale_sales_money(cur_month_sales_client / 10000)
                    t2_c1, t2_c2 = st.columns([1.2, 1.8], vertical_alignment="center")
                    with t2_c1:
                        _dash_label_with_xlsx(
                            f"<div class='sub-header dashboard-tab-panel-head'>🏢 [{html.escape(str(selected_client))}] 영업 실적 및 요약</div>",
                            key="t2_kpi",
                            df=pd.DataFrame(
                                {
                                    "지표": [
                                        _tot_label_c,
                                        f"최근 월 매출 ({latest_month_str_client})",
                                        "전월 대비 (MoM)",
                                        "월평균 대비 증감",
                                    ],
                                    "값": [
                                        f"{tot_sales_c:,.0f} 만원",
                                        f"{cur_sales_c:,.0f} 만원",
                                        f"{mom_rate_client:+.0f}%",
                                        f"{avg_rate_client:+.0f}%",
                                    ],
                                }
                            ),
                            file_name=f"{selected_client}_영업실적요약.xlsx",
                            hide_index=True,
                            sheet="영업실적요약",
                        )
                    with t2_c2:
                        _render_vat_chips(latest_update_str, "t2")
                    m1, m2, m3, m4 = st.columns(4)
                    m1.markdown(f"<div class='metric-box'><div class='metric-label'>{_tot_label_c}</div><div class='metric-value'>{tot_sales_c:,.0f} 만원</div></div>", unsafe_allow_html=True)
                    m2.markdown(f"<div class='metric-box'><div class='metric-label'>최근 월 매출 ({latest_month_str_client})</div><div class='metric-value'>{cur_sales_c:,.0f} 만원</div></div>", unsafe_allow_html=True)
                    m3.markdown(f"<div class='metric-box'><div class='metric-label'>전월 대비 (MoM)</div><div class='metric-value' style='color:{'#E11D48' if mom_rate_client < 0 else '#2563EB'};'>{mom_rate_client:+.0f}%</div></div>", unsafe_allow_html=True)
                    m4.markdown(f"<div class='metric-box'><div class='metric-label'>월평균 대비 증감</div><div class='metric-value' style='color:{'#E11D48' if avg_rate_client < 0 else '#2563EB'};'>{avg_rate_client:+.0f}%</div></div>", unsafe_allow_html=True)

                _tab2_vat_main()

                try:
                    import visit_calendar_tab as _t2_vc

                    _t2_staff = selected_staff[0] if selected_staff else ""
                    _t2_cli = _dash_one_selected_client()
                    _t2_df = (
                        df_client_filtered
                        if _t2_cli and isinstance(df_client_filtered, pd.DataFrame)
                        else None
                    )
                    _t2_vc.render_tab2_delivery_status(_t2_df, _t2_staff, _t2_cli)
                except Exception as _t2_deliv_err:
                    st.caption(f"납품현황: {_t2_deliv_err}")

                @st.fragment
                def _tab2_corp_actions() -> None:
                    """기업정보 보기/닫기는 이 칸만 rerun. 매출 차트·다른 탭은 그대로."""
                    # 가로 넓은 직사각형 버튼 — 글씨 한 줄로 박스 안에
                    with st.container(key="tab2_action_btns"):
                        btn_c1, btn_c2, btn_c3 = st.columns([2.4, 2.0, 1.8], gap="medium")
                        with btn_c1:
                            _notes_addr = (
                                client_addr
                                if client_addr and client_addr != "등록된 주소 정보가 없습니다."
                                else None
                            )
                            _notes_disabled = not _dash_one_selected_client()
                            if _is_local_macos():
                                if st.button(
                                    "📝 macOS 메모에서 노트 열기/생성",
                                    key="btn_notes",
                                    width="stretch",
                                    disabled=_notes_disabled,
                                    help="특정 거래처를 선택하세요." if _notes_disabled else "메모「거래처」폴더에서 같은 거래처명 노트를 엽니다.",
                                ):
                                    with st.spinner("메모「거래처」폴더에서 같은 거래처명을 찾는 중..."):
                                        _notes_res = open_macos_notes_folder(
                                            selected_client,
                                            dart_api_key,
                                            df_integrated,
                                            address=_notes_addr,
                                        )
                                    st.session_state["_tab2_loaded_note"] = {
                                        **_notes_res,
                                        "client": selected_client,
                                    }
                                _loaded = st.session_state.get("_tab2_loaded_note") or {}
                                if _loaded.get("client") == selected_client:
                                    if _loaded.get("ok"):
                                        st.success(_loaded.get("msg") or "메모를 열었습니다.")
                                        _body = str(_loaded.get("body") or "").strip()
                                        _title = _loaded.get("matched_name") or selected_client
                                        with st.expander(f"불러온 메모 · {_title}", expanded=True):
                                            if _body:
                                                st.text_area(
                                                    "메모 본문",
                                                    value=_body,
                                                    height=220,
                                                    key=f"tab2_loaded_note_body_{selected_client}",
                                                    label_visibility="collapsed",
                                                )
                                            else:
                                                st.caption("노트는 열렸지만 본문을 읽지 못했습니다.")
                                    elif _loaded.get("msg"):
                                        st.error(_loaded.get("msg"))
                            else:
                                _notes_label = "📝 거래처 메모 · 내보내기"
                                with st.popover(
                                    _notes_label,
                                    width="stretch",
                                    disabled=_notes_disabled,
                                    help="특정 거래처를 선택하세요." if _notes_disabled else None,
                                ):
                                    if not _notes_disabled:
                                        # [핵심 패치] 팝오버를 열자마자 API를 긁어와 무한 로딩에 빠지는 현상 방지
                                        if st.button("🚀 메모 데이터 수집/생성 (클릭)", key="btn_gen_memo_export", use_container_width=True):
                                            with st.spinner("DART/팩토리온/네이버 조회 중..."):
                                                _, _n_plain, _n_html, _n_fname = prepare_client_note_export(
                                                    selected_client,
                                                    dart_api_key,
                                                    df_integrated,
                                                    address=_notes_addr,
                                                )
                                                st.session_state["_ready_note_export"] = {
                                                    "client": selected_client,
                                                    "plain": _n_plain,
                                                    "html": _n_html,
                                                    "fname": _n_fname
                                                }
                        
                                        _note_cache = st.session_state.get("_ready_note_export", {})
                                        if _note_cache.get("client") == selected_client:
                                            st.success("✅ 메모가 준비되었습니다!")
                                            st.caption(
                                                "Cloud·iPad에서는 아래 **다운로드·복사·공유**로 메모 앱에 넣을 수 있습니다."
                                            )
                                            st.download_button(
                                                "HTML 파일 다운로드",
                                                data=_note_cache["html"].encode("utf-8"),
                                                file_name=_note_cache["fname"],
                                                mime="text/html",
                                                key="tab2_notes_download",
                                                use_container_width=True,
                                            )
                                            st.caption("Mac: 다운로드 후 Safari로 열어 전체 선택 → 메모에 붙여넣기.")
                                            _render_tab2_note_share_html(_note_cache["plain"], selected_client)
                                        else:
                                            st.info("👆 위 버튼을 눌러 기업 정보를 먼저 수집하세요.")
                        with btn_c2:
                            _corp_open = bool(st.session_state.show_corp_info)
                            btn_label = "🏢 기업정보 닫기" if _corp_open else "🏢 기업정보 보기"
                            st.button(
                                btn_label,
                                key="btn_dart_info",
                                width="stretch",
                                type="primary" if _corp_open else "secondary",
                                help="기업 기본/재무·공장등록 패널을 펼치거나 닫습니다.",
                                on_click=_tab2_toggle_corp_info,
                            )
                        with btn_c3:
                            # 주소록 주소 우선, 없으면 거래처명으로 카카오맵 검색
                            _one_cli = _dash_one_selected_client()
                            if _one_cli:
                                kakao_q = client_addr if client_addr != "등록된 주소 정보가 없습니다." else _one_cli
                                kakao_url = f"https://map.kakao.com/link/search/{urllib.parse.quote(kakao_q)}"
                                st.link_button("🗺️ 카카오맵에서 주소 보기", kakao_url, width="stretch")
                            else:
                                st.button(
                                    "🗺️ 카카오맵에서 주소 보기",
                                    disabled=True,
                                    key="btn_kakao_disabled",
                                    width="stretch",
                                    help="사이드바에서 특정 거래처를 선택하세요.",
                                )
                            # 버튼 바로 아래 주소 표시 (tab2 전용, 버튼과 동일 폭·글자크기)
                            _addr_color = "#64748B" if client_addr == "등록된 주소 정보가 없습니다." else "#334155"
                            st.markdown(
                                f"<div class='tab2-kakao-addr' style='color:{_addr_color};'>"
                                f"📍 {html.escape(client_addr)}</div>",
                                unsafe_allow_html=True,
                            )
                            if (
                                client_addr == "등록된 주소 정보가 없습니다."
                                and _dash_one_selected_client()
                            ):
                                st.caption(
                                    f"주소록 {len(addr_dict):,}곳 로드 · "
                                    f"「{selected_client}」 항목 없음. "
                                    "사이드바 주소.csv를 업로드하거나 「불러오기」 하세요."
                                )
                            _render_tab2_extra_addr_box(
                                _dash_one_selected_client() or "전체 거래처"
                            )

                    # 목록에 없는 거래처도 기업정보만 조회 가능 (상단 필터·매출 집계는 변경 없음)
                    _ov_c1, _ov_c2 = st.columns([1.4, 1], gap="small")
                    with _ov_c1:
                        _corp_name_override = st.text_input(
                            "목록 외 상호 (기업정보 조회용)",
                            key="tab2_corp_name_override",
                            placeholder="예: OO산업 — 비우면 상단 선택 거래처 사용",
                            help="매출 목록에 없어도 상호를 입력하면 기업 기본/재무·공장등록을 조회합니다.",
                        )
                    with _ov_c2:
                        _corp_addr_override = st.text_input(
                            "주소 힌트 (선택)",
                            key="tab2_corp_addr_override",
                            placeholder="동명 구분 · 예: 평택시 서탄면",
                        )
                    _corp_query_name = str(_corp_name_override or "").strip()
                    if not _corp_query_name and _dash_one_selected_client():
                        _corp_query_name = _dash_one_selected_client()
                    _corp_query_is_override = bool(str(_corp_name_override or "").strip())

                    if st.session_state.show_corp_info:
                        if not _corp_query_name:
                            st.info(
                                "상단에서 거래처를 선택하거나, 위에 **목록 외 상호**를 입력한 뒤 "
                                "기업정보를 다시 열어 주세요."
                            )
                        else:
                            if _corp_query_is_override:
                                st.caption(
                                    f"목록 외 조회: **{_corp_query_name}** "
                                    "(상단 매출 필터와 별개 · 기업정보만)"
                                )
                            _addr_for_lookup = None
                            if str(_corp_addr_override or "").strip():
                                _addr_for_lookup = str(_corp_addr_override).strip()
                            elif not _corp_query_is_override:
                                _addr_for_lookup = (
                                    client_addr
                                    if client_addr and client_addr != "등록된 주소 정보가 없습니다."
                                    else None
                                )
                            else:
                                # 목록 외 상호: 주소록에 같은 이름이 있으면 활용
                                _ov_addr = resolve_client_address(_corp_query_name, addr_dict)
                                if _ov_addr and _ov_addr != "등록된 주소 정보가 없습니다.":
                                    _addr_for_lookup = _ov_addr

                            _memo_key = (
                                str(_corp_query_name),
                                str(dart_api_key or ""),
                                str(_addr_for_lookup or ""),
                                "ov" if _corp_query_is_override else "sel",
                            )
                            _memo = st.session_state.get("_tab2_corp_memo")
                            _use_memo = (
                                isinstance(_memo, dict)
                                and _memo.get("key") == _memo_key
                                and isinstance(_memo.get("c_info"), dict)
                            )
                            _touch_corp = is_touch_ui()
                            if _use_memo:
                                c_info = dict(_memo["c_info"])
                                _latest_audit = _memo.get("latest_audit")
                                _audit_sum = dict(_memo.get("audit_sum") or {})
                                _matched = (
                                    c_info.get("matched_name")
                                    or c_info.get("clean_name")
                                    or _corp_query_name
                                )
                                _ccode = c_info.get("corp_code") or ""
                                _lookup = _ccode or _matched
                            else:
                                # 1차: 기업개요·재무만 (거래처명+주소로 동명 오매칭 완화)
                                with st.spinner("기업 정보 불러오는 중…"):
                                    c_info = get_company_info_hybrid(
                                        _corp_query_name, dart_api_key, address=_addr_for_lookup
                                    )
                                    _matched = (
                                        c_info.get("matched_name")
                                        or c_info.get("clean_name")
                                        or _corp_query_name
                                    )
                                    _ccode = c_info.get("corp_code") or ""
                                    _lookup = _ccode or _matched
                                    _latest_audit = None
                                    _audit_sum = {}
                                    if dart_api_key and _lookup and OpenDartReader is not None:
                                        _years_back = 2 if _touch_corp else 4
                                        _audits = list_dart_audit_reports(
                                            _lookup, dart_api_key, years_back=_years_back
                                        )
                                        if _audits:
                                            _latest_audit = _audits[0]
                                    st.session_state["_tab2_corp_memo"] = {
                                        "key": _memo_key,
                                        "c_info": dict(c_info),
                                        "latest_audit": _latest_audit,
                                        "audit_sum": {},
                                    }
                            # 감사 본문 추출: 맥은 자동, iPad는 버튼(동일 데이터·무손실)
                            _want_audit_parse = bool(st.session_state.get("_tab2_force_audit_parse"))
                            if (
                                _latest_audit
                                and not _audit_sum
                                and dart_api_key
                                and OpenDartReader is not None
                                and (not _touch_corp or _want_audit_parse)
                            ):
                                with st.spinner("감사 주석 개요·계속기업 이슈 추출 중…"):
                                    _audit_sum = parse_dart_audit_report_summary(
                                        _latest_audit["rcept_no"], dart_api_key
                                    )
                                    if _audit_sum.get("revenue") and c_info.get("revenue") == "정보 없음":
                                        c_info["revenue"] = _audit_sum["revenue"] + " (감사보고서 추정)"
                                    if _audit_sum.get("profit") and c_info.get("profit") == "정보 없음":
                                        c_info["profit"] = _audit_sum["profit"] + " (감사보고서 추정)"
                                    # 주석 개요로 대표/업종 보강 (기존 값 있을 때는 덮지 않음)
                                    if _audit_sum.get("ceo_note") and c_info.get("ceo") in (
                                        "",
                                        "정보 없음",
                                        None,
                                    ):
                                        c_info["ceo"] = _audit_sum["ceo_note"]
                                    if _audit_sum.get("business") and c_info.get("industry") in (
                                        "",
                                        "정보 없음",
                                        None,
                                    ):
                                        c_info["industry"] = _audit_sum["business"]
                                    if (
                                        _audit_sum.get("revenue")
                                        or _audit_sum.get("profit")
                                        or _audit_sum.get("overview_ok")
                                    ):
                                        if "DART" not in str(c_info.get("source")):
                                            c_info["source"] = "DART 감사보고서 주석·본문"
                                    st.session_state["_tab2_corp_memo"] = {
                                        "key": _memo_key,
                                        "c_info": dict(c_info),
                                        "latest_audit": _latest_audit,
                                        "audit_sum": dict(_audit_sum) if _audit_sum else {},
                                    }
                                    st.session_state.pop("_tab2_force_audit_parse", None)
                            def _autosave_factory_api_key():
                                v = str(st.session_state.get("tab2_factory_api_key_input") or "").strip()
                                if not v:
                                    return
                                old = _load_factory_api_key()
                                if v == old:
                                    return
                                _persist_factory_api_key(v)
                                try:
                                    fetch_factory_registry.clear()
                                except Exception:
                                    pass
                                st.session_state.pop("_tab2_factory_memo", None)

                            _factory_key = _load_factory_api_key()
                            if "tab2_factory_api_key_input" not in st.session_state:
                                st.session_state["tab2_factory_api_key_input"] = _factory_key

                            # 공장등록 조회 (표시 전에 취합)
                            _f_memo_key = (
                                str(_corp_query_name),
                                str(_matched or ""),
                                str(_addr_for_lookup or ""),
                                str(_load_factory_api_key() or ""),
                            )
                            _f_memo = st.session_state.get("_tab2_factory_memo")
                            _f_use = (
                                isinstance(_f_memo, dict)
                                and _f_memo.get("key") == _f_memo_key
                                and isinstance(_f_memo.get("info"), dict)
                            )
                            if _f_use:
                                _f_info = dict(_f_memo["info"])
                            elif not _load_factory_api_key():
                                _f_info = {"ok": False, "error": "공장등록 API 키 없음"}
                            else:
                                with st.spinner("공장등록 정보 조회 중…"):
                                    try:
                                        _f_info = fetch_factory_registry(
                                            _matched or _corp_query_name,
                                            address=_addr_for_lookup,
                                            api_key=_load_factory_api_key(),
                                        )
                                    except _LookupTransientError as _fe:
                                        _f_info = {
                                            "ok": False,
                                            "error": str(_fe) or "공장등록 서버 응답이 지연됩니다. 「다시 조회」를 눌러 주세요.",
                                        }
                                st.session_state["_tab2_factory_memo"] = {
                                    "key": _f_memo_key,
                                    "info": dict(_f_info) if isinstance(_f_info, dict) else {},
                                }
                            if not isinstance(_f_info, dict):
                                _f_info = {"ok": False, "error": "공장등록 조회 실패"}

                            def _corp_val(*vals):
                                for v in vals:
                                    s = str(v or "").strip()
                                    if s and s not in ("정보 없음", "-", "None", "nan"):
                                        return s
                                return ""

                            _ceo = _corp_val(
                                c_info.get("ceo"),
                                _f_info.get("ceo"),
                                (_audit_sum or {}).get("ceo_note"),
                            )
                            _industry = _corp_val(
                                c_info.get("industry"),
                                _f_info.get("industry"),
                                (_audit_sum or {}).get("business"),
                            )
                            _addr_show = _corp_val(
                                _f_info.get("address"),
                                _addr_for_lookup,
                                (_audit_sum or {}).get("hq"),
                            )
                            _product = _corp_val(_f_info.get("product"))
                            _tel = _corp_val(_f_info.get("tel"))
                            _hp = _corp_val(_f_info.get("homepage"))
                            if _hp and not _hp.startswith("http"):
                                _hp_href = "https://" + _hp
                            else:
                                _hp_href = _hp
                            _rev = _corp_val(c_info.get("revenue")) or "정보 없음"
                            _prf = _corp_val(c_info.get("profit")) or "정보 없음"
                            _op = _corp_val((_audit_sum or {}).get("opinion"))
                            _op_color = {
                                "적정의견": "#166534",
                                "한정의견": "#A16207",
                                "부적정의견": "#B91C1C",
                                "의견거절": "#9F1239",
                            }.get(_op, "#334155")
                            _gc_issue = ((_audit_sum or {}).get("going_concern_issue") or "").strip()
                            _gc_flag = bool((_audit_sum or {}).get("going_concern_flag"))

                            _toolbar = st.columns([1.2, 1, 3], gap="small")
                            with _toolbar[0]:
                                st.button(
                                    "🔄 다시 조회",
                                    key="btn_refresh_corp",
                                    width="stretch",
                                    on_click=_tab2_refresh_corp,
                                )
                            with _toolbar[1]:
                                if _touch_corp and _latest_audit and not _audit_sum:
                                    st.button(
                                        "📄 감사추출",
                                        key="btn_parse_audit_sum",
                                        width="stretch",
                                        on_click=_tab2_force_audit_parse,
                                    )

                            # 통합 카드 (중복 제거: 대표/업종/주소 1회)
                            _rows_basic = [
                                ("상호", html.escape(_matched or _corp_query_name)),
                                ("대표", html.escape(_ceo or "-")),
                                ("업종", html.escape(_industry or "-")),
                                ("주소", html.escape(_addr_show or "-")),
                                ("전화", html.escape(_tel or "-")),
                                (
                                    "홈페이지",
                                    (
                                        f"<a href='{html.escape(_hp_href)}' target='_blank' rel='noopener'>"
                                        f"{html.escape(_hp)}</a>"
                                        if _hp_href
                                        else "-"
                                    ),
                                ),
                            ]
                            _rows_fin = [
                                ("매출액", html.escape(_rev)),
                                ("영업이익", html.escape(_prf)),
                            ]
                            _rows_fac = []
                            if _f_info.get("ok"):
                                for lab, key in (
                                    ("주생산품", "product"),
                                    ("용지면적", "land_area"),
                                    ("건축면적", "bldg_area"),
                                    ("용도지역", "zone"),
                                    ("행정기관", "admin"),
                                    ("등록일자", "reg_date"),
                                    ("고용인원", "employees"),
                                    ("산업단지", "complex"),
                                ):
                                    vv = _corp_val(_f_info.get(key))
                                    if vv:
                                        _rows_fac.append((lab, html.escape(vv)))

                            def _grid_html(rows):
                                parts = ['<div class="tab2-corp-grid">']
                                for k, v in rows:
                                    parts.append(
                                        f'<div class="row"><span class="k">{html.escape(k)}</span>'
                                        f'<span class="v">{v}</span></div>'
                                    )
                                parts.append("</div>")
                                return "".join(parts)

                            _audit_html = ""
                            if _latest_audit:
                                _audit_html += (
                                    f'<div class="tab2-corp-sec"><div class="sec-title">감사 · 리스크</div>'
                                    f'<div style="font-size:15px;margin-bottom:6px;line-height:1.45;">'
                                    f'<a href="{html.escape(_latest_audit["url"])}" target="_blank" rel="noopener">'
                                    f'{html.escape(_latest_audit["date"])} · {html.escape(_latest_audit["name"])}'
                                    f"</a></div>"
                                )
                                if _op:
                                    _audit_html += (
                                        f'<span class="tab2-corp-op" style="color:{_op_color};">'
                                        f"감사의견: {html.escape(_op)}</span>"
                                    )
                                if _gc_flag and _gc_issue:
                                    _audit_html += (
                                        f'<div style="margin-top:8px;padding:10px 12px;border:1px solid #FECACA;'
                                        f'border-radius:8px;background:#FEF2F2;color:#7F1D1D;font-size:15px;'
                                        f'line-height:1.5;">{html.escape(_gc_issue)}</div>'
                                    )
                                elif _audit_sum:
                                    _gc_cap = _corp_val((_audit_sum or {}).get("going_concern")) or "관련 문구 없음"
                                    _audit_html += (
                                        f'<div style="margin-top:6px;font-size:14px;color:#475569;line-height:1.45;">'
                                        f"계속기업: {html.escape(_gc_cap)}</div>"
                                    )
                                _audit_html += "</div>"
                            elif dart_api_key and OpenDartReader is not None:
                                _audit_html = (
                                    '<div class="tab2-corp-sec"><div class="sec-title">감사 · 리스크</div>'
                                    '<div style="font-size:14px;color:#475569;line-height:1.45;">최근 감사보고서 공시 없음</div></div>'
                                )

                            _fac_html = ""
                            if _rows_fac:
                                _fac_html = (
                                    '<div class="tab2-corp-sec"><div class="sec-title">공장등록 (팩토리온)</div>'
                                    + _grid_html(_rows_fac)
                                    + "</div>"
                                )
                            elif _f_info.get("error") and "키 없음" not in str(_f_info.get("error")):
                                _fac_html = (
                                    '<div class="tab2-corp-sec"><div class="sec-title">공장등록 (팩토리온)</div>'
                                    f'<div style="font-size:14px;color:#475569;line-height:1.45;">{html.escape(str(_f_info.get("error")))}'
                                    "</div></div>"
                                )

                            _src_bits = []
                            if c_info.get("source"):
                                _src_bits.append(str(c_info.get("source")))
                            if _f_info.get("ok"):
                                _src_bits.append("팩토리온")
                            if _ccode:
                                _src_bits.append(f"기업코드 {_ccode}")
                            if _matched and str(_matched) != str(_corp_query_name):
                                _src_bits.append(f"매칭 {_matched}")
                            _src_line = " · ".join(dict.fromkeys(_src_bits)) if _src_bits else "조회 결과"

                            st.markdown(
                                "<div class='sub-header dashboard-tab-panel-head'>🏢 기업 기본 · 재무정보</div>",
                                unsafe_allow_html=True,
                            )
                            _card_html = (
                                '<div class="tab2-corp-card">'
                                f'<div class="tab2-corp-title">🏢 {html.escape(str(_matched or _corp_query_name))}</div>'
                                f'<div class="tab2-corp-meta">{html.escape(_src_line)}</div>'
                                '<div class="sec-title">기본 · 재무</div>'
                                f"{_grid_html(_rows_basic + _rows_fin)}"
                                f"{_fac_html}"
                                f"{_audit_html}"
                                "</div>"
                            )
                            st.markdown(_card_html, unsafe_allow_html=True)

                            if (_rev == "정보 없음" or _prf == "정보 없음") and c_info.get("dart_error"):
                                st.caption(f"DART: {c_info.get('dart_error')}")

                            _sh = (_audit_sum or {}).get("shareholders") or []
                            if _sh:
                                with st.expander("주요 주주 · 지분율", expanded=False):
                                    st.dataframe(
                                        pd.DataFrame(_sh),
                                        width="stretch",
                                        hide_index=True,
                                        height=min(160, 38 + 28 * len(_sh)),
                                    )

                            with st.expander(
                                "공장등록 API 키 (자동저장)",
                                expanded=not bool(_load_factory_api_key()),
                            ):
                                st.caption(
                                    "입력 후 Enter(또는 포커스 이동) 시 자동 저장됩니다. "
                                    "Decoding 키(끝 `==`) 권장. "
                                    "([생산정보](https://www.data.go.kr/data/15087611/openapi.do) · "
                                    "[필지](https://www.data.go.kr/data/15087615/openapi.do))"
                                )
                                st.text_input(
                                    "공공데이터 일반 인증키",
                                    type="password",
                                    key="tab2_factory_api_key_input",
                                    placeholder="data.go.kr 일반 인증키",
                                    on_change=_autosave_factory_api_key,
                                    label_visibility="collapsed",
                                )
                                if _load_factory_api_key():
                                    st.caption("✓ 키가 저장되어 있습니다.")

                            _loc_bits = _loc_tokens_from_address(_addr_for_lookup)
                            _q_base = str(_matched)
                            _q_merged = f"{_q_base} {' '.join(_loc_bits[:2])}".strip() if _loc_bits else _q_base
                            _q = urllib.parse.quote(_q_merged)
                            _links = (c_info.get("job_links") or {}) if isinstance(c_info, dict) else {}
                            _saramin = _links.get("saramin_company") or (
                                "https://www.saramin.co.kr/zf_user/search/company?searchword=" + _q
                            )
                            st.markdown(
                                f"[DART](https://dart.fss.or.kr/) · "
                                f"[네이버 기업정보](https://search.naver.com/search.naver?query={_q}%20기업정보) · "
                                f"[사람인]({_saramin})"
                                + (
                                    f" · [팩토리온 원문]({_f_info.get('source_url')})"
                                    if _f_info.get("ok")
                                    else ""
                                )
                            )
                _tab2_corp_actions()

                if not df_client_filtered.empty:
                    if pivot_m_client is None:
                        pivot_m_client = _yearly_monthly_pivot(
                            df_client_filtered, all_months, years
                        )
                    _pvt_c_show = _scale_sales_money(pivot_m_client)
                    pivot_m_client_disp = get_display_df_with_sum(_pvt_c_show, "연간 합계")
                    _t2_month_styled = style_with_sum(pivot_m_client_disp, "{:,.0f}", "Blues", axis=None)
                    _t2_month_fig = create_stacked_bar_chart(_pvt_c_show, title_text="")
                    _dash_label_with_xlsx(
                        f"<div class='sub-header dashboard-tab-panel-head'>📊 [{html.escape(str(selected_client))}] 연도별 월 매출 추이 ({html.escape(_dash_vat_lbl())}, 만원)</div>",
                        key="t2_month",
                        styler=_t2_month_styled,
                        file_name=f"{selected_client}_연도별월매출.xlsx",
                        sheet="연도별월매출",
                        fig=_t2_month_fig,
                        graph_name=f"{selected_client}_연도별월매출.png",
                    )
                    cl, cr = st.columns([1, 1])
                    with cl:
                        st.dataframe(_t2_month_styled, use_container_width=True, height=460)
                    with cr:
                        render_plotly_chart(
                            _t2_month_fig,
                            use_container_width=True, key="tab2_client_total_chart"
                        )
                    # —— 품목별 상세 분석을 매출 비교보다 위에 배치 (tab2 · 로컬·Cloud·iPad 동일) ——
                    st.markdown("---")
                    st.markdown(f"<div class='sub-header dashboard-tab-panel-head'>📦 [{selected_client}] 품목별 상세 분석</div>", unsafe_allow_html=True)

                    client_available_items = sorted(df_client_filtered["품목명"].unique())
                    if client_available_items:
                        item_ratios = {}
                        if not df_client_filtered.empty:
                            latest_dt_c = df_client_filtered["매출일_dt"].max()
                            if pd.notnull(latest_dt_c):
                                latest_ym = latest_dt_c.strftime("%Y-%m")
                                df_cm = df_client_filtered[df_client_filtered["매출일_dt"].dt.strftime("%Y-%m") == latest_ym]
                                tot_sales = df_cm["매출액"].sum()
                                if tot_sales > 0:
                                    grp = df_cm.groupby("품목명")["매출액"].sum()
                                    for item, val in grp.items():
                                        item_ratios[item] = (val / tot_sales) * 100
                        def format_item_with_ratio(item_name):
                            pct = item_ratios.get(item_name, 0.0)
                            return f"{item_name} (당월 {pct:.1f}%)"
                        sel_col1_c, sel_col2_c = st.columns([1, 1])
                        with sel_col1_c:
                            selected_target_item_c = st.selectbox(
                                "🔍 분석할 품목 선택 (전체 거래 품목)",
                                options=client_available_items,
                                format_func=format_item_with_ratio,
                                key="client_item_selectbox"
                            )
                        with sel_col2_c:
                            selected_metric_c = st.radio("📊 분석 지표 선택", ["매출액 (만원)", "출고량", "총매출 대비 비중 (%)"], horizontal=True, key="client_metric_radio")

                        client_item_pivot = _dash_memo(
                            "_dash_tab2_item_pivot",
                            (
                                selected_client,
                                selected_target_item_c,
                                selected_metric_c,
                                tuple(all_months),
                                tuple(str(y) for y in years),
                                str(start_date),
                                str(end_date),
                                sales_file_meta,
                                int(len(df_client_filtered)),
                            ),
                            lambda: _item_pivot_compute(
                                df_client_filtered,
                                selected_target_item_c,
                                selected_metric_c,
                                all_months,
                                years,
                            ),
                        )

                        if "매출액" in selected_metric_c:
                            client_item_pivot = _scale_sales_money(client_item_pivot)
                        client_item_pivot_disp = get_display_df_with_sum(client_item_pivot, "연간 합계")
                        # tab2 표 색상 통일: Blues 그라데이션
                        if "비중" in selected_metric_c:
                            _t2_item_styled = style_with_sum(client_item_pivot_disp, "{:,.1f}%", "Blues", axis=None)
                            y_suf_c, y_fmt_c = "%", ",.1f"
                        elif "출고량" in selected_metric_c:
                            if selected_target_item_c in target_items:
                                y_suf_c, y_fmt_c = " 천kg", ",.1f"
                            elif "LPG" in str(selected_target_item_c).upper():
                                y_suf_c, y_fmt_c = " kg", ",.0f"
                            else:
                                y_suf_c, y_fmt_c = " 개(병)", ",.0f"
                            _t2_item_styled = style_with_sum(client_item_pivot_disp, f"{{:{y_fmt_c}}}", "Blues", axis=None)
                        else:
                            _t2_item_styled = style_with_sum(client_item_pivot_disp, "{:,.0f}", "Blues", axis=None)
                            y_suf_c, y_fmt_c = " 만원", ",.0f"
                        _t2_item_fig = create_stacked_bar_chart(
                            client_item_pivot,
                            title_text="",
                            y_suffix=y_suf_c,
                            y_format=y_fmt_c,
                        )
                        _t2_item_metric_lbl = selected_metric_c
                        if "매출액" in str(selected_metric_c):
                            _t2_item_metric_lbl = f"{selected_metric_c} · {_dash_vat_lbl()}"
                        _dash_label_with_xlsx(
                            f"<div style='font-size:14px;font-weight:700;color:#334155;margin:0 0 6px'>"
                            f"{html.escape(str(selected_target_item_c))} · {html.escape(str(_t2_item_metric_lbl))}</div>",
                            key="t2_item",
                            styler=_t2_item_styled,
                            file_name=f"{selected_client}_품목별상세.xlsx",
                            sheet="품목별상세",
                            fig=_t2_item_fig,
                            graph_name=f"{selected_client}_품목별상세.png",
                        )
                        i_col_left_c, i_col_right_c = st.columns([1, 1])
                        with i_col_left_c:
                            st.dataframe(_t2_item_styled, use_container_width=True, height=460)

                        with i_col_right_c:
                            render_plotly_chart(
                                _t2_item_fig,
                                use_container_width=True, key="tab2_client_item_chart"
                            )
                    st.markdown("---")
                    _client_years = sorted(
                        {str(y) for y in df_client_filtered["연도"].dropna().unique()},
                        key=lambda y: int(y) if str(y).isdigit() else 0,
                    )
                    _cur_y = _client_years[-1] if _client_years else (str(years[0]) if years else None)
                    _prev_y = None
                    if _cur_y:
                        try:
                            _prev_cand = str(int(_cur_y) - 1)
                        except Exception:
                            _prev_cand = None
                        if _prev_cand and _prev_cand in _client_years:
                            _prev_y = _prev_cand
                        elif len(_client_years) >= 2:
                            _prev_y = _client_years[-2]
                    _yr_label = f"{_prev_y}·{_cur_y}" if _prev_y else str(_cur_y)
                    # 같은 달 당해년도·전년도 묶음, 당월→01월 역순 (09월 당해/전년 · 08월 당해/전년 · …)
                    _latest_dt_sales = df_client_filtered["매출일_dt"].max()
                    _cur_month = (
                        _latest_dt_sales.strftime("%m월")
                        if pd.notnull(_latest_dt_sales)
                        else all_months[0]
                    )
                    _mi = all_months.index(_cur_month) if _cur_month in all_months else 0
                    _sales_col_keys = []
                    _sales_col_labels = {}
                    if _cur_y:
                        _ys = str(_cur_y)[2:]
                        _ps = str(_prev_y)[2:] if _prev_y else ""
                        for i in range(_mi, -1, -1):
                            _m = all_months[i]
                            _ck = f"{_ys}년 {_m}"
                            _sales_col_keys.append(_ck)
                            _sales_col_labels[_ck] = f"{_m} 당해년도"
                            if _prev_y:
                                _pk = f"{_ps}년 {_m}"
                                _sales_col_keys.append(_pk)
                                _sales_col_labels[_pk] = f"{_m} 전년도"
                    # 오른쪽 월 그래프: 당월→01월 역순만 (미도래 월 제외)
                    _months_back = list(reversed(all_months[: _mi + 1]))
                    st.caption(
                        f"왼쪽: 품목별 매출(만원·{_dash_vat_lbl()}) · 같은 달 당해년도·전년도 "
                        f"(매출 많은 순) · 오른쪽: 월별 매출 비교 그래프 · 하단: 당해 년평균 매출 비중"
                    )
                    _tab2_sig = (
                        selected_client,
                        str(start_date),
                        str(end_date),
                        sales_file_meta,
                        int(len(df_client_filtered)),
                    )
                    sales_two_y = _dash_memo(
                        "_dash_tab2_sales_two_y",
                        _tab2_sig + (tuple(_sales_col_keys),),
                        lambda: _client_item_sales_pivot_two_years_compute(
                            df_client_filtered, tuple(_sales_col_keys)
                        ),
                    )
                    _yoy_cols = [y for y in (_cur_y, _prev_y) if y]
                    if pivot_m_client is not None and not getattr(pivot_m_client, "empty", True):
                        sales_month_two_y = pivot_m_client.reindex(
                            index=_months_back, columns=_yoy_cols, fill_value=0
                        )
                    else:
                        sales_month_two_y = _yearly_monthly_pivot(
                            df_client_filtered, _months_back, _yoy_cols
                        )
                    sales_two_y = _scale_sales_money(sales_two_y)
                    sales_month_two_y = _scale_sales_money(sales_month_two_y)
                    _t2_cmp_styled = None
                    if not sales_two_y.empty:
                        sales_two_y = sales_two_y.loc[
                            sales_two_y.sum(axis=1).sort_values(ascending=False).index
                        ]
                        sales_two_y = sales_two_y.rename(columns=_sales_col_labels)
                        sales_disp = get_display_df_with_sum(sales_two_y, "합계")
                        _t2_cmp_styled = style_with_sum(sales_disp, "{:,.0f}", "Blues", axis=None)
                    _fig_sales_cmp = None
                    if not (
                        sales_month_two_y.empty or (sales_month_two_y.fillna(0) == 0).all().all()
                    ):
                        _fig_sales_cmp = create_grouped_bar_chart(
                            sales_month_two_y,
                            title_text=f"월별 매출 비교 ({_yr_label}, {_dash_vat_lbl()}, 만원)",
                            y_suffix="만원",
                            y_format=",.0f",
                        )
                    _dash_label_with_xlsx(
                        f"<div class='sub-header dashboard-tab-panel-head'>"
                        f"📊 [{html.escape(str(selected_client))}] 매출 비교 (당해년도·전년도, {html.escape(str(_cur_month))}→과거, {html.escape(_dash_vat_lbl())})</div>",
                        key="t2_sales_cmp",
                        styler=_t2_cmp_styled,
                        file_name=f"{selected_client}_매출비교.xlsx",
                        sheet="매출비교",
                        fig=_fig_sales_cmp,
                        graph_name=f"{selected_client}_매출비교.png",
                    )
                    q_left, q_right = st.columns([1, 1])
                    with q_left:
                        if _t2_cmp_styled is None:
                            st.info("전년·당해 매출 데이터가 없습니다.")
                        else:
                            st.dataframe(
                                _t2_cmp_styled,
                                use_container_width=True,
                                height=460,
                            )
                    with q_right:
                        if _fig_sales_cmp is None:
                            st.info("전년·당해 월별 매출 데이터가 없습니다.")
                        else:
                            render_plotly_chart(
                                _fig_sales_cmp,
                                use_container_width=True,
                                key="tab2_sales_yoy_grouped",
                            )
                    # 당해 년평균(월평균) 매출 기준 품목별 비중 — 가로 막대(블루 톤)
                    if _cur_y:
                        _share = _dash_memo(
                            "_dash_tab2_share",
                            _tab2_sig + (str(_cur_y),),
                            lambda: _tab2_year_item_share_series(df_client_filtered, _cur_y),
                        )
                        if _share is not None:
                            _fig_share = create_item_share_hbar(
                                _share,
                                title_text=f"당해({_cur_y}) 년평균 매출 기준 품목별 비중",
                            )
                            if _fig_share is not None:
                                _share_df = (
                                    _share.reset_index()
                                    if hasattr(_share, "reset_index")
                                    else pd.DataFrame({"비중": _share})
                                )
                                _dash_label_with_xlsx(
                                    f"<div style='font-size:14px;font-weight:700;color:#334155;margin:8px 0 6px'>"
                                    f"당해({html.escape(str(_cur_y))}) 년평균 매출 기준 품목별 비중</div>",
                                    key="t2_share",
                                    df=_share_df,
                                    hide_index=True,
                                    sheet="품목비중",
                                    file_name=f"{selected_client}_품목비중.xlsx",
                                    fig=_fig_share,
                                    graph_name=f"{selected_client}_품목비중.png",
                                )
                                render_plotly_chart(
                                    _fig_share,
                                    use_container_width=True,
                                    key="tab2_cur_year_item_share",
                                )
            _dash_mount_tab_paint(1, _dash_body_1)
    # Tab 3: 📦 품목 및 단가 분석
    with tab3:
        if _dash_skip_inactive_on_filter(2):
            _dash_inactive_tab_keep(2)
        else:
            def _dash_body_2():
                latest_dt_overall = df_base["매출일_dt"].max() if not df_base.empty else None
                target_month_col = latest_dt_overall.strftime("%y년 %m월") if pd.notnull(latest_dt_overall) else None
                avail_years_short = [y[2:] for y in years]
                current_year_short = str(df_base["연도"].max())[2:] if not df_base.empty else (avail_years_short[0] if avail_years_short else "26")

                selected_detail_years = st.multiselect(
                    "📅 월별 상세 내역을 펼쳐볼 연도 선택 (단가표 제외)",
                    options=avail_years_short,
                    default=[current_year_short] if current_year_short in avail_years_short else avail_years_short[:1],
                    format_func=lambda x: f"20{x}년",
                    key="tab3_detail_years",
                )

                sales_p_filtered, qty_p_filtered = _dash_memo(
                    "_dash_tab3_year_cols",
                    (
                        selected_client,
                        tuple(sorted(selected_detail_years)),
                        tuple(avail_years_short),
                        tuple(all_months),
                        str(start_date),
                        str(end_date),
                        sales_file_meta,
                        int(len(df_f)) if df_f is not None else 0,
                    ),
                    lambda: cached_filter_tab3_year_columns(
                        sales_p,
                        qty_p,
                        tuple(sorted(selected_detail_years)),
                        tuple(avail_years_short),
                        tuple(all_months),
                    ),
                )

                def _tab3_vat_main() -> None:
                    t3_c1, t3_c2 = st.columns([1.2, 1.8], vertical_alignment="center")
                    with t3_c1:
                        head_df = (
                            sales_p.reset_index()
                            if isinstance(sales_p, pd.DataFrame) and not sales_p.empty
                            else None
                        )
                        detail_specs = []
                        if selected_staff and selected_item:
                            detail_specs = _tab3_client_detail_sheet_specs(
                                df_f,
                                list(selected_item),
                                "sales",
                                years,
                                all_months,
                                selected_detail_years,
                            )
                        head_sheets = None
                        if detail_specs:
                            head_sheets = []
                            if head_df is not None and not head_df.empty:
                                head_sheets.append(
                                    {
                                        "sheet": "품목실적",
                                        "df": head_df,
                                        "use_index": False,
                                    }
                                )
                            head_sheets.extend(detail_specs)
                        _dash_label_with_xlsx(
                            f"<div class='sub-header dashboard-tab-panel-head'>📦 [{html.escape(str(selected_client))}] 품목별 실적 분석</div>",
                            key="t3_head",
                            df=head_df,
                            sheets=head_sheets,
                            file_name="T3_품목별실적분석.xlsx",
                            hide_index=True,
                            sheet="품목실적",
                        )
                    with t3_c2:
                        _render_vat_chips(latest_update_str, "t3")
                    _vat_lbl_3 = "부가세 포함" if _dash_vat_mode() == "inclusive" else "부가세 별도"
                    render_tab3_dataframe_table(
                        _scale_sales_money(sales_p_filtered),
                        "{:,.0f}",
                        target_month_col,
                        key_prefix="tab3_sales",
                        table_kind="sales",
                        label_html=(
                            "<div style='font-size: 14px; font-weight: 600; color: #334155; margin-bottom: 4px;'>"
                            f"1️⃣ 매출액 ({_vat_lbl_3}, 만원)</div>"
                        ),
                        xlsx_name="T3_품목매출.xlsx",
                    )

                _tab3_vat_main()
                # 상단 담당자·품목 선택 시 → 품목별 거래처 매출 상세 (클릭 펼침)
                if selected_staff and selected_item:
                    render_tab3_item_client_expanders(
                        df_f,
                        list(selected_item),
                        "sales",
                        years,
                        all_months,
                        selected_detail_years,
                    )
                elif selected_item and not selected_staff:
                    st.caption("💡 거래처별 상세를 보려면 상단 고정바에서 담당자를 먼저 선택한 뒤 품목을 선택하세요.")
    
                render_tab3_dataframe_table(
                    qty_p_filtered, "{:,.0f}", target_month_col, key_prefix="tab3_qty", table_kind="qty",
                    label_html="<div style='font-size: 14px; font-weight: 600; color: #334155; margin-bottom: 4px;'>2️⃣ 출고량</div>",
                    xlsx_name="T3_품목출고량.xlsx",
                )
                if selected_staff and selected_item:
                    render_tab3_item_client_expanders(
                        df_f,
                        list(selected_item),
                        "qty",
                        years,
                        all_months,
                        selected_detail_years,
                    )
    
                _price_sort_order = list(sales_p.index) if not sales_p.empty else None
                _price_items = []
                if not unit_price_p.empty:
                    if _price_sort_order:
                        _price_items = [i for i in _price_sort_order if i in unit_price_p.index]
                        _price_items += [i for i in unit_price_p.index if i not in _price_items]
                    else:
                        _price_items = list(unit_price_p.index)
                _price_view = st.selectbox(
                    "단가 보기 품목",
                    options=["전체 품목 (월별 고정)"] + _price_items,
                    key="tab3_price_item_select",
                    help="특정 품목을 고르면 단가가 처음 적용·변동된 연월만 표시합니다.",
                )
                if _price_view == "전체 품목 (월별 고정)":
                    st.caption("전체 기간 월별 고정(이월) 단가입니다. 품목을 선택하면 변동 연월만 봅니다.")
                    render_tab3_dataframe_table(
                        unit_price_p,
                        "{:,.0f}",
                        target_month_col,
                        key_prefix="tab3_price",
                        table_kind="price",
                        sort_order=_price_sort_order,
                        label_html="<div style='font-size: 14px; font-weight: 600; color: #334155; margin-bottom: 4px;'>3️⃣ 적용 단가 (실제 원본 단가) - 전체 기간 월별 고정 표시</div>",
                        xlsx_name="T3_적용단가.xlsx",
                    )
                else:
                    st.caption(
                        f"[{_price_view}] · 열=단가 최초 적용·변동 연월만 · 값=그 시점 단가 "
                        "(월별 고정/이월 표시가 아님)"
                    )
                    _chg = build_unit_price_change_pivot(
                        unit_price_p, years, all_months, item_names=[_price_view]
                    )
                    if _chg.empty:
                        st.info("이 품목의 단가 변동(또는 최초 적용) 이력이 없습니다.")
                    else:
                        _chg_fmt = {c: "{:,.0f}" for c in _chg.columns}
                        _chg_styled = _chg.style.format(_chg_fmt, na_rep="")
                        _dash_label_with_xlsx(
                            f"<div style='font-size: 14px; font-weight: 600; color: #334155; margin-bottom: 4px;'>3️⃣ 적용 단가 · {html.escape(str(_price_view))}</div>",
                            key="tab3_price_chg",
                            styler=_chg_styled,
                            file_name=f"T3_적용단가_{_price_view}.xlsx",
                            sheet="적용단가",
                        )
                        st.dataframe(
                            _chg_styled,
                            use_container_width=True,
                            height=120,
                        )

                # —— 4️⃣ 거래처 선택 시: 벌크(주요) / 그외가스(부품목) 납품량 기준 사용·재고 ——
                st.markdown(
                    "<div style='font-size: 14px; font-weight: 600; color: #334155; margin: 18px 0 8px;'>"
                    "4️⃣ 가스 사용량 · 재고관리 (납품량 기준 · 벌크 / 그외)</div>",
                    unsafe_allow_html=True,
                )
                if selected_client == "전체 거래처":
                    st.info("상단에서 거래처를 선택하면 해당 거래처의 벌크·그외 가스 월/주/일 사용량을 볼 수 있습니다.")
                elif df_client_filtered.empty:
                    st.warning("선택한 거래처의 매출·출고 데이터가 없습니다.")
                else:
                    _u_sel_years = tuple()
                    _u_sel_months = tuple()
                    _u_years_all = sorted(
                        {str(y) for y in df_client_filtered["연도"].dropna().unique()},
                        key=lambda y: int(y) if str(y).isdigit() else 0,
                    )
                    if not _u_years_all:
                        st.info(
                            f"[{selected_client}] 가스 납품(출고) 연도를 찾을 수 없습니다."
                        )
                    else:
                        _cal_latest = df_client_filtered["매출일_dt"].max()
                        _def_year = _u_years_all[-1]
                        _def_month = all_months[-1] if all_months else "12월"
                        if pd.notnull(_cal_latest):
                            _ly = str(int(_cal_latest.year))
                            if _ly in _u_years_all:
                                _def_year = _ly
                            _lm = _cal_latest.strftime("%m월")
                            if _lm in all_months:
                                _def_month = _lm
                        _y_key = "tab3_gas_year_sb"
                        _from_key, _to_key = "tab3_gas_month_from_sb", "tab3_gas_month_to_sb"
                        _old_m = st.session_state.get("tab3_gas_month_sb")
                        _seed_from = _seed_to = _def_month
                        if _old_m == "전체" and all_months:
                            _seed_from, _seed_to = all_months[0], _def_month
                        elif _old_m in all_months:
                            _seed_from = _seed_to = _old_m
                        if st.session_state.get(_y_key) not in _u_years_all:
                            st.session_state[_y_key] = _def_year
                        _month_opts = list(all_months)
                        if st.session_state.get(_from_key) not in _month_opts:
                            st.session_state[_from_key] = _seed_from
                        if st.session_state.get(_to_key) not in _month_opts:
                            st.session_state[_to_key] = _seed_to
                        _yc, _mfc, _mtc = st.columns([1, 1, 1])
                        with _yc:
                            _u_year = st.selectbox("📅 연도", _u_years_all, key=_y_key)
                        with _mfc:
                            _u_month_from = st.selectbox("📅 시작월", _month_opts, key=_from_key)
                        with _mtc:
                            _u_month_to = st.selectbox("📅 종료월", _month_opts, key=_to_key)
                        st.caption(
                            "시작월부터 종료월까지 납품량으로 월·주·일 사용량을 계산합니다."
                        )
                        _u_sel_years = (str(_u_year),) if _u_year else tuple()
                        _u_sel_months = _tab3_month_range_labels(
                            _u_month_from, _u_month_to, all_months
                        )
                    _u_sum, _u_monthly, _ = _dash_memo(
                        "_dash_tab3_gas",
                        (
                            selected_client,
                            _u_sel_years,
                            _u_sel_months,
                            str(start_date),
                            str(end_date),
                            sales_file_meta,
                            int(len(df_client_filtered)),
                        ),
                        lambda: cached_tab3_client_gas_usage(
                            df_client_filtered,
                            _u_sel_years,
                            _u_sel_months,
                        ),
                    )
                    _yr_lbl = ""
                    if _u_sel_years:
                        if len(_u_sel_months) >= 2:
                            _yr_lbl = (
                                f"{_u_sel_years[0]}년 {_u_sel_months[0]}~{_u_sel_months[-1]}"
                            )
                        elif _u_sel_months:
                            _yr_lbl = f"{_u_sel_years[0]}년 {_u_sel_months[0]}"
                        else:
                            _yr_lbl = f"{_u_sel_years[0]}년"
                    if _u_sum.empty:
                        st.info(
                            f"[{selected_client}] {_yr_lbl} 구간에 "
                            "가스 납품(출고) 실적이 없습니다."
                        )
                    else:
                        _bulk_df = (
                            _u_sum[_u_sum["구분"] == "벌크(주요)"]
                            .sort_values("월사용량", ascending=False)
                        )
                        _other_df = (
                            _u_sum[_u_sum["구분"] == "그외가스(부품목)"]
                            .sort_values("월사용량", ascending=False)
                        )
                        _qty_map = _tab3_gas_item_day_qty(
                            df_client_filtered, _u_sel_years, _u_sel_months
                        )
                        _cal_latest = df_client_filtered["매출일_dt"].max()

                        def _rows_from(df_part, *, bulk: bool):
                            out = []
                            for _, _r in df_part.iterrows():
                                out.append(
                                    {
                                        "name": str(_r["품목명"]),
                                        "bulk": bulk,
                                        "sub": (
                                            f"총 {_r['총납품량']:,.0f} · 납품 {_r['납품횟수']}회 · "
                                            f"간격 {_r['평균납품간격(일)']:.0f}일 · "
                                            f"최근 {_r['최근납품일']} · "
                                            f"회당≈{_r['회당평균']:,.0f} (≈{_r['예상소진(일)']:.0f}일분)"
                                        ),
                                        "month_u": float(_r["월사용량"]),
                                        "week_u": float(_r["주사용량"]),
                                        "day_u": float(_r["일사용량"]),
                                    }
                                )
                            return out

                        _bulk_rows = _rows_from(_bulk_df, bulk=True)
                        _other_rows = _rows_from(_other_df, bulk=False)
                        _cal_rows = _bulk_rows + _other_rows
                        if _cal_rows:
                            _n = len(_cal_rows)
                            _touch = is_touch_ui()
                            _row_h = 118 if _touch else 132
                            _max_h = 520 if _touch else 680
                            _min_h = 240 if _touch else 300
                            components.html(
                                _tab3_gas_excel_calendar_html(
                                    _cal_rows,
                                    _qty_map,
                                    _u_sel_years,
                                    _cal_latest,
                                    months_tuple=_u_sel_months,
                                    section_title=(
                                        "🛢️ 주요품목 · 벌크"
                                        if _bulk_rows
                                        else "🧪 부품목 · 그외 가스"
                                    ),
                                    section_hint="날짜 고정 · 칸 클릭 후 ←↑↓→",
                                ),
                                height=min(_max_h, max(_min_h, 86 + _row_h * _n)),
                                scrolling=False,
                            )
                        else:
                            st.caption("이 기간 가스 납품 없음")

                        _disp_cols = [
                            "구분",
                            "품목명",
                            "월사용량",
                            "주사용량",
                            "일사용량",
                            "총납품량",
                            "납품횟수",
                            "회당평균",
                            "평균납품간격(일)",
                            "예상소진(일)",
                            "최근납품일",
                            "활성월수",
                        ]
                        _tbl = _u_sum[[c for c in _disp_cols if c in _u_sum.columns]].copy()
                        _tbl["_ord"] = (
                            _tbl["구분"].map({"벌크(주요)": 0, "그외가스(부품목)": 1}).fillna(2)
                            if "구분" in _tbl.columns
                            else 0
                        )
                        _tbl = _tbl.sort_values(
                            ["_ord", "월사용량"], ascending=[True, False]
                        ).drop(columns=["_ord"])
                        st.markdown(
                            "<div style='font-size:13px;font-weight:600;color:#334155;"
                            "margin:12px 0 6px;'>📋 사용량 상세표</div>",
                            unsafe_allow_html=True,
                        )
                        st.dataframe(
                            _tbl.style.format(
                                {
                                    "월사용량": "{:,.1f}",
                                    "주사용량": "{:,.1f}",
                                    "일사용량": "{:,.1f}",
                                    "총납품량": "{:,.0f}",
                                    "회당평균": "{:,.0f}",
                                    "평균납품간격(일)": "{:,.1f}",
                                    "예상소진(일)": "{:,.0f}",
                                }
                            ),
                            use_container_width=True,
                            height=min(420, 56 + 28 * max(len(_tbl), 1)),
                        )

                        # 월별 납품 추이 (벌크 우선, 없으면 상위 그외)
                        _chart_items = list(_bulk_df["품목명"]) if not _bulk_df.empty else []
                        if len(_chart_items) < 4 and not _other_df.empty:
                            _chart_items += list(_other_df["품목명"].head(4 - len(_chart_items)))
                        if (
                            _chart_items
                            and not _u_monthly.empty
                            and any(i in _u_monthly.index for i in _chart_items)
                        ):
                            _plot = _u_monthly.reindex(
                                [i for i in _chart_items if i in _u_monthly.index]
                            )
                            if not _plot.empty and (_plot.fillna(0) != 0).any().any():
                                _plot_t = _plot.T.copy()
                                _plot_t.index.name = "연월"
                                _melt = _plot_t.reset_index().melt(
                                    id_vars="연월", var_name="품목명", value_name="납품량"
                                )
                                _fig_u = px.bar(
                                    _melt,
                                    x="연월",
                                    y="납품량",
                                    color="품목명",
                                    barmode="group",
                                    title=f"[{selected_client}] 월별 납품량 추이 ({_yr_lbl})",
                                )
                                _fig_u.update_layout(
                                    margin=dict(l=10, r=10, t=40, b=10),
                                    paper_bgcolor="rgba(0,0,0,0)",
                                    plot_bgcolor="rgba(0,0,0,0)",
                                    legend=dict(
                                        orientation="h",
                                        yanchor="bottom",
                                        y=-0.35,
                                        x=0.5,
                                        xanchor="center",
                                    ),
                                    height=360,
                                    xaxis_title=None,
                                    yaxis_title=None,
                                )
                                render_plotly_chart(
                                    _fig_u,
                                    use_container_width=True,
                                    key="tab3_usage_monthly_chart",
                                )
            _dash_mount_tab_paint(2, _dash_body_2)

    # Tab 4: 👤 담당자 & 상세내역
    with tab4:
        if _dash_skip_inactive_on_filter(3):
            _dash_inactive_tab_keep(3)
        else:
            def _dash_body_3():
                def _tab4_vat_main() -> None:
                    styled_staff = None
                    _staff_show = _scale_sales_money(
                        staff_pivot, skip_cols=("전체매출비중", "당해매출비중")
                    )
                    if not _staff_show.empty:
                        format_dict = {
                            col: "{:,.0f}"
                            for col in _staff_show.columns
                            if col not in ("전체매출비중", "당해매출비중")
                        }
                        format_dict["전체매출비중"] = "{:,.1f}%"
                        format_dict["당해매출비중"] = "{:,.1f}%"
                        monthly_cols = [
                            c
                            for c in _staff_show.columns
                            if c not in ["전체매출비중", "당해매출비중", "총 매출 합계 (만원)"]
                        ]
                        styled_staff = (
                            _staff_show.style.format(format_dict)
                            .background_gradient(cmap="Purples", subset=["전체매출비중", "당해매출비중"])
                            .background_gradient(cmap="Oranges", subset=["총 매출 합계 (만원)"])
                            .background_gradient(cmap="Blues", subset=monthly_cols)
                        )
                    t4_c1, t4_c2 = st.columns([1.2, 1.8], vertical_alignment="center")
                    with t4_c1:
                        _dash_label_with_xlsx(
                            f"<div class='sub-header dashboard-tab-panel-head'>👤 담당자별 월 매출 실적 ({_dash_vat_lbl()}, 만원)</div>",
                            key="t4_staff",
                            styler=styled_staff,
                            file_name="T4_담당자매출.xlsx",
                            sheet="담당자매출",
                        )
                    with t4_c2:
                        _render_vat_chips(latest_update_str, "t4")
                    if styled_staff is not None:
                        st.dataframe(styled_staff, use_container_width=True, height=350)

                _tab4_vat_main()
                st.markdown(
                    f"<div class='sub-header dashboard-tab-panel-head'>🏆 담당자별 거래처 매출 순위 (당해년도, {_dash_vat_lbl()}, 만원)</div>",
                    unsafe_allow_html=True,
                )
                if not df_base.empty:
                    current_year = str(df_base["연도"].max())
                    all_staffs = sorted(df_base["담당자"].unique())
    
                    sel_staff = st.selectbox("👤 순위를 조회할 담당자 선택", all_staffs, key="ranking_staff_select")
                    ranking_pivot = _dash_memo(
                        "_dash_ranking_pivot",
                        (
                            sel_staff,
                            current_year,
                            tuple(all_months),
                            str(start_date),
                            str(end_date),
                            sales_file_meta,
                            int(len(df_base)),
                        ),
                        lambda: _ranking_pivot_compute(
                            df_base, current_year, sel_staff, all_months
                        ),
                    )
    
                    if not ranking_pivot.empty:
                        ranking_pivot = _scale_sales_money(ranking_pivot)
                        _rank_styled = (
                            ranking_pivot.style.format("{:,.0f}")
                            .background_gradient(cmap="Blues", subset=all_months)
                            .background_gradient(cmap="Oranges", subset=["당해 누적 (만원)"])
                        )
                        top_clients = ranking_pivot.head(10).sort_values(by="당해 누적 (만원)", ascending=True)
                        fig_ranking = px.bar(
                            top_clients.reset_index(),
                            x="당해 누적 (만원)",
                            y="거래처",
                            orientation='h',
                            text="당해 누적 (만원)",
                            color="당해 누적 (만원)",
                            color_continuous_scale="Blues"
                        )
                        fig_ranking.update_traces(texttemplate='%{text:,.0f}', textposition='outside')
                        fig_ranking.update_layout(
                            xaxis_title=None,
                            yaxis_title=None,
                            margin=dict(l=10, r=40, t=10, b=10),
                            plot_bgcolor='rgba(0,0,0,0)',
                            paper_bgcolor='rgba(0,0,0,0)',
                            coloraxis_showscale=False,
                            height=380
                        )
                        _dash_label_with_xlsx(
                            f"<div style='font-size:14px;font-weight:700;color:#334155;margin:0 0 6px'>"
                            f"{html.escape(str(sel_staff))} · {html.escape(str(current_year))}년</div>",
                            key="t4_rank",
                            styler=_rank_styled,
                            file_name="T4_담당자거래처순위.xlsx",
                            sheet="거래처순위",
                            fig=fig_ranking,
                            graph_name="T4_담당자거래처순위.png",
                        )
                        r_col1, r_col2 = st.columns([1.2, 1])
        
                        with r_col1:
                            st.dataframe(
                                _rank_styled,
                                use_container_width=True, height=380
                            )
            
                        with r_col2:
                            render_plotly_chart(fig_ranking, use_container_width=True, key=f"ranking_chart_{sel_staff}")
                    else:
                        st.info(f"💡 {current_year}년에 선택한 담당자({sel_staff})의 거래처 매출 실적 데이터가 없습니다.")

                st.markdown(
                    "<div class='sub-header dashboard-tab-panel-head'>"
                    "📦 품목별 거래처 월별 상세 (사용량 · 단가 · 매출)</div>",
                    unsafe_allow_html=True,
                )
                if not selected_item:
                    st.info(
                        "💡 상단 고정바에서 **품목명**을 선택하면, 해당 품목을 거래하는 거래처별 "
                        "월별 **사용량 · 단가 · 매출**이 **매출순위(순번) 내림차순**으로 표시됩니다."
                    )
                elif df_f.empty:
                    st.info("선택한 담당자·거래처·기간에 해당 품목 데이터가 없습니다.")
                else:
                    _one_item = len(selected_item) == 1
                    for _i, _it in enumerate(selected_item):
                        render_tab4_item_client_section(
                            df_f,
                            _it,
                            years,
                            all_months,
                            selected_staff=selected_staff or None,
                            key_suffix="" if _one_item else f"_{_i}",
                        )

                if not df_base.empty:
                    with st.expander("⚠️ 담당자 미지정 신규/누락 거래처 (직접 지정) 열기/닫기", expanded=True):
                        unassigned_df = df_base[df_base["담당자"] == "미지정"]
                        # 거래처명 없는 노이즈 행은 지정 불가 → 목록에서 제외(실거래처만 표시)
                        if not unassigned_df.empty and "거래처" in unassigned_df.columns:
                            unassigned_df = unassigned_df[unassigned_df["거래처"].map(_is_mappable_client_name)]
        
                        custom_staffs = ["가스코아산", "거래종료"]
                        existing_staffs = [s for s in full_df["담당자"].unique() if s not in ("미지정",)]
                        combined_staffs = sorted(list(set(existing_staffs + custom_staffs)))
        
                        all_staff_options = ["미지정"] + combined_staffs
        
                        if not unassigned_df.empty:
                            unassigned_summary = unassigned_df.groupby("거래처").agg(
                                최근매출일=("매출일_dt", "max"),
                                총매출액_만원=("매출액", lambda x: sum(x) / 10000)
                            ).reset_index()
            
                            unassigned_summary = unassigned_summary.sort_values(by="총매출액_만원", ascending=False)
                            unassigned_summary["총매출액_만원"] = _scale_sales_money(unassigned_summary["총매출액_만원"])
                            unassigned_summary["최근매출일"] = unassigned_summary["최근매출일"].dt.strftime("%Y-%m-%d")
                            unassigned_summary["담당자지정"] = "미지정"
            
                            st.warning(f"💡 자동 추론으로도 담당자를 찾을 수 없는 거래처가 총 **{len(unassigned_summary)}곳** 있습니다. 표의 **'담당자지정'** 열을 클릭하여 담당자를 선택하고 아래 저장 버튼을 누르세요.")
            
                            edited_unassigned = st.data_editor(
                                unassigned_summary,
                                column_config={
                                    "거래처": st.column_config.TextColumn("거래처", disabled=True),
                                    "최근매출일": st.column_config.TextColumn("최근매출일", disabled=True),
                                    "총매출액_만원": st.column_config.NumberColumn(
                                        f"총매출액(만원, {_dash_vat_lbl()})", disabled=True, format="%d"
                                    ),
                                    "담당자지정": st.column_config.SelectboxColumn(
                                        "👤 담당자 지정 (클릭하여 변경)",
                                        help="이 거래처의 담당자를 선택하세요.",
                                        options=all_staff_options,
                                        required=True
                                    )
                                },
                                use_container_width=True,
                                hide_index=True,
                                key="unassigned_editor"
                            )
            
                            if st.button("💾 변경된 담당자 저장 및 전체 대시보드 적용", type="primary"):
                                changed_rows = edited_unassigned[edited_unassigned["담당자지정"] != "미지정"]
                                if not changed_rows.empty:
                                    manual_map_path = os.path.join(CACHE_DIR, "manual_staff_mapping.csv")
                                    existing_map = {}
                                    if os.path.exists(manual_map_path):
                                        try:
                                            _em = pd.read_csv(manual_map_path)
                                            for _, mrow in _em.iterrows():
                                                ck = _normalize_manual_client_key(mrow["거래처"])
                                                if ck is None:
                                                    continue
                                                staff = str(mrow["담당자"]).strip() if pd.notna(mrow["담당자"]) else ""
                                                if staff:
                                                    existing_map[ck] = staff
                                        except Exception:
                                            existing_map = {}
                        
                                    for _, row in changed_rows.iterrows():
                                        ck = _normalize_manual_client_key(row["거래처"])
                                        if ck is None:
                                            continue
                                        existing_map[ck] = row["담당자지정"]
                        
                                    save_df = pd.DataFrame(list(existing_map.items()), columns=["거래처", "담당자"])
                                    save_df.to_csv(manual_map_path, index=False, encoding="utf-8-sig")
                    
                                    st.success("✅ 담당자 지정이 완료되었습니다! 대시보드를 새로고침합니다.")
                                    load_uploaded_files_from_bytes.clear()
                                    load_uploaded_files_from_meta.clear()
                                    st.rerun()
                                else:
                                    st.warning("저장할 담당자 지정이 없습니다.")
                        else:
                            st.success("🎉 모든 거래처에 담당자가 완벽하게 지정되어 있습니다!")
            
                    with st.expander("🔄 이미 지정된 기존 거래처 담당자 수정/강제 변경하기 열기/닫기"):
                        assigned_df = df_base[df_base["담당자"] != "미지정"]
                        if not assigned_df.empty:
                            assigned_summary = assigned_df.groupby("거래처").agg(
                                현재담당자=("담당자", "first"),
                                최근매출일=("매출일_dt", "max")
                            ).reset_index()
            
                            assigned_summary["새담당자변경"] = assigned_summary["현재담당자"]
                            assigned_summary["최근매출일"] = assigned_summary["최근매출일"].dt.strftime("%Y-%m-%d")
            
                            all_staffs_for_edit_assign = combined_staffs + ["미지정"]
            
                            st.info("💡 잘못 지정된 거래처나 인수인계된 거래처의 담당자를 새롭게 변경할 수 있습니다.")
                            edited_assigned = st.data_editor(
                                assigned_summary,
                                column_config={
                                    "거래처": st.column_config.TextColumn("거래처", disabled=True),
                                    "현재담당자": st.column_config.TextColumn("현재 담당자", disabled=True),
                                    "최근매출일": st.column_config.TextColumn("최근매출일", disabled=True),
                                    "새담당자변경": st.column_config.SelectboxColumn(
                                        "👤 새 담당자로 변경 (클릭)",
                                        options=all_staffs_for_edit_assign,
                                        required=True
                                    )
                                },
                                use_container_width=True,
                                hide_index=True,
                                key="assigned_editor"
                            )
            
                            if st.button("💾 변경된 기존 거래처 담당자 저장", type="primary", key="save_assigned_btn"):
                                changed_assigned = edited_assigned[edited_assigned["새담당자변경"] != edited_assigned["현재담당자"]]
                                if not changed_assigned.empty:
                                    manual_map_path = os.path.join(CACHE_DIR, "manual_staff_mapping.csv")
                                    existing_map = {}
                                    if os.path.exists(manual_map_path):
                                        try:
                                            _em = pd.read_csv(manual_map_path)
                                            for _, mrow in _em.iterrows():
                                                ck = _normalize_manual_client_key(mrow["거래처"])
                                                if ck is None:
                                                    continue
                                                staff = str(mrow["담당자"]).strip() if pd.notna(mrow["담당자"]) else ""
                                                if staff:
                                                    existing_map[ck] = staff
                                        except Exception:
                                            existing_map = {}
                        
                                    for _, row in changed_assigned.iterrows():
                                        ck = _normalize_manual_client_key(row["거래처"])
                                        if ck is None:
                                            continue
                                        existing_map[ck] = row["새담당자변경"]
                        
                                    save_df = pd.DataFrame(list(existing_map.items()), columns=["거래처", "담당자"])
                                    save_df.to_csv(manual_map_path, index=False, encoding="utf-8-sig")
                    
                                    st.success("✅ 담당자 변경이 완료되었습니다! 대시보드를 새로고침합니다.")
                                    load_uploaded_files_from_bytes.clear()
                                    load_uploaded_files_from_meta.clear()
                                    st.rerun()
                styled_detail = None
                if not df_detail.empty:
                    view_detail_df = df_detail.sort_values(by="매출일_dt", ascending=False).head(800).copy()
                    if "매출액" in view_detail_df.columns:
                        view_detail_df["매출액"] = _scale_sales_money(view_detail_df["매출액"])
                    styled_detail = (
                        view_detail_df
                        .style.format({
                            "출고량": "{:,.0f}",
                            "단가": "{:,.0f}",
                            "매출액": "{:,.0f}",
                            "매출일_dt": lambda t: t.strftime("%Y-%m-%d") if pd.notnull(t) else ""
                        })
                        .background_gradient(subset=["매출액"], cmap="Blues")
                    )
                _dash_label_with_xlsx(
                    f"<div class='sub-header dashboard-tab-panel-head'>📋 거래 상세 내역 (최신순 800건, {_dash_vat_lbl()})</div>",
                    key="t4_detail",
                    styler=styled_detail,
                    file_name="T4_상세거래내역.xlsx",
                    hide_index=True,
                    sheet="상세거래내역",
                )
                if styled_detail is not None:
                    st.dataframe(styled_detail, use_container_width=True, height=600, hide_index=True)
            _dash_mount_tab_paint(3, _dash_body_3)
    # Tab 5: 📌 채권 관리
    with tab5:
        if _dash_skip_inactive_on_filter(4):
            _dash_inactive_tab_keep(4)
        else:
            def _dash_body_4():
                global filtered_debt_df
                latest_month = None
                if not filtered_debt_df.empty:
                    # 데이터가 0(없는) 달 제거 로직 추가
                    numeric_cols_temp = [c for c in filtered_debt_df.columns if c not in ["거래처", "구분"]]
                    valid_numeric_cols = [c for c in numeric_cols_temp if filtered_debt_df[c].abs().sum() > 0]

                    filtered_debt_df = filtered_debt_df[["거래처", "구분"] + valid_numeric_cols]
                    numeric_cols_debt = valid_numeric_cols

                    if numeric_cols_debt:
                        latest_month = numeric_cols_debt[-1]

                debt_update_str = f"{latest_month} 기준" if latest_month else "데이터 없음"

                def _tab5_vat_main() -> None:
                    _vat_mode = _dash_vat_mode()
                    debt_view = _debt_apply_vat_mode(filtered_debt_df, _vat_mode)
                    styled_debt = None
                    if not debt_view.empty:
                        _debt_nums = [
                            c for c in debt_view.columns if c not in ("거래처", "구분")
                        ]
                        styled_debt = debt_view.style
                        if _debt_nums:
                            styled_debt = styled_debt.format("{:,.0f}", subset=_debt_nums)
                            styled_debt = styled_debt.background_gradient(
                                cmap="Reds", subset=_debt_nums, axis=None
                            )
                    t5_c1, t5_c2 = st.columns([1.15, 1.85], vertical_alignment="center")
                    with t5_c1:
                        _dash_label_with_xlsx(
                            "<div class='sub-header dashboard-tab-panel-head'>💰 채권(외상대금) 관리 현황 및 연령 분석</div>",
                            key="t5_debt",
                            styler=styled_debt,
                            file_name="T5_채권관리.xlsx",
                            hide_index=True,
                            sheet="채권관리",
                        )
                    with t5_c2:
                        _render_vat_chips(debt_update_str, "t5")
                    st.session_state["_t5_vat_mode"] = _vat_mode
                    st.session_state["_t5_debt_view"] = debt_view

                _tab5_vat_main()
                _vat_mode = st.session_state.get("_t5_vat_mode") or _dash_vat_mode()
                debt_view = st.session_state.get("_t5_debt_view")
                if debt_view is None:
                    debt_view = _debt_apply_vat_mode(filtered_debt_df, _vat_mode)

                _debt_chip = (
                    f"담당자 {', '.join(selected_staff)}" if selected_staff else "담당자 전체"
                )
                _debt_chip += (
                    f" · 거래처 {selected_client}"
                    if selected_client != "전체 거래처"
                    else " · 거래처 전체"
                )
                _debt_chip += (
                    " · 부가세 별도" if _vat_mode == "exclusive" else " · 부가세 포함"
                )
                st.markdown(
                    f"<div class='dashboard-debt-filter-chip'>현재 필터: {_debt_chip}</div>",
                    unsafe_allow_html=True,
                )

                if not debt_df.empty:
                    if not debt_view.empty:
                        numeric_cols = [c for c in debt_view.columns if c not in ["거래처", "구분"]]

                        total_outstanding = 0
                        warning_count = 0

                        if latest_month:
                            # 거래처별 집계 — 반복 loc 대신 groupby로 원복/지정 시 부하 완화
                            _bal = debt_view[debt_view["구분"] == "잔액"]
                            _sal = debt_view[debt_view["구분"] == "매출"]
                            if latest_month in _bal.columns and not _bal.empty:
                                bal_by = _bal.groupby("거래처", sort=False)[latest_month].sum()
                                sal_by = (
                                    _sal.groupby("거래처", sort=False)[latest_month].sum()
                                    if not _sal.empty and latest_month in _sal.columns
                                    else pd.Series(dtype=float)
                                )
                                for uc, b_val in bal_by.items():
                                    b_val = float(b_val) if pd.notna(b_val) else 0.0
                                    s_val = float(sal_by.get(uc, 0.0) or 0.0)
                                    total_outstanding += max(0.0, b_val)
                                    if b_val > 0 and b_val > s_val:
                                        warning_count += 1

                        m1, m2 = st.columns(2)
                        m1.markdown(
                            f"<div class='metric-box dashboard-debt-metric'><div class='metric-label'>총 미수금 잔액 ({latest_month} 기준)</div>"
                            f"<div class='metric-value'>{total_outstanding:,.0f} 원</div></div>",
                            unsafe_allow_html=True,
                        )
                        m2.markdown(
                            f"<div class='metric-box dashboard-debt-metric'><div class='metric-label'>매출 초과 악성/지연 채권 업체 수</div>"
                            f"<div class='metric-value' style='color:#E11D48;'>{warning_count} 곳</div></div>",
                            unsafe_allow_html=True,
                        )

                        st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)
                        summary_rows = []
                        for gubun in ["이월", "익월", "매출", "수금", "잔액", "합계"]:
                            if gubun in debt_view["구분"].values:
                                sum_vals = debt_view[debt_view["구분"] == gubun][numeric_cols].sum()
                                row_data = {"거래처": "📌 [전체 합계]", "구분": gubun}
                                for col in numeric_cols:
                                    row_data[col] = sum_vals[col]
                                summary_rows.append(row_data)

                        if summary_rows:
                            # 거래처별 상세와 동일 글꼴(14/13px). iframe이라 Streamlit 마크다운이 크기를 덮지 않음.
                            _gubun_tone = {
                                "이월": (
                                    "#475569",
                                    "linear-gradient(90deg,#F8FAFC 0%,#F1F5F9 48%,#E2E8F0 100%)",
                                ),
                                "익월": (
                                    "#475569",
                                    "linear-gradient(90deg,#F8FAFC 0%,#F1F5F9 48%,#E2E8F0 100%)",
                                ),
                                "매출": (
                                    "#1D4ED8",
                                    "linear-gradient(90deg,#EFF6FF 0%,#DBEAFE 48%,#BFDBFE 100%)",
                                ),
                                "수금": (
                                    "#047857",
                                    "linear-gradient(90deg,#ECFDF5 0%,#D1FAE5 48%,#A7F3D0 100%)",
                                ),
                                "잔액": (
                                    "#BE123C",
                                    "linear-gradient(90deg,#FFF1F2 0%,#FFE4E6 48%,#FECDD3 100%)",
                                ),
                                "합계": (
                                    "#0F172A",
                                    "linear-gradient(90deg,#F8FAFC 0%,#F1F5F9 48%,#E2E8F0 100%)",
                                ),
                            }
                            _compact_sum = is_touch_ui()
                            _pad = "5px 5px" if _compact_sum else "7px 9px"
                            # 아이패드 세로: 칸 고정이면 10월 이후 숫자가 잘림. 맥·Cloud 데스크톱 CSS는 그대로.
                            _touch_sum_css = ""
                            if _compact_sum:
                                _touch_sum_css = """
          @media (max-width: 1040px) {
            .debt-sum-wrap {
              overflow-x: auto;
              -webkit-overflow-scrolling: touch;
              touch-action: pan-x;
            }
            .debt-sum-table {
              width: max-content;
              min-width: 100%;
              table-layout: auto;
            }
            .debt-sum-table thead th,
            .debt-sum-table td.sum-label,
            .debt-sum-table td.sum-num {
              white-space: nowrap;
              overflow: visible;
            }
            .debt-sum-table td.sum-label { min-width: 3.2em; }
            .debt-sum-table td.sum-num,
            .debt-sum-table thead th { min-width: 9.6em; }
          }
    """
                            _ff = "-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif"
                            _head_cells = "".join(
                                f"<th>{html.escape(str(col))}</th>"
                                for col in numeric_cols
                            )
                            _body_rows = []
                            for row_data in summary_rows:
                                gubun = str(row_data.get("구분") or "")
                                fg, bg = _gubun_tone.get(
                                    gubun,
                                    ("#334155", "linear-gradient(90deg,#FFFFFF,#F8FAFC)"),
                                )
                                cells = [
                                    f"<td class='sum-label' style='color:{fg};background:{bg};'>"
                                    f"{html.escape(gubun)}</td>"
                                ]
                                for col in numeric_cols:
                                    try:
                                        num = float(row_data.get(col) or 0)
                                    except (TypeError, ValueError):
                                        num = 0.0
                                    cells.append(
                                        f"<td class='sum-num' style='color:{fg};background:{bg};'>"
                                        f"{num:,.0f}</td>"
                                    )
                                _body_rows.append("<tr>" + "".join(cells) + "</tr>")
                            _iframe_h = 92 + (len(summary_rows) + 1) * (32 if _compact_sum else 36)
                            if _compact_sum:
                                _iframe_h += 18
                            components.html(
                                f"""
        <div class="debt-sum-card">
          <div class="debt-sum-head">
            <div class="debt-sum-title">월별 전체 합계</div>
            <div class="debt-sum-note">현재 필터 기준 · 단위 원 · {"부가세 별도" if _vat_mode == "exclusive" else "부가세 포함"}</div>
          </div>
          <div class="debt-sum-wrap">
            <table class="debt-sum-table">
              <thead><tr><th>구분</th>{_head_cells}</tr></thead>
              <tbody>{''.join(_body_rows)}</tbody>
            </table>
          </div>
        </div>
        <style>
          html, body {{ margin:0; padding:0; background:transparent; }}
          .debt-sum-card {{
            background:#FFFFFF; border:1px solid #E2E8F0; border-radius:12px;
            box-shadow:0 4px 6px -1px rgba(15,23,42,0.05);
            padding:12px 14px 8px; font-family:{_ff};
          }}
          .debt-sum-head {{
            display:flex; align-items:baseline; justify-content:space-between;
            gap:8px; margin:0 0 8px 0;
          }}
          .debt-sum-title {{ font-size:14px !important; font-weight:700 !important; color:#1E293B; }}
          .debt-sum-note {{ font-size:13px !important; font-weight:500 !important; color:#64748B; }}
          .debt-sum-wrap {{ overflow-x:auto; }}
          .debt-sum-table {{
            width:100%; border-collapse:collapse; table-layout:fixed;
            font-family:{_ff};
          }}
          .debt-sum-table thead th {{
            padding:{_pad}; text-align:center; white-space:nowrap;
            font-size:14px !important; font-weight:500 !important; line-height:1.45;
            color:#31333F; background:#F0F2F6; border-bottom:1px solid #CBD5E1;
          }}
          .debt-sum-table td.sum-label {{
            padding:{_pad}; text-align:center; white-space:nowrap;
            font-size:14px !important; font-weight:500 !important; line-height:1.45;
            border-bottom:1px solid #CBD5E1;
          }}
          .debt-sum-table td.sum-num {{
            padding:{_pad}; text-align:center; white-space:nowrap;
            font-size:13px !important; font-weight:500 !important; line-height:1.45;
            font-variant-numeric:tabular-nums; border-bottom:1px solid #CBD5E1;
          }}
          {_touch_sum_css}
        </style>
                                """,
                                height=_iframe_h,
                                scrolling=False,
                            )
                        disp_debt = debt_view.copy()

                        gubun_order = {"이월": 1, "매출": 2, "수금": 3, "잔액": 4, "합계": 5}
                        disp_debt["구분순위"] = disp_debt["구분"].map(gubun_order).fillna(99)
                        client_order = {c: i for i, c in enumerate(disp_debt["거래처"].unique())}
                        disp_debt["거래처순위"] = disp_debt["거래처"].map(client_order)

                        disp_debt = disp_debt.sort_values(by=["거래처순위", "구분순위"]).drop(columns=["거래처순위", "구분순위"])

                        disp_debt = disp_debt.set_index(["거래처", "구분"])
                        debt_highlight = selected_client != "전체 거래처"
                        df_height = 520 if selected_client != "전체 거래처" else 720
                        show_cols = list(numeric_cols)
                        # 입금기준표 결제조건 → 표 맨 우측 고정 표시
                        if os.path.exists(PAYMENT_TERMS_FALLBACK) and not os.path.exists(PAYMENT_TERMS_PATH):
                            try:
                                shutil.copy2(PAYMENT_TERMS_FALLBACK, PAYMENT_TERMS_PATH)
                            except Exception:
                                pass
                        payment_terms_map = load_payment_terms_map()
                        st.markdown(
                            "<div style='font-size:14px;font-weight:700;color:#1E293B;margin:4px 0 6px;'>"
                            "📋 거래처별 채권 상세</div>",
                            unsafe_allow_html=True,
                        )
                        render_debt_interactive_table(
                            disp_debt[show_cols],
                            debt_highlight,
                            height=df_height,
                            payment_terms_map=payment_terms_map,
                        )
                        # 상세표 아래: 연체개월수 요약 — 거래처(상위검색) 무시, 담당자 필터만 적용
                        # staff 기준 메타는 cache → 거래처만 바꿔도 연체패널 재계산 부담 감소
                        if not staff_debt_df.empty:
                            _staff_num = [c for c in staff_debt_df.columns if c not in ("거래처", "구분")]
                            _staff_months = [c for c in _staff_num if staff_debt_df[c].abs().sum() > 0]
                            _rank_months = [c for c in show_cols if c in _staff_months] or _staff_months
                            render_debt_month_rank_panel(
                                _debt_apply_vat_mode(staff_debt_df, _vat_mode),
                                _rank_months,
                                payment_terms_map=payment_terms_map,
                                height=480,
                                status_month_cols=_staff_months,
                            )
                        else:
                            render_debt_month_rank_panel(
                                debt_view,
                                show_cols,
                                payment_terms_map=payment_terms_map,
                                height=480,
                                status_month_cols=numeric_cols,
                            )
                    else:
                        st.info(
                            "현재 필터(담당자·거래처)에 해당하는 채권 행이 없습니다. "
                            "상단 필터를 「전체」로 바꾸거나, 사이드바에서 채권.csv를 다시 불러오세요."
                        )
                else:
                    if debt_bytes:
                        st.warning(
                            "채권 파일을 읽었지만 표로 변환하지 못했습니다. "
                            "CSV에 '거래처','구분' 열이 있는지 확인한 뒤 다시 업로드·불러오기 하세요."
                        )
                    else:
                        st.info(
                            "채권 데이터가 없습니다. 사이드바에서 채권.csv를 업로드하거나 "
                            "「불러오기」로 경로 파일을 불러오세요."
                        )
            _dash_mount_tab_paint(4, _dash_body_4)
    # Tab 6: 📍 대한민국 V-World 고해상도 한글/위성 지도 적용
    with tab6:
        _defer_tab6 = _dash_should_defer_light_tab(5)
        if _defer_tab6:
            _dash_defer_light_tab_stub("📍 카카오맵", 5)
        if not _defer_tab6:
            def _dash_body_5():
                t6_c1, t6_c2 = st.columns([4, 1])
                _t6_map_df = st.session_state.get("tab6_map_df")
                _t6_map_fig = st.session_state.get("tab6_map_fig")
                with t6_c1:
                    _dash_label_with_xlsx(
                        "<div class='sub-header dashboard-tab-panel-head'>📍 담당자별 거래처 지도 분포 (대한민국 V-World 지도)</div>",
                        key="t6_map",
                        df=_t6_map_df if isinstance(_t6_map_df, pd.DataFrame) else None,
                        hide_index=True,
                        sheet="지도좌표",
                        file_name="T6_거래처지도.xlsx",
                        fig=_t6_map_fig,
                        graph_name="T6_거래처지도.png",
                    )
                t6_c2.markdown(render_update_badge(latest_update_str), unsafe_allow_html=True)

                rest_api_key = "21a8c4d7312051598c2e05dba0b9c0c7"

                map_col1, map_col2, map_col3 = st.columns([1, 1, 1])
                with map_col1:
                    map_style_choice = st.radio(
                        "🗺️ 지도 배경 스타일 선택",
                        ["일반 지도 (V-World 한글 기본도)", "위성 지도 (V-World 고해상도 위성)"],
                        horizontal=True,
                        key="map_style_radio"
                    )
                with map_col2:
                    all_staff_list = sorted(df_base["담당자"].unique()) if not df_base.empty else []
                    map_selected_staff = st.multiselect(
                        "👤 지도 전용 담당자 선택", 
                        options=all_staff_list, 
                        default=all_staff_list,
                        key="map_staff_multiselect"
                    )
                with map_col3:
                    all_map_clients = sorted(df_base["거래처"].unique()) if not df_base.empty else []
                    for _xn in _tab6_extra_site_options():
                        if _xn not in all_map_clients:
                            all_map_clients.append(_xn)
                    all_map_clients = sorted(all_map_clients)
                    map_selected_client = st.multiselect(
                        "🏢 특정 거래처 위치 검색", 
                        options=all_map_clients,
                        placeholder="검색할 거래처명을 입력하세요...",
                        key="map_client_multiselect"
                    )

                if map_selected_client:
                    _render_tab6_addr_book(addr_dict)
                st.markdown("<br>", unsafe_allow_html=True)
                _map_staff_palette = [
                    "#636EFA", "#EF553B", "#00CC96", "#AB63FA", "#FFA15A",
                    "#19D3F3", "#FF6692", "#B6E880", "#FF97FF", "#FECB52",
                    "#1F77B4", "#D62728", "#2CA02C", "#9467BD", "#8C564B",
                ]
                _legend_staffs = [str(s) for s in (map_selected_staff or all_staff_list) if str(s).strip()]
                _legend_staffs = sorted(dict.fromkeys(_legend_staffs))
                _legend_html = "".join(
                    f'<span style="display:inline-flex;align-items:center;margin:0 10px 4px 0;'
                    f'font-size:13px;color:#334155;white-space:nowrap;">'
                    f'<span style="width:12px;height:12px;border-radius:50%;'
                    f'background:{_map_staff_palette[i % len(_map_staff_palette)]};'
                    f'display:inline-block;margin-right:5px;"></span>'
                    f"{html.escape(s)}</span>"
                    for i, s in enumerate(_legend_staffs)
                )
                ctrl_space, ctrl_c1, ctrl_c2, ctrl_c3, ctrl_c4, ctrl_c5 = st.columns([3.8, 1.25, 1.0, 0.95, 0.95, 1.2])

                with ctrl_space:
                    st.markdown(
                        "<div style='display:flex;flex-wrap:wrap;align-items:center;min-height:38px;'>"
                        "<span style='font-size:13px;color:#334155;font-weight:600;margin-right:10px;'>담당자</span>"
                        f"{_legend_html}</div>",
                        unsafe_allow_html=True,
                    )
                with ctrl_c1:
                    btn_load_map = st.button("🗺️ 지도 새로고침/조회", type="primary", use_container_width=True)
                with ctrl_c2:
                    btn_zoom_in = st.button("➕ 확대 (+)", use_container_width=True)
                with ctrl_c3:
                    btn_zoom_out = st.button("➖ 축소 (-)", use_container_width=True)
                with ctrl_c4:
                    btn_reset_map = st.button("🏠 기본 위치", use_container_width=True)
                with ctrl_c5:
                    _box_on = bool(st.session_state.get("tab6_box_mode"))
                    st.button(
                        "⬚ 드래그 선택",
                        key="tab6_box_btn",
                        type="primary" if _box_on else "secondary",
                        use_container_width=True,
                        on_click=_tab6_toggle_box_mode,
                        help="켜면 마우스·애플펜슬·손가락으로 네모를 그려 안의 업체를 고릅니다. 끄면 지도를 이동합니다.",
                    )

                # 재시작·다른 탭 조작 시 전체 지오코딩이 돌지 않도록: 조회 버튼 후에만 로드
                if "show_map" not in st.session_state:
                    st.session_state.show_map = False
                if btn_load_map:
                    st.session_state.show_map = True
                    st.session_state.map_force_rebuild = True
                if btn_zoom_in or btn_zoom_out or btn_reset_map:
                    st.session_state.show_map = True

                map_filter_fp = (
                    tuple(sorted(map_selected_staff or [])),
                    tuple(sorted(map_selected_client or [])),
                    tuple(
                        sorted(
                            (p, s["name"], s["addr"])
                            for p, sites in _tab2_load_extra_sites().items()
                            for s in sites
                        )
                    ),
                )

                if not st.session_state.show_map:
                    st.info("담당자·거래처를 선택한 뒤 **지도 새로고침/조회**를 누르면 지도를 불러옵니다. (재시작 시 자동 조회하지 않아 앱이 빨라집니다)")
                else:
                    need_rebuild = (
                        st.session_state.pop("map_force_rebuild", False)
                        or st.session_state.get("tab6_map_fp") != map_filter_fp
                        or "tab6_map_df" not in st.session_state
                    )

                    if need_rebuild:
                        target_map_df = df_base.copy()
                        if map_selected_client:
                            target_map_df = target_map_df[target_map_df["거래처"].isin(map_selected_client)]
                        elif map_selected_staff:
                            target_map_df = target_map_df[target_map_df["담당자"].isin(map_selected_staff)]

                        map_data = []
                        invalid_clients = []
                        _staff_from_base = {}
                        if not df_base.empty and "거래처" in df_base.columns and "담당자" in df_base.columns:
                            _staff_from_base = {
                                str(r["거래처"]): str(r["담당자"])
                                for _, r in df_base[["거래처", "담당자"]].drop_duplicates(subset=["거래처"]).iterrows()
                            }
                        unique_clients_df = (
                            target_map_df[["거래처", "담당자"]].drop_duplicates(subset=["거래처"])
                            if not target_map_df.empty
                            else target_map_df
                        )
                        _vis_parents = (
                            None
                            if map_selected_client
                            else (
                                set(unique_clients_df["거래처"].astype(str))
                                if not unique_clients_df.empty and "거래처" in unique_clients_df.columns
                                else set()
                            )
                        )
                        _xrows = _tab6_extra_map_rows(
                            _staff_from_base, map_selected_client, visible_parents=_vis_parents
                        )
                        if not unique_clients_df.empty or _xrows:
                            total_cnt = max(1, len(unique_clients_df) + len(_xrows))
                            disk_cache = _load_kakao_geocode_disk()
                            dirty = [False]
                            progress_text = "주소 좌표 변환 중 (디스크 캐시 우선) 🚀"
                            my_bar = st.progress(0, text=progress_text)
                            _done = 0

                            for i, (_, row) in enumerate(unique_clients_df.iterrows()):
                                c_name = row["거래처"]
                                c_staff = row["담당자"]
                                c_addr_raw = resolve_client_address(c_name, addr_dict)
                                c_addr = c_addr_raw if c_addr_raw else "등록된 주소 정보가 없습니다."
                                lat, lon = get_lat_lon_kakao_disk(c_name, c_addr, rest_api_key, disk_cache, dirty)
                                if lat is not None and lon is not None:
                                    map_data.append(
                                        {
                                            "거래처": c_name,
                                            "담당자": c_staff,
                                            "주소": c_addr,
                                            "lat": lat,
                                            "lon": lon,
                                        }
                                    )
                                else:
                                    invalid_clients.append(c_name)
                                _done += 1
                                my_bar.progress(_done / total_cnt, text=f"{progress_text} ({_done}/{total_cnt})")
                            for _xr in _xrows:
                                lat, lon = get_lat_lon_kakao_disk(
                                    _xr["거래처"], _xr["주소"], rest_api_key, disk_cache, dirty
                                )
                                if lat is not None and lon is not None:
                                    map_data.append(
                                        {
                                            "거래처": _xr["거래처"],
                                            "담당자": _xr["담당자"],
                                            "주소": _xr["주소"],
                                            "lat": lat,
                                            "lon": lon,
                                        }
                                    )
                                else:
                                    invalid_clients.append(_xr["거래처"])
                                _done += 1
                                my_bar.progress(
                                    min(1.0, _done / total_cnt),
                                    text=f"{progress_text} ({_done}/{total_cnt})",
                                )
                            my_bar.empty()
                            if dirty[0]:
                                _save_kakao_geocode_disk(disk_cache)

                        st.session_state.tab6_map_df = pd.DataFrame(map_data) if map_data else pd.DataFrame()
                        st.session_state.tab6_invalid_clients = invalid_clients
                        st.session_state.tab6_map_fp = map_filter_fp
                        st.session_state.pop("tab6_box_sel", None)

                    map_df = st.session_state.get("tab6_map_df", pd.DataFrame())
                    invalid_clients = st.session_state.get("tab6_invalid_clients", [])

                    if map_df is not None and not map_df.empty:
                        center_lat = float(map_df["lat"].mean())
                        center_lon = float(map_df["lon"].mean())

                        default_zoom = 13 if map_selected_client and len(map_selected_client) <= 3 else 8

                        if "map_zoom" not in st.session_state or btn_reset_map or btn_load_map:
                            st.session_state.map_zoom = default_zoom

                        if btn_zoom_in:
                            st.session_state.map_zoom = min(st.session_state.map_zoom + 2, 20)
                        elif btn_zoom_out:
                            st.session_state.map_zoom = max(st.session_state.map_zoom - 2, 2)

                        vworld_base = "https://xdworld.vworld.kr/2d/Base/service/{z}/{x}/{y}.png"
                        vworld_sat = "https://xdworld.vworld.kr/2d/Satellite/service/{z}/{x}/{y}.jpeg"
                        vworld_hybrid = "https://xdworld.vworld.kr/2d/Hybrid/service/{z}/{x}/{y}.png"
                        dynamic_key = f"map_chart_{hash(str(map_selected_staff))}_{hash(str(map_selected_client))}"
                        _staffs = sorted(map_df["담당자"].astype(str).unique())
                        _cmap = {s: _map_staff_palette[i % len(_map_staff_palette)] for i, s in enumerate(_staffs)}
                        _pts = []
                        for _, _r in map_df.iterrows():
                            _staff = str(_r["담당자"])
                            _pts.append({
                                "lat": float(_r["lat"]),
                                "lon": float(_r["lon"]),
                                "name": str(_r["거래처"]),
                                "staff": _staff,
                                "addr": str(_r.get("주소") or ""),
                                "color": _cmap.get(_staff, "#636EFA"),
                            })
                        _box_on = bool(st.session_state.get("tab6_box_mode"))
                        if _box_on:
                            st.session_state.pop("tab6_map_fig", None)
                            st.caption("드래그 선택 켜짐 · 네모로 고르고, 왼쪽 + − · 화살표로 확대·이동합니다.")
                        # 드래그 선택은 iframe Leaflet(이미 되는 지도) + 네모. CCv2는 타일이 깨져 쓰지 않는다.
                        if _box_on:
                            _use_sat = "일반" not in map_style_choice
                            _tiles_js = (
                                f'L.tileLayer("{vworld_sat}", {{maxZoom:19, attribution:"VWorld"}}).addTo(map);'
                                f'L.tileLayer("{vworld_hybrid}", {{maxZoom:19, attribution:"VWorld"}}).addTo(map);'
                                if _use_sat
                                else f'L.tileLayer("{vworld_base}", {{maxZoom:19, attribution:"VWorld"}}).addTo(map);'
                            )
                            components.html(
                                _tab6_box_select_html(
                                    center_lat,
                                    center_lon,
                                    st.session_state.map_zoom,
                                    _tiles_js,
                                    _pts,
                                ),
                                height=900,
                                scrolling=True,
                            )
                        elif is_touch_ui():
                            st.session_state.pop("tab6_map_fig", None)
                            _staffs = sorted(map_df["담당자"].astype(str).unique())
                            _cmap = {s: _map_staff_palette[i % len(_map_staff_palette)] for i, s in enumerate(_staffs)}
                            _pts = []
                            for _, _r in map_df.iterrows():
                                _staff = str(_r["담당자"])
                                _pts.append({
                                    "lat": float(_r["lat"]),
                                    "lon": float(_r["lon"]),
                                    "name": str(_r["거래처"]),
                                    "staff": _staff,
                                    "addr": str(_r.get("주소") or ""),
                                    "color": _cmap.get(_staff, "#636EFA"),
                                })
                            _use_sat = "일반" not in map_style_choice
                            _tiles_js = (
                                f'L.tileLayer("{vworld_sat}", {{maxZoom:19, attribution:"VWorld"}}).addTo(map);'
                                f'L.tileLayer("{vworld_hybrid}", {{maxZoom:19, attribution:"VWorld"}}).addTo(map);'
                                if _use_sat
                                else f'L.tileLayer("{vworld_base}", {{maxZoom:19, attribution:"VWorld"}}).addTo(map);'
                            )
                            _pts_json = json.dumps(_pts, ensure_ascii=False)
                            _leaflet_html = f"""<!DOCTYPE html>
            <html><head><meta charset="utf-8"/>
            <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0"/>
            <link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css"/>
            <script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
            <style>
              html, body {{ margin:0; height:100%; }}
              #map {{ width:100%; height:600px; }}
            </style></head>
            <body>
            <div id="map"></div>
            <script>
            (function() {{
              var map = L.map("map", {{ zoomControl: true }}).setView(
                [{float(center_lat)}, {float(center_lon)}], {int(st.session_state.map_zoom)}
              );
              {_tiles_js}
              var pts = {_pts_json};
              pts.forEach(function(p) {{
                var m = L.circleMarker([p.lat, p.lon], {{
                  radius: 8,
                  color: "#ffffff",
                  weight: 1.5,
                  fillColor: p.color,
                  fillOpacity: 0.95
                }});
                m.bindPopup("<b>" + p.name + "</b><br/>담당자: " + p.staff + "<br/>" + (p.addr || ""));
                m.addTo(map);
              }});
            }})();
            </script>
            </body></html>"""
                            components.html(_leaflet_html, height=600, scrolling=False)
                        else:
                            # plotly 호환: 신버전은 scatter_map(MapLibre, map_style/map_layers),
                            # 구버전은 scatter_mapbox(mapbox_style/mapbox_layers). 최신 plotly에서
                            # scatter_mapbox 가 제거돼 앱 전체가 막히던 문제 방지.
                            _new_map_api = hasattr(px, "scatter_map")
                            _mk_scatter = px.scatter_map if _new_map_api else px.scatter_mapbox
                            _plot_staffs = sorted(map_df["담당자"].astype(str).unique())
                            fig_map = _mk_scatter(
                                map_df,
                                lat="lat",
                                lon="lon",
                                color="담당자",
                                hover_name="거래처",
                                hover_data={"주소": True, "lat": False, "lon": False, "담당자": False},
                                zoom=st.session_state.map_zoom,
                                center={"lat": center_lat, "lon": center_lon},
                                height=600,
                                color_discrete_sequence=_map_staff_palette,
                                category_orders={"담당자": _plot_staffs},
                            )
                            fig_map.update_traces(marker=dict(size=14, opacity=0.9))
                            st.session_state["tab6_map_fig"] = fig_map
                            if "일반" in map_style_choice:
                                _vw_layers = [
                                    {"below": 'traces', "sourcetype": "raster", "source": [vworld_base]}
                                ]
                            else:
                                _vw_layers = [
                                    {"below": 'traces', "sourcetype": "raster", "source": [vworld_sat]},
                                    {"below": 'traces', "sourcetype": "raster", "source": [vworld_hybrid]}
                                ]
                            _map_layout_common = dict(
                                margin={"r": 0, "t": 10, "l": 0, "b": 0},
                                showlegend=False,
                            )
                            if _new_map_api:
                                fig_map.update_layout(map_style="white-bg", map_layers=_vw_layers, **_map_layout_common)
                            else:
                                fig_map.update_layout(mapbox_style="white-bg", mapbox_layers=_vw_layers, **_map_layout_common)
                            render_plotly_chart(fig_map, use_container_width=True, key=dynamic_key, allow_drag=True)
                        if invalid_clients:
                            with st.expander("⚠️ 지도에 표시되지 않은 거래처 (주소 정보 없음 또는 좌표 변환 실패)"):
                                st.write(", ".join(invalid_clients))
                    else:
                        st.info("조건에 맞는 거래처 데이터가 없습니다.")
            _dash_mount_tab_paint(5, _dash_body_5)
        # Tab 7: 🏭 설비 재고 현황
    with tab7:
        _defer_tab7 = _dash_should_defer_light_tab(6)
        if _defer_tab7:
            _dash_defer_light_tab_stub("🏭 설비 재고 현황", 6)
        if not _defer_tab7:
            def _dash_body_6():
                t7_c1, t7_c2 = st.columns([4, 1])
                with t7_c1:
                    _dash_label_with_xlsx(
                        "<div class='sub-header dashboard-tab-panel-head'>🏭 고압가스 탱크 및 기화기 재고 현황</div>",
                        key="t7_head",
                        df=pd.concat(
                            [d for d in (df_tank, df_vaporizer) if isinstance(d, pd.DataFrame) and not d.empty],
                            ignore_index=True,
                        ) if (not df_tank.empty or not df_vaporizer.empty) else None,
                        hide_index=True,
                        sheet="설비재고",
                        file_name="T7_설비재고현황.xlsx",
                    )
                with t7_c2:
                    st.markdown("<div style='margin-top: 15px;'></div>", unsafe_allow_html=True)
                    tab7_default = get_saved_date(TAB7_DATE_FILE)
                    tab7_date = st.date_input("기준일", value=tab7_default, key="tab7_date", label_visibility="collapsed")
                    if tab7_date != tab7_default:
                        set_saved_date(TAB7_DATE_FILE, tab7_date)
                if not df_tank.empty or not df_vaporizer.empty:
                    eq_col1, eq_col2, eq_col3, eq_col4 = st.columns(4)
    
                    with eq_col1:
                        available_branches = []
                        if not df_tank.empty and '지사' in df_tank.columns:
                            available_branches.extend(df_tank['지사'].dropna().unique())
                        if not df_vaporizer.empty and '지사' in df_vaporizer.columns:
                            available_branches.extend(df_vaporizer['지사'].dropna().unique())
                        selected_branch = st.selectbox("📍 지사 선택 (전체 조회)", ["전체 지사"] + sorted(list(set(available_branches))))
    
                    with eq_col2:
                        selected_equip_type = st.selectbox("🛢️ 설비 종류 선택", ["전체 보기", "탱크 재고", "기화기 재고"])
                    with eq_col3:
                        selected_status = st.selectbox("📌 사용구분 필터", ["전체 상태", "유휴 장비", "거래처 사용중"])
                    with eq_col4:
                        eq_items = []
                        if not df_tank.empty and '품목' in df_tank.columns:
                            eq_items.extend(df_tank['품목'].dropna().astype(str).tolist())
                        if not df_vaporizer.empty and '기화형식' in df_vaporizer.columns:
                            eq_items.extend(df_vaporizer['기화형식'].dropna().astype(str).tolist())
                        unique_eq_items = sorted(list(set([i.strip() for i in eq_items if i.strip() != ''])))
                        selected_eq_item = st.selectbox("📦 품목/형식 선택", ["전체 품목/형식"] + unique_eq_items)
                    st.markdown("---")
                    if not df_tank.empty:
                        if '사용구분' in df_tank.columns:
                            mask_idle = df_tank['사용구분'].astype(str).str.contains('유휴')
                            df_tank.loc[mask_idle, '사용구분'] = '🟢 ' + df_tank.loc[mask_idle, '사용구분'].astype(str).str.replace('🟢 ', '').str.replace('🏢 ', '')
                            df_tank.loc[~mask_idle, '사용구분'] = '🏢 ' + df_tank.loc[~mask_idle, '사용구분'].astype(str).str.replace('🟢 ', '').str.replace('🏢 ', '')
                    if not df_vaporizer.empty:
                        if '사용구분' in df_vaporizer.columns:
                            mask_idle_v = df_vaporizer['사용구분'].astype(str).str.contains('유휴')
                            df_vaporizer.loc[mask_idle_v, '사용구분'] = '🟢 ' + df_vaporizer.loc[mask_idle_v, '사용구분'].astype(str).str.replace('🟢 ', '').str.replace('🏢 ', '')
                            df_vaporizer.loc[~mask_idle_v, '사용구분'] = '🏢 ' + df_vaporizer.loc[~mask_idle_v, '사용구분'].astype(str).str.replace('🟢 ', '').str.replace('🏢 ', '')
                    if selected_equip_type in ["전체 보기", "탱크 재고"]:
                        if not df_tank.empty:
                            filtered_tank = filter_equipment_by_branch(df_tank, selected_branch)
                            if selected_status != "전체 상태" and '사용구분' in filtered_tank.columns:
                                filtered_tank = filtered_tank[filtered_tank['사용구분'].astype(str).str.contains(selected_status, regex=False)]
                            if selected_eq_item != "전체 품목/형식" and '품목' in filtered_tank.columns:
                                filtered_tank = filtered_tank[filtered_tank['품목'].astype(str).str.strip() == selected_eq_item]
                            _dash_label_with_xlsx(
                                "<div style='font-size: 16px; font-weight: 700; color: #1E3A8A; margin-bottom: 10px;'>🛢️ 초저온 탱크 재고 현황</div>",
                                key="t7_tank",
                                df=filtered_tank,
                                hide_index=True,
                                sheet="탱크재고",
                                file_name="T7_탱크재고.xlsx",
                            )
                            st.dataframe(filtered_tank, use_container_width=True, height=350, hide_index=True)
                        else:
                            st.markdown("<div style='font-size: 16px; font-weight: 700; color: #1E3A8A; margin-bottom: 10px;'>🛢️ 초저온 탱크 재고 현황</div>", unsafe_allow_html=True)
                    if selected_equip_type in ["전체 보기", "기화기 재고"]:
                        if selected_equip_type == "전체 보기":
                            st.markdown("<br>", unsafe_allow_html=True)
        
                        if not df_vaporizer.empty:
                            filtered_vap = filter_equipment_by_branch(df_vaporizer, selected_branch)
                            if selected_status != "전체 상태" and '사용구분' in filtered_vap.columns:
                                filtered_vap = filtered_vap[filtered_vap['사용구분'].astype(str).str.contains(selected_status, regex=False)]
                            if selected_eq_item != "전체 품목/형식" and '기화형식' in filtered_vap.columns:
                                filtered_vap = filtered_vap[filtered_vap['기화형식'].astype(str).str.strip() == selected_eq_item]
                            _dash_label_with_xlsx(
                                "<div style='font-size: 16px; font-weight: 700; color: #1E3A8A; margin-bottom: 10px;'>♨️ 기화기 재고 현황</div>",
                                key="t7_vap",
                                df=filtered_vap,
                                hide_index=True,
                                sheet="기화기재고",
                                file_name="T7_기화기재고.xlsx",
                            )
                            st.dataframe(filtered_vap, use_container_width=True, height=350, hide_index=True)
                        else:
                            st.markdown("<div style='font-size: 16px; font-weight: 700; color: #1E3A8A; margin-bottom: 10px;'>♨️ 기화기 재고 현황</div>", unsafe_allow_html=True)
            _dash_mount_tab_paint(6, _dash_body_6)
        # Tab 8: 🛢️ 통합 탱크 재고
    with tab8:
        _defer_tab8 = _dash_should_defer_light_tab(7)
        if _defer_tab8:
            _dash_defer_light_tab_stub("🛢️ 통합 탱크 재고", 7)
        if not _defer_tab8:
            def _dash_integrated_view(src):
                """제목행이 있는 통합탱크 표는 가스품목 줄을 열로 맞춘다. 이 탭에서만 쓴다."""
                if isinstance(src, pd.DataFrame) and "품목" in src.columns and "사용구분" in src.columns:
                    return src

                def _promote(frame):
                    if not isinstance(frame, pd.DataFrame) or frame.empty:
                        return None
                    header_pos = None
                    for pos in range(len(frame)):
                        vals = [
                            str(v).strip()
                            for v in frame.iloc[pos].tolist()
                            if pd.notna(v) and str(v).strip()
                        ]
                        if "가스품목" in vals and "사용구분" in vals:
                            header_pos = pos
                            break
                    if header_pos is None:
                        return None
                    names = []
                    seen = {}
                    for v in frame.iloc[header_pos].tolist():
                        name = str(v).strip() if pd.notna(v) else ""
                        if not name or name.lower().startswith("unnamed"):
                            names.append("")
                            continue
                        n = seen.get(name, 0)
                        seen[name] = n + 1
                        names.append(name if n == 0 else f"{name}.{n}")
                    body = frame.iloc[header_pos + 1 :].copy()
                    body.columns = names
                    body = body.loc[:, [c for c in body.columns if c]]
                    body = body.dropna(how="all")
                    if "가스품목" in body.columns and "품목" not in body.columns:
                        body = body.rename(columns={"가스품목": "품목"})
                    if "품목" in body.columns:
                        item = body["품목"].astype(str).str.strip()
                        body = body[item.ne("") & ~item.isin(["nan", "None"])]
                    if "현재 거래처" in body.columns:
                        client = body["현재 거래처"].astype(str).str.strip()
                        body = body[client.ne("") & ~client.isin(["nan", "None"])]
                    return body.reset_index(drop=True)

                parsed = None
                raw_bytes = int_bytes if isinstance(int_bytes, (bytes, bytearray)) else None
                if raw_bytes:
                    decoded = None
                    for enc in ("utf-8-sig", "utf-8", "cp949", "euc-kr"):
                        try:
                            decoded = raw_bytes.decode(enc)
                            break
                        except UnicodeDecodeError:
                            continue
                    if decoded is None:
                        decoded = raw_bytes.decode("utf-8", errors="replace")
                    try:
                        parsed = _promote(
                            pd.read_csv(
                                io.StringIO(decoded),
                                header=None,
                                dtype=str,
                                keep_default_na=False,
                                on_bad_lines="skip",
                                engine="python",
                            )
                        )
                    except Exception:
                        parsed = None
                if isinstance(parsed, pd.DataFrame) and not parsed.empty:
                    return parsed
                promoted = _promote(src)
                if isinstance(promoted, pd.DataFrame):
                    return promoted
                return src if isinstance(src, pd.DataFrame) else pd.DataFrame()

            def _dash_body_7():
                df_int_src = _dash_integrated_view(df_integrated)
                t8_c1, t8_c2 = st.columns([4, 1])
                with t8_c1:
                    _dash_label_with_xlsx(
                        "<div class='sub-header dashboard-tab-panel-head'>🛢️ 통합 고압가스 탱크 재고 현황</div>",
                        key="t8_head",
                        df=df_int_src if isinstance(df_int_src, pd.DataFrame) and not df_int_src.empty else None,
                        hide_index=True,
                        sheet="통합탱크",
                        file_name="T8_통합탱크재고.xlsx",
                    )
                with t8_c2:
                    st.markdown("<div style='margin-top: 15px;'></div>", unsafe_allow_html=True)
                    tab8_default = get_saved_date(TAB8_DATE_FILE)
                    tab8_date = st.date_input("기준일", value=tab8_default, key="int_date", label_visibility="collapsed")
                    if tab8_date != tab8_default:
                        set_saved_date(TAB8_DATE_FILE, tab8_date)
    
                _int_ready = (
                    isinstance(df_int_src, pd.DataFrame)
                    and not df_int_src.empty
                    and "품목" in df_int_src.columns
                    and "사용구분" in df_int_src.columns
                )
                if _int_ready:
                    int_col0, int_col1, int_col2 = st.columns(3)
                    with int_col0:
                        clients = ["전체 거래처"]
                        if "현재 거래처" in df_int_src.columns:
                            clients += sorted({
                                str(x).strip()
                                for x in df_int_src["현재 거래처"].dropna()
                                if str(x).strip()
                            })
                        sel_client = st.selectbox("🏢 거래처", clients, key="int_client")
                    with int_col1:
                        items = ["전체 품목"] + sorted([str(x) for x in df_int_src['품목'].dropna().unique() if str(x).strip()])
                        sel_item = st.selectbox("📦 품목 선택", items, key="int_item")
                    with int_col2:
                        statuses = ["전체 상태"] + sorted([str(x) for x in df_int_src['사용구분'].dropna().unique() if str(x).strip()])
                        sel_status = st.selectbox("📌 사용구분", statuses, key="int_status")
                    st.markdown("---")
                    df_int_filtered = df_int_src.copy()
                    if sel_client != "전체 거래처" and "현재 거래처" in df_int_filtered.columns:
                        df_int_filtered = df_int_filtered[
                            df_int_filtered["현재 거래처"].astype(str).str.strip() == sel_client
                        ]
                    if sel_item != "전체 품목":
                        df_int_filtered = df_int_filtered[df_int_filtered['품목'].astype(str) == sel_item]
                    if sel_status != "전체 상태":
                        df_int_filtered = df_int_filtered[df_int_filtered['사용구분'].astype(str) == sel_status]
                    total_tanks = len(df_int_filtered)
                    idle_tanks = len(df_int_filtered[df_int_filtered['사용구분'].astype(str).str.contains('유휴', na=False)])
                    inuse_tanks = total_tanks - idle_tanks
    
                    k1, k2, k3 = st.columns(3)
                    k1.markdown(f"<div class='metric-box'><div class='metric-label'>총 탱크 수량</div><div class='metric-value'>{total_tanks:,} 기</div></div>", unsafe_allow_html=True)
                    k2.markdown(f"<div class='metric-box'><div class='metric-label'>🟢 유휴 장비 (대기중)</div><div class='metric-value' style='color:#059669;'>{idle_tanks:,} 기</div></div>", unsafe_allow_html=True)
                    k3.markdown(f"<div class='metric-box'><div class='metric-label'>🏢 사용/충전중</div><div class='metric-value' style='color:#2563EB;'>{inuse_tanks:,} 기</div></div>", unsafe_allow_html=True)
                    df_display = df_int_filtered.copy()
                    if '사용구분' in df_display.columns:
                        mask_idle = df_display['사용구분'].astype(str).str.contains('유휴')
                        df_display.loc[mask_idle, '사용구분'] = '🟢 ' + df_display.loc[mask_idle, '사용구분'].astype(str).str.replace('🟢 ', '').str.replace('🏢 ', '')
                        df_display.loc[~mask_idle, '사용구분'] = '🏢 ' + df_display.loc[~mask_idle, '사용구분'].astype(str).str.replace('🟢 ', '').str.replace('🏢 ', '')
                    _dash_label_with_xlsx(
                        "<div style='font-size: 14px; font-weight: 600; color: #334155; margin-bottom: 10px; margin-top: 20px;'>📋 상세 재고 데이터</div>",
                        key="t8_detail",
                        df=df_display,
                        hide_index=True,
                        sheet="상세재고",
                        file_name="T8_통합탱크상세.xlsx",
                    )
                    st.dataframe(df_display, use_container_width=True, height=600, hide_index=True)
                elif isinstance(df_int_src, pd.DataFrame) and not df_int_src.empty:
                    st.warning("통합 탱크 재고 파일에 '품목' 또는 '사용구분' 열이 없습니다. 재고 원본 csv를 다시 올려 주세요.")
                else:
                    st.warning("통합 탱크 재고 데이터가 없습니다. 폴더에 '통합탱크재고.csv'를 넣거나 왼쪽 사이드바에서 업로드해주세요.")
            _dash_mount_tab_paint(7, _dash_body_7)
        # Tab 9: 📈 수익성 분석 (엑셀 함수 동일 적용)
        # 입력 변경 시 Tab9만 부분 재실행 (다른 탭·상단 로딩 생략)
        @st.fragment
        def _render_profitability_analysis_tab(latest_update_str):
            t9_c1, t9_c2 = st.columns([4, 1])
            t9_c1.markdown(
                "<div class='sub-header dashboard-tab-panel-head'>📈 투자대비 수익성 분석</div>",
                unsafe_allow_html=True,
            )
            t9_c2.markdown(render_update_badge(latest_update_str), unsafe_allow_html=True)
            st.caption("엑셀「수익성분석.xlsx」함수를 그대로 적용합니다. 입력값을 바꾸면 결과가 즉시 재계산됩니다.")
            if "profit_inputs" not in st.session_state:
                st.session_state["profit_inputs"] = load_profit_inputs()
            p0 = st.session_state["profit_inputs"]
            _pf_keys = [
                "pf_name", "pf_tank_gas", "pf_tank_cap_mode",
                "pf_tank_liters", "pf_tank_liters__comma",
                "pf_tank_kg", "pf_tank_kg__comma", "pf_tank_spec",
                "pf_hourly_mode", "pf_hourly_usage", "pf_hourly_nm3", "pf_operating_hours",
                "pf_operating_days", "pf_auto_monthly",
                "pf_tank_price", "pf_tank_price__comma", "pf_usage", "pf_usage__comma",
                "pf_const", "pf_const__comma", "pf_vap_cap", "pf_vap_cap__comma",
                "pf_vap_note", "pf_vap_price", "pf_vap_price__comma",
                "pf_buy", "pf_logi", "pf_supply",
                "pf_rate", "pf_mgmt", "pf_dep", "pf_rent", "pf_rent_n",
                "pf_origin", "pf_dest", "pf_origin_cands", "pf_dest_cands",
                "pf_origin_q", "pf_dest_q", "pf_origin_pick", "pf_dest_pick",
                "pf_lkm", "pf_lfuel", "pf_leff", "pf_ltoll", "pf_lrt", "pf_lkg",
            ]
            # —— 입력 (물류비 계산 → 단가 순, 글씨·위젯 스타일은 단가란과 동일) ——
            st.markdown("##### ◆ 프로젝트 / 장비 투자비")
            c_name, c_gas = st.columns([1, 1])
            project_name = c_name.text_input("거래처/프로젝트명", value=str(p0.get("project_name", "")), key="pf_name")
            _gas0 = str(p0.get("tank_gas") or PROFIT_DEFAULTS["tank_gas"])
            if _gas0 not in GAS_OPTIONS:
                _gas0 = GAS_OPTIONS[0]
            tank_gas = c_gas.selectbox(
                "탱크 가스 종류",
                GAS_OPTIONS,
                index=GAS_OPTIONS.index(_gas0),
                key="pf_tank_gas",
                help="질소·알곤·산소·탄산·수소·헬륨. 내용적(L) 입력 시 kg 환산에 사용됩니다.",
            )
            _dens = float(GAS_DENSITY_KG_PER_L.get(tank_gas, 0.808))
            _mode0 = str(p0.get("tank_capacity_mode") or "liters")
            if _mode0 not in ("liters", "kg"):
                _mode0 = "liters"
            tank_capacity_mode = st.radio(
                "탱크 용량 입력 방식",
                options=["liters", "kg"],
                index=0 if _mode0 == "liters" else 1,
                format_func=lambda m: "내용적(L) → kg 환산" if m == "liters" else "용량(kg) 직접 입력",
                horizontal=True,
                key="pf_tank_cap_mode",
                help="L로 넣거나, kg를 바로 넣을 수 있습니다.",
            )
            _kg0 = parse_tank_capacity_kg(p0.get("tank_spec", PROFIT_DEFAULTS["tank_spec"]))
            _liters0 = p0.get("tank_liters")
            if _liters0 is None or float(_liters0 or 0) <= 0:
                _liters0 = (_kg0 / _dens) if _dens > 0 and _kg0 > 0 else float(PROFIT_DEFAULTS["tank_liters"])
            t_l, t_k = st.columns([1, 1])
            if tank_capacity_mode == "liters":
                with t_l:
                    tank_liters = profit_int_comma_input(
                        "TANK 내용적 (L)",
                        key="pf_tank_liters",
                        value=_liters0,
                        help=f"{tank_gas} 밀도 {_dens:g} kg/L × 내용적(L) = 용량(kg)",
                    )
                tank_kg = round(liters_to_tank_kg(tank_liters, tank_gas))
                st.session_state["pf_tank_kg"] = int(tank_kg)
                st.session_state["pf_tank_kg__comma"] = f"{int(tank_kg):,}"
                t_k.markdown(
                    f"<div style='padding-top:0.2rem;'>"
                    f"<div style='font-size:0.875rem;color:#31333F;margin-bottom:0.25rem;'>TANK 용량 (kg) 환산</div>"
                    f"<div style='font-size:1rem;font-weight:600;color:#0F172A;'>{tank_kg:,.0f}</div>"
                    f"<div style='font-size:0.75rem;color:#64748B;'>"
                    f"{tank_gas} {_dens:g} kg/L × {float(tank_liters):,.0f} L</div>"
                    f"</div>",
                    unsafe_allow_html=True,
                )
            else:
                with t_k:
                    tank_kg = profit_int_comma_input(
                        "TANK 용량 (kg) 직접입력",
                        key="pf_tank_kg",
                        value=_kg0 if _kg0 > 0 else 4900,
                        help="용량을 kg로 바로 입력합니다. 왕복횟수 계산에 사용됩니다.",
                    )
                tank_liters = round(float(tank_kg) / _dens) if _dens > 0 else 0.0
                st.session_state["pf_tank_liters"] = int(tank_liters)
                st.session_state["pf_tank_liters__comma"] = f"{int(tank_liters):,}"
                t_l.markdown(
                    f"<div style='padding-top:0.2rem;'>"
                    f"<div style='font-size:0.875rem;color:#31333F;margin-bottom:0.25rem;'>TANK 내용적 (L) 환산</div>"
                    f"<div style='font-size:1rem;font-weight:600;color:#0F172A;'>{tank_liters:,.0f}</div>"
                    f"<div style='font-size:0.75rem;color:#64748B;'>"
                    f"{float(tank_kg):,.0f} kg ÷ {tank_gas} {_dens:g} kg/L</div>"
                    f"</div>",
                    unsafe_allow_html=True,
                )
            tank_spec = float(tank_kg)  # 저장·계산용 (단위: kg)
            _nm3 = tank_kg_to_nm3(tank_kg, tank_gas)
            _nm3_per_kg = float(GAS_NM3_PER_KG.get(tank_gas, 0))
            st.caption(
                f"기체환산({tank_gas}): {float(tank_kg):,.0f} kg × {_nm3_per_kg:g} Nm³/kg = "
                f"**{_nm3:,.1f} Nm³**  ·  내용적 {float(tank_liters):,.0f} L 기준 "
                f"{tank_liters_to_nm3(tank_liters, tank_gas):,.1f} Nm³"
            )
            with st.expander("각 가스별 밀도·기체환산 비교", expanded=False):
                st.caption("동일 내용적(L)으로 가스별 kg·Nm³를 비교합니다. ★ = 현재 선택 가스. (0℃·1atm 대략값)")
                _gas_df = pd.DataFrame(gas_conversion_rows(tank_liters, tank_kg, tank_gas))
                _gas_df["밀도(kg/L)"] = _gas_df["밀도(kg/L)"].map(lambda x: f"{float(x):.4g}")
                _gas_df["Nm³/kg"] = _gas_df["Nm³/kg"].map(lambda x: f"{float(x):.4g}")
                _gas_df["내용적 기준 kg"] = _gas_df["내용적 기준 kg"].map(lambda x: f"{float(x):,.1f}")
                _gas_df["내용적 기준 Nm³"] = _gas_df["내용적 기준 Nm³"].map(lambda x: f"{float(x):,.1f}")
                _gas_df["현재탱크 Nm³"] = _gas_df["현재탱크 Nm³"].map(
                    lambda x: f"{float(x):,.1f}" if isinstance(x, (int, float)) else str(x)
                )
                st.dataframe(_gas_df, hide_index=True, width="stretch")
            # 별도 작은 타일: 탱크 사용주기 (화면 복잡도 ↓ — 접힌 expander)
            _nm3pkg = float(GAS_NM3_PER_KG.get(tank_gas, 0) or 0)
            with st.expander("⏱ 탱크 사용주기 (시간당 사용량 · 가동시간)", expanded=False):
                st.caption(
                    f"충전기준 = 탱크×80% · 사용주기 = 충전기준 ÷ (시간당kg × 일가동) · "
                    f"{tank_gas} 환산 {_nm3pkg:g} Nm³/kg"
                )
                # 기존 float 세션값 → 정수 (format=%d 호환)
                for _pk in ("pf_hourly_nm3", "pf_hourly_usage", "pf_operating_hours", "pf_operating_days"):
                    if _pk in st.session_state:
                        try:
                            st.session_state[_pk] = int(round(float(st.session_state[_pk])))
                        except Exception:
                            pass
                _hmode0 = str(p0.get("hourly_usage_mode") or "kg")
                if _hmode0 not in ("nm3", "kg"):
                    _hmode0 = "kg"
                hourly_usage_mode = st.radio(
                    "시간당 사용량 입력",
                    options=["nm3", "kg"],
                    index=0 if _hmode0 == "nm3" else 1,
                    format_func=lambda m: "루베(Nm³/h) → kg/h 환산" if m == "nm3" else "kg/h 직접 입력",
                    horizontal=True,
                    key="pf_hourly_mode",
                )
                _kg_h0 = float(p0.get("hourly_usage_kg", PROFIT_DEFAULTS["hourly_usage_kg"]) or 0)
                _nm3_h0 = p0.get("hourly_usage_nm3")
                if _nm3_h0 is None or float(_nm3_h0 or 0) <= 0:
                    _nm3_h0 = kg_per_h_to_nm3_per_h(_kg_h0, tank_gas)
                u_a, u_b, u_o = st.columns(3)
                if hourly_usage_mode == "nm3":
                    with u_a:
                        hourly_usage_nm3 = st.number_input(
                            "시간당 사용량 (Nm³/h, 루베)",
                            min_value=0,
                            step=1,
                            value=int(round(float(_nm3_h0))),
                            format="%d",
                            key="pf_hourly_nm3",
                            help=f"{tank_gas}: kg/h = Nm³/h ÷ {_nm3pkg:g}",
                        )
                    hourly_usage_kg = nm3_per_h_to_kg_per_h(hourly_usage_nm3, tank_gas)
                    st.session_state["pf_hourly_usage"] = int(round(hourly_usage_kg))
                    u_b.markdown(
                        f"<div style='padding-top:0.2rem;'>"
                        f"<div style='font-size:0.875rem;color:#31333F;margin-bottom:0.25rem;'>시간당 사용량 (kg/h) 환산</div>"
                        f"<div style='font-size:1rem;font-weight:600;color:#0F172A;'>{hourly_usage_kg:,.0f}</div>"
                        f"<div style='font-size:0.75rem;color:#64748B;'>{tank_gas} {float(hourly_usage_nm3):,.0f} Nm³/h ÷ {_nm3pkg:g}</div>"
                        f"</div>",
                        unsafe_allow_html=True,
                    )
                else:
                    with u_b:
                        hourly_usage_kg = st.number_input(
                            "시간당 사용량 (kg/h)",
                            min_value=0,
                            step=1,
                            value=int(round(float(_kg_h0))),
                            format="%d",
                            key="pf_hourly_usage",
                        )
                    hourly_usage_nm3 = kg_per_h_to_nm3_per_h(hourly_usage_kg, tank_gas)
                    st.session_state["pf_hourly_nm3"] = int(round(hourly_usage_nm3))
                    u_a.markdown(
                        f"<div style='padding-top:0.2rem;'>"
                        f"<div style='font-size:0.875rem;color:#31333F;margin-bottom:0.25rem;'>시간당 사용량 (Nm³/h) 환산</div>"
                        f"<div style='font-size:1rem;font-weight:600;color:#0F172A;'>{hourly_usage_nm3:,.0f}</div>"
                        f"<div style='font-size:0.75rem;color:#64748B;'>{tank_gas} {float(hourly_usage_kg):,.0f} kg/h × {_nm3pkg:g}</div>"
                        f"</div>",
                        unsafe_allow_html=True,
                    )
                operating_hours = u_o.number_input(
                    "일 가동시간 (h/일)",
                    min_value=0,
                    max_value=24,
                    step=1,
                    value=int(round(float(p0.get("operating_hours", PROFIT_DEFAULTS["operating_hours"])))),
                    format="%d",
                    key="pf_operating_hours",
                )
                d_days, d_auto = st.columns([1, 2])
                operating_days = d_days.number_input(
                    "월 가동일수 (일/월)",
                    min_value=1,
                    max_value=31,
                    step=1,
                    value=int(round(float(p0.get("operating_days_per_month", PROFIT_DEFAULTS["operating_days_per_month"])))),
                    format="%d",
                    key="pf_operating_days",
                    help="월 사용량 = 일 사용량(시간당×일가동) × 월 가동일수. 예: 주5일≈22일, 연중무휴≈30일",
                )
                _cycle = compute_tank_usage_cycle(
                    tank_kg,
                    hourly_usage_kg,
                    operating_hours,
                    fill_ratio=0.8,
                    days_per_month=operating_days,
                )
                _monthly_est = float(_cycle.get("monthly_kg") or 0)
                auto_monthly_from_cycle = d_auto.checkbox(
                    f"월 평균 공급량에 자동 반영 (일사용량 × {int(operating_days)}일)",
                    value=bool(p0.get("auto_monthly_from_cycle", False)),
                    key="pf_auto_monthly",
                    help="체크 시 아래 「월 평균 공급량」= 일사용량 × 월가동일수. 해제하면 직접 입력합니다.",
                )
                if _cycle.get("ok"):
                    c1, c2, c3, c4 = st.columns(4)
                    c1.markdown(
                        f"<div class='metric-box'><div class='metric-label'>일 사용량</div>"
                        f"<div class='metric-value' style='font-size:18px;'>{_cycle['daily_kg']:,.0f} kg/일</div></div>",
                        unsafe_allow_html=True,
                    )
                    c2.markdown(
                        f"<div class='metric-box'><div class='metric-label'>사용주기</div>"
                        f"<div class='metric-value' style='font-size:18px;color:#2563EB;'>{_cycle['cycle_days']:,.0f} 일</div></div>",
                        unsafe_allow_html=True,
                    )
                    c3.markdown(
                        f"<div class='metric-box'><div class='metric-label'>가동시간 기준</div>"
                        f"<div class='metric-value' style='font-size:18px;'>{_cycle['cycle_hours']:,.0f} h</div></div>",
                        unsafe_allow_html=True,
                    )
                    c4.markdown(
                        f"<div class='metric-box'><div class='metric-label'>월 사용량({int(operating_days)}일)</div>"
                        f"<div class='metric-value' style='font-size:18px;'>{_monthly_est:,.0f} kg</div></div>",
                        unsafe_allow_html=True,
                    )
                    st.caption(
                        f"탱크 {float(tank_kg):,.0f} kg · 충전기준 {_cycle['charge_kg']:,.0f} kg(80%) · "
                        f"월가동 {int(operating_days)}일 · 월충전 약 {_cycle['fills_per_month']:,.0f}회 · {_cycle['message']}"
                    )
                    if auto_monthly_from_cycle:
                        _mu = int(round(_monthly_est))
                        st.session_state["pf_usage"] = _mu
                        st.session_state["pf_usage__comma"] = f"{_mu:,}"
                        st.caption(
                            f"→ 월 평균 공급량 {_mu:,} kg "
                            f"(일 {_cycle['daily_kg']:,.0f} × {int(operating_days)}일) 자동 반영 중"
                        )
                else:
                    st.caption(_cycle.get("message") or "입력값을 확인하세요.")
            i1, i2, i3 = st.columns(3)
            with i1:
                tank_price = profit_int_comma_input(
                    "1. TANK 구입가 (원)", key="pf_tank_price", value=p0["tank_price"]
                )
            with i2:
                if auto_monthly_from_cycle and _cycle.get("ok"):
                    monthly_usage = float(st.session_state.get("pf_usage", round(_monthly_est)))
                    st.markdown(
                        f"<div style='padding-top:0.2rem;'>"
                        f"<div style='font-size:0.875rem;color:#31333F;margin-bottom:0.25rem;'>월 평균 공급량 (kg)</div>"
                        f"<div style='font-size:1rem;font-weight:600;color:#0F172A;'>{monthly_usage:,.0f}</div>"
                        f"<div style='font-size:0.75rem;color:#64748B;'>사용주기 자동반영 (직접입력은 위 체크 해제)</div>"
                        f"</div>",
                        unsafe_allow_html=True,
                    )
                else:
                    monthly_usage = profit_int_comma_input(
                        "월 평균 공급량 (kg)",
                        key="pf_usage",
                        value=p0["monthly_usage_kg"],
                        help="직접 입력. 사용주기에서 자동반영하려면 위 체크박스를 켜세요.",
                    )
            with i3:
                construction = profit_int_comma_input(
                    "3. 공사비용 (원)", key="pf_const", value=p0["construction_cost"]
                )
            v1, v2, v3 = st.columns(3)
            with v1:
                vap_cap = profit_int_comma_input(
                    "2. 기화기 용량 (Nm3/hr)", key="pf_vap_cap", value=p0["vaporizer_capacity"]
                )
            vap_note = v2.text_input("기화기 수량 메모", value=str(p0.get("vaporizer_qty_note", "")), key="pf_vap_note")
            with v3:
                vap_price = profit_int_comma_input(
                    "기화기 구입가 (원)", key="pf_vap_price", value=p0["vaporizer_price"]
                )
            # —— 물류비 계산 (단가 바로 위) ——
            st.markdown("##### ◎ 물류비 계산")
            st.caption(
                "20톤 벌크로리 · 경유 · 통행료 5종  ·  "
                "왕복=탱크용량×80%충전 기준 자동  ·  "
                "((거리km × 유류비/L ÷ 연비) + 통행료) × 왕복 ÷ 월평균공급량 → 「2. 물류비」반영"
            )
            # 경유 시장가(오피넷) — 매월 자동 반영
            force_diesel = st.session_state.pop("pf_diesel_force", False)
            diesel_info = get_diesel_price_monthly(force_refresh=force_diesel)
            month_now = datetime.date.today().strftime("%Y-%m")
            if diesel_info.get("ok"):
                if st.session_state.get("pf_diesel_applied_month") != month_now or force_diesel:
                    st.session_state["pf_lfuel"] = float(diesel_info["price"])
                    st.session_state["pf_diesel_applied_month"] = month_now
            a1, a2 = st.columns(2)
            logi_origin = a1.text_input(
                "출발지 (주소·상호·명칭)",
                value=str(p0.get("logi_origin", PROFIT_DEFAULTS["logi_origin"])),
                key="pf_origin",
                placeholder="예: 신일가스 화성공장 / 경기도 화성시 …",
                help="상호·지점명이 여러 개면 아래에서 선택할 수 있습니다.",
            )
            logi_dest = a2.text_input(
                "도착지 (주소·상호·명칭)",
                value=str(p0.get("logi_dest", "")),
                key="pf_dest",
                placeholder="예: 제이아이금속 / 경북 구미시 …",
                help="상호·지점명이 여러 개면 아래에서 선택할 수 있습니다.",
            )
            _oq = str(logi_origin or "").strip()
            _dq = str(logi_dest or "").strip()
            _o_cands = st.session_state.get("pf_origin_cands") if st.session_state.get("pf_origin_q") == _oq else []
            _d_cands = st.session_state.get("pf_dest_cands") if st.session_state.get("pf_dest_q") == _dq else []
            _o_cands = _o_cands or []
            _d_cands = _d_cands or []
            # 지점이 여러 개면 선택 UI
            if _o_cands or _d_cands:
                p1, p2 = st.columns(2)
                with p1:
                    if len(_o_cands) > 1:
                        st.selectbox(
                            f"출발 지점 선택 ({len(_o_cands)}곳)",
                            options=list(range(len(_o_cands))),
                            format_func=lambda i: _o_cands[i]["label"],
                            key="pf_origin_pick",
                        )
                    elif len(_o_cands) == 1:
                        st.caption(f"출발: {_o_cands[0]['label']}")
                with p2:
                    if len(_d_cands) > 1:
                        st.selectbox(
                            f"도착 지점 선택 ({len(_d_cands)}곳)",
                            options=list(range(len(_d_cands))),
                            format_func=lambda i: _d_cands[i]["label"],
                            key="pf_dest_pick",
                        )
                    elif len(_d_cands) == 1:
                        st.caption(f"도착: {_d_cands[0]['label']}")
            btn_r, btn_f = st.columns(2)
            if btn_r.button("📍 거리·통행료 조회", key="pf_route_btn", type="secondary", width="stretch"):
                with st.spinner("통합검색·거리·통행료 조회 중…"):
                    need_search = (
                        st.session_state.get("pf_origin_q") != _oq
                        or st.session_state.get("pf_dest_q") != _dq
                        or not st.session_state.get("pf_origin_cands")
                        or not st.session_state.get("pf_dest_cands")
                    )
                    if need_search:
                        o_cands = kakao_place_search(_oq)
                        d_cands = kakao_place_search(_dq)
                        st.session_state["pf_origin_cands"] = o_cands
                        st.session_state["pf_dest_cands"] = d_cands
                        st.session_state["pf_origin_q"] = _oq
                        st.session_state["pf_dest_q"] = _dq
                        st.session_state.pop("pf_origin_pick", None)
                        st.session_state.pop("pf_dest_pick", None)
                        if not o_cands or not d_cands:
                            st.session_state["pf_route_info"] = {
                                "ok": False,
                                "message": "출발/도착을 찾지 못했습니다. 주소·상호·명칭을 확인해 주세요.",
                            }
                            st.error(st.session_state["pf_route_info"]["message"])
                        elif len(o_cands) > 1 or len(d_cands) > 1:
                            st.warning("지점이 여러 개입니다. 아래에서 지점을 고른 뒤 다시 「거리·통행료 조회」를 눌러주세요.")
                            st.rerun()
                        else:
                            oi, di = 0, 0
                            route = kakao_route_from_coords(
                                o_cands[oi]["lat"], o_cands[oi]["lon"],
                                d_cands[di]["lat"], d_cands[di]["lon"],
                                o_cands[oi]["label"], d_cands[di]["label"],
                            )
                            st.session_state["pf_route_info"] = route
                            if route.get("ok"):
                                st.session_state["pf_lkm"] = round(float(route["km"]), 1)
                                st.session_state["pf_ltoll"] = float(route.get("toll") or 0)
                                st.success(route.get("message") or f"거리 {route['km']:.1f} km")
                            else:
                                st.error(route.get("message") or "거리 조회 실패")
                    else:
                        o_cands = st.session_state.get("pf_origin_cands") or []
                        d_cands = st.session_state.get("pf_dest_cands") or []
                        if not o_cands or not d_cands:
                            st.error("출발/도착을 찾지 못했습니다. 주소·상호·명칭을 확인해 주세요.")
                        else:
                            oi = int(st.session_state.get("pf_origin_pick", 0) or 0) if len(o_cands) > 1 else 0
                            di = int(st.session_state.get("pf_dest_pick", 0) or 0) if len(d_cands) > 1 else 0
                            oi = max(0, min(oi, len(o_cands) - 1))
                            di = max(0, min(di, len(d_cands) - 1))
                            route = kakao_route_from_coords(
                                o_cands[oi]["lat"], o_cands[oi]["lon"],
                                d_cands[di]["lat"], d_cands[di]["lon"],
                                o_cands[oi]["label"], d_cands[di]["label"],
                            )
                            st.session_state["pf_route_info"] = route
                            if route.get("ok"):
                                st.session_state["pf_lkm"] = round(float(route["km"]), 1)
                                st.session_state["pf_ltoll"] = float(route.get("toll") or 0)
                                st.success(route.get("message") or f"거리 {route['km']:.1f} km")
                            else:
                                st.error(route.get("message") or "거리 조회 실패")
            if btn_f.button("⛽ 경유 시세 새로고침", key="pf_diesel_btn", width="stretch"):
                st.session_state["pf_diesel_force"] = True
                st.rerun()
            route_info = st.session_state.get("pf_route_info") or {}
            if route_info.get("ok"):
                st.caption(
                    f"출발: {route_info.get('origin_label','')} → 도착: {route_info.get('dest_label','')}  ·  "
                    f"{route_info.get('message','')}"
                )
            if diesel_info.get("ok"):
                st.caption(
                    f"경유 시장가 {float(diesel_info['price']):,.2f} 원/L  ·  "
                    f"{diesel_info.get('source','')}  ·  기준일 {diesel_info.get('asof','')}  ·  "
                    f"{month_now} 자동반영"
                )
            else:
                st.caption(diesel_info.get("message") or "경유 시세 조회 실패 — 유류비를 수동 입력하세요.")
            if "pf_lkm" not in st.session_state:
                st.session_state["pf_lkm"] = float(p0.get("logi_km", 70.0))
            if "pf_lfuel" not in st.session_state:
                st.session_state["pf_lfuel"] = float(
                    diesel_info["price"] if diesel_info.get("ok") else p0.get("logi_fuel_price", 1400.0)
                )
            l1, l2, l3 = st.columns(3)
            logi_km = l1.number_input("거리 (km)", min_value=0.0, step=0.1, key="pf_lkm")
            logi_fuel = l2.number_input(
                "유류비 (원/L, 경유)", min_value=0.0, step=1.0, key="pf_lfuel",
            )
            logi_eff = l3.number_input(
                "연비 (km/L, 20톤벌크)", min_value=0.1, step=0.1,
                value=float(p0.get("logi_efficiency", 2.5)), key="pf_leff",
            )
            l4, l5, l6 = st.columns(3)
            if "pf_ltoll" not in st.session_state:
                st.session_state["pf_ltoll"] = float(p0.get("logi_toll", 0.0))
            logi_toll = l4.number_input(
                "통행료 (원, 편도·20톤벌크)", min_value=0.0, step=100.0, key="pf_ltoll",
            )
            # 왕복횟수 = ceil(월평균공급량 ÷ (탱크총용량kg × 80%))
            _rt_info = compute_roundtrips_from_tank(monthly_usage, tank_spec, fill_ratio=0.8)
            logi_rt = float(_rt_info["roundtrips"]) if _rt_info.get("ok") else float(p0.get("logi_roundtrips", 0) or 0)
            st.session_state["pf_lrt"] = logi_rt
            l5.markdown(
                f"<div style='padding-top:0.2rem;'>"
                f"<div style='font-size:0.875rem;color:#31333F;margin-bottom:0.25rem;'>왕복 횟수 (회/월)</div>"
                f"<div style='font-size:1rem;font-weight:600;color:#0F172A;'>{logi_rt:,.0f}</div>"
                f"<div style='font-size:0.75rem;color:#64748B;'>탱크 80% 소모시 충전</div>"
                f"</div>",
                unsafe_allow_html=True,
            )
            # 물류비 공급량 = 프로젝트 「월 평균 공급량」 그대로 (별도 입력 없음)
            logi_kg = float(monthly_usage) if float(monthly_usage or 0) > 0 else 1.0
            st.session_state["pf_lkg"] = logi_kg
            l6.markdown(
                f"<div style='padding-top:0.2rem;'>"
                f"<div style='font-size:0.875rem;color:#31333F;margin-bottom:0.25rem;'>월평균 공급량 (kg)</div>"
                f"<div style='font-size:1rem;font-weight:600;color:#0F172A;'>{logi_kg:,.0f}</div>"
                f"<div style='font-size:0.75rem;color:#64748B;'>프로젝트 월 평균 공급량 연동</div>"
                f"</div>",
                unsafe_allow_html=True,
            )
            logi_calc = compute_logistics_unit_cost(
                logi_km, logi_fuel, logi_eff, logi_toll, logi_rt, logi_kg
            )
            logi_per = int(round(float(logi_calc["per_kg"])))
            # 계산값을 단가 「물류비」위젯에 즉시 반영 (단가 렌더 전에 세팅)
            st.session_state["pf_logi"] = int(logi_per)
            st.caption(_rt_info.get("message") or "")
            st.caption(
                f"계산 물류비 {logi_per:,} 원/kg  ·  "
                f"편도연료 {logi_calc['fuel_one_way']:,.0f}원  ·  "
                f"왕복총비용 {logi_calc['round_trip_cost']:,.0f}원"
            )
            st.markdown("##### ◎ 단가")
            for _uk in ("pf_buy", "pf_logi", "pf_supply", "pf_dep", "pf_rent", "pf_rent_n"):
                if _uk in st.session_state:
                    try:
                        st.session_state[_uk] = int(round(float(st.session_state[_uk])))
                    except Exception:
                        pass
            u1, u2, u3 = st.columns(3)
            with u1:
                purchase_unit = st.number_input(
                    "1. 매입단가 (원/kg)",
                    min_value=0,
                    step=1,
                    value=int(round(float(p0["purchase_unit"]))),
                    format="%d",
                    key="pf_buy",
                )
            with u2:
                logistics_unit = st.number_input(
                    "2. 물류비 (원/kg)",
                    min_value=0,
                    step=1,
                    format="%d",
                    key="pf_logi",
                )
                st.caption(
                    f"적용: ((거리 {float(logi_km):,.0f}km × 유류 {float(logi_fuel):,.0f}원/L ÷ 연비 {float(logi_eff):g}) "
                    f"+ 통행료 {float(logi_toll):,.0f}원) × 왕복 {float(logi_rt):,.0f}회 "
                    f"÷ 월공급 {float(logi_kg):,.0f}kg = **{logi_per:,} 원/kg** → 위 칸에 자동반영"
                )
            with u3:
                supply_unit = st.number_input(
                    "3. 공급단가 (원/kg)",
                    min_value=0,
                    step=1,
                    value=int(round(float(p0["supply_unit"]))),
                    format="%d",
                    key="pf_supply",
                )
            st.markdown("##### ◎ 금융 / 관리 / 임대")
            f1, f2, f3, f4 = st.columns(4)
            interest = f1.number_input(
                "이자율 (예: 0.05=5%)", min_value=0.0, max_value=1.0, step=0.005, format="%.3f",
                value=float(p0["interest_rate"]), key="pf_rate",
            )
            mgmt_rate = f2.number_input(
                "일반관리비 비율 (월매출)", min_value=0.0, max_value=1.0, step=0.005, format="%.3f",
                value=float(p0["mgmt_rate"]), key="pf_mgmt",
            )
            dep_months = f3.number_input(
                "감가상각 개월 (10년=120)",
                min_value=1,
                step=12,
                value=int(round(float(p0["depreciation_months"]))),
                format="%d",
                key="pf_dep",
            )
            rent = f4.number_input(
                "장비 임대료 (원)",
                min_value=0,
                step=10000,
                value=int(round(float(p0["equipment_rent"]))),
                format="%d",
                key="pf_rent",
            )
            rent_count = st.number_input(
                "부가횟수",
                min_value=0,
                step=1,
                value=int(round(float(p0["rent_count"]))),
                format="%d",
                key="pf_rent_n",
            )
            b_save, b_reset = st.columns(2)
            submitted = b_save.button("💾 계산 / 저장", type="primary", width="stretch", key="pf_save_btn")
            reset = b_reset.button("↺ 엑셀 기본값으로 초기화", width="stretch", key="pf_reset_btn")
            if reset:
                st.session_state["profit_inputs"] = dict(PROFIT_DEFAULTS)
                save_profit_inputs(st.session_state["profit_inputs"])
                for k in _pf_keys:
                    st.session_state.pop(k, None)
                st.session_state.pop("pf_route_info", None)
                st.session_state.pop("pf_diesel_applied_month", None)
                st.session_state.pop("pf_diesel_force", None)
                st.rerun()
            if submitted:
                new_p = {
                    "project_name": project_name,
                    "tank_gas": tank_gas,
                    "tank_capacity_mode": tank_capacity_mode,
                    "tank_liters": float(tank_liters),
                    "tank_spec": tank_spec,
                    "hourly_usage_mode": str(hourly_usage_mode),
                    "hourly_usage_kg": float(hourly_usage_kg),
                    "hourly_usage_nm3": float(hourly_usage_nm3),
                    "operating_hours": float(operating_hours),
                    "operating_days_per_month": float(operating_days),
                    "auto_monthly_from_cycle": bool(auto_monthly_from_cycle),
                    "tank_price": tank_price,
                    "monthly_usage_kg": monthly_usage,
                    "vaporizer_capacity": vap_cap,
                    "vaporizer_qty_note": vap_note,
                    "vaporizer_price": vap_price,
                    "construction_cost": construction,
                    "purchase_unit": purchase_unit,
                    "logistics_unit": float(logistics_unit),
                    "supply_unit": supply_unit,
                    "interest_rate": interest,
                    "mgmt_rate": mgmt_rate,
                    "depreciation_months": dep_months,
                    "equipment_rent": rent,
                    "rent_count": rent_count,
                    "logi_km": float(logi_km),
                    "logi_fuel_price": float(logi_fuel),
                    "logi_efficiency": float(logi_eff),
                    "logi_toll": float(logi_toll),
                    "logi_roundtrips": float(logi_rt),
                    "logi_supply_kg": float(logi_kg),
                    "logi_origin": str(logi_origin),
                    "logi_dest": str(logi_dest),
                }
                st.session_state["profit_inputs"] = new_p
                save_profit_inputs(new_p)
                st.success("저장되었습니다. 아래 결과가 갱신됩니다.")
            # 화면 결과도 현재 입력(자동 반영된 물류비 포함) 기준으로 표시
            p = {
                "project_name": project_name,
                "tank_gas": tank_gas,
                "tank_capacity_mode": tank_capacity_mode,
                "tank_liters": float(tank_liters),
                "tank_spec": tank_spec,
                "hourly_usage_mode": str(hourly_usage_mode),
                "hourly_usage_kg": float(hourly_usage_kg),
                "hourly_usage_nm3": float(hourly_usage_nm3),
                "operating_hours": float(operating_hours),
                "operating_days_per_month": float(operating_days),
                "auto_monthly_from_cycle": bool(auto_monthly_from_cycle),
                "tank_price": tank_price,
                "monthly_usage_kg": monthly_usage,
                "vaporizer_capacity": vap_cap,
                "vaporizer_qty_note": vap_note,
                "vaporizer_price": vap_price,
                "construction_cost": construction,
                "purchase_unit": purchase_unit,
                "logistics_unit": float(logistics_unit),
                "supply_unit": supply_unit,
                "interest_rate": interest,
                "mgmt_rate": mgmt_rate,
                "depreciation_months": dep_months,
                "equipment_rent": rent,
                "rent_count": rent_count,
                "logi_km": float(logi_km),
                "logi_fuel_price": float(logi_fuel),
                "logi_efficiency": float(logi_eff),
                "logi_toll": float(logi_toll),
                "logi_roundtrips": float(logi_rt),
                "logi_supply_kg": float(logi_kg),
                "logi_origin": str(logi_origin),
                "logi_dest": str(logi_dest),
            }
            st.session_state["profit_inputs"] = p
            r = compute_profitability(p)
            st.markdown("---")
            st.markdown(
                f"<div class='sub-header dashboard-tab-panel-head'>◆ [{html.escape(str(p.get('project_name') or '프로젝트'))}] 투자대비 수익성 분석 보고</div>",
                unsafe_allow_html=True,
            )
            st.caption(
                f"TANK: {p.get('tank_gas','')} {float(p.get('tank_liters') or 0):,.0f} L → "
                f"{parse_tank_capacity_kg(p.get('tank_spec')):,.0f} kg · "
                f"기화기 {p.get('vaporizer_capacity',0):,.0f} Nm3/hr {p.get('vaporizer_qty_note','')} · "
                f"년 사용량(자동) {r['yearly_usage']:,.0f} kg"
            )
            m1, m2, m3, m4 = st.columns(4)
            m1.markdown(
                f"<div class='metric-box'><div class='metric-label'>합계 투자액 (C9+C16+C18)</div>"
                f"<div class='metric-value'>{r['total_invest']:,.0f} 원</div></div>",
                unsafe_allow_html=True,
            )
            m2.markdown(
                f"<div class='metric-box'><div class='metric-label'>매출이익 (원/kg)</div>"
                f"<div class='metric-value'>{r['margin_kg']:,.1f} 원/kg</div></div>",
                unsafe_allow_html=True,
            )
            m3.markdown(
                f"<div class='metric-box'><div class='metric-label'>월평균 이익금</div>"
                f"<div class='metric-value' style='color:{'#059669' if r['monthly_profit']>=0 else '#E11D48'};'>"
                f"{r['monthly_profit']:,.0f} 원/월</div></div>",
                unsafe_allow_html=True,
            )
            m4.markdown(
                f"<div class='metric-box'><div class='metric-label'>최근 3개월 매출 실이익</div>"
                f"<div class='metric-value'>{r['three_month']:,.0f} 원</div></div>",
                unsafe_allow_html=True,
            )
            left, right = st.columns(2)
            def _pf_i(v):
                try:
                    return f"{int(round(float(v or 0))):,}"
                except Exception:
                    return "0"
            with left:
                st.markdown("**◎ 단가 · 투자 요약**")
                summary_df = pd.DataFrame(
                    [
                        {"항목": "TANK 구입가", "값": _pf_i(p["tank_price"]), "단위": "원"},
                        {"항목": "기화기 구입가", "값": _pf_i(p["vaporizer_price"]), "단위": "원"},
                        {"항목": "공사비용", "값": _pf_i(p["construction_cost"]), "단위": "원"},
                        {"항목": "합계 금액", "값": _pf_i(r["total_invest"]), "단위": "원"},
                        {"항목": "년 사용량", "값": _pf_i(r["yearly_usage"]), "단위": "kg"},
                        {"항목": "월 평균 공급량", "값": _pf_i(p["monthly_usage_kg"]), "단위": "kg"},
                        {"항목": "매입단가", "값": _pf_i(p["purchase_unit"]), "단위": "원/kg"},
                        {"항목": "물류비", "값": _pf_i(p["logistics_unit"]), "단위": "원/kg"},
                        {"항목": "공급단가", "값": _pf_i(p["supply_unit"]), "단위": "원/kg"},
                        {"항목": "매출이익", "값": _pf_i(r["margin_kg"]), "단위": "원/kg"},
                        {"항목": "물류비 계산(P18)", "값": _pf_i(r["logi_per_kg"]), "단위": "원/kg"},
                    ]
                )
                st.dataframe(summary_df, hide_index=True, width="stretch", height=420)
            with right:
                st.markdown("**◎ 사용량 대비 영업이익 (월)**")
                result_df = pd.DataFrame(
                    [
                        {"항목": "월평균 매출이익", "계산": "월사용량 × 매출이익", "값": _pf_i(r["monthly_gross"]), "단위": "원/월"},
                        {"항목": "장비 감가상각", "계산": f"투자합계 ÷ {p['depreciation_months']:.0f}", "값": _pf_i(r["depreciation"]), "단위": "원/월"},
                        {"항목": "금융비", "계산": "원금 × 이자율 ÷ 12", "값": _pf_i(r["finance"]), "단위": "원/월"},
                        {"항목": "월 매출", "계산": "월사용량 × 공급단가", "값": _pf_i(r["monthly_sales"]), "단위": "원/월"},
                        {"항목": "일반관리비", "계산": f"월매출 × {p['mgmt_rate']*100:.1f}%", "값": _pf_i(r["mgmt"]), "단위": "원/월"},
                        {"항목": "투자비용(상각+금융)", "계산": "감가상각 + 금융비", "값": _pf_i(r["invest_cost"]), "단위": "원/월"},
                        {"항목": "월평균 이익금", "계산": "매출이익 − 투자비용 − 관리비", "값": _pf_i(r["monthly_profit"]), "단위": "원/월"},
                        {"항목": "최근 3개월 실이익", "계산": "월이익×3 + 임대료×횟수", "값": _pf_i(r["three_month"]), "단위": "원"},
                    ]
                )
                st.dataframe(result_df, hide_index=True, width="stretch", height=420)
            st.info(
                "적용 함수: `년사용량=월×12` · `합계=탱크+기화기+공사` · `매출이익=공급−(매입+물류)` · "
                "`관리비=월매출×14.5%` · `감가=투자÷120` · `금융=원금×이자÷12` · "
                "`월이익=매출이익−(감가+금융)−관리비` · `3개월=월이익×3+(임대×횟수)` · "
                "`물류원/kg=(KM×유류비/연비+통행료)×왕복÷KG`"
            )
            # Tab9 전용 — 스크린샷형 수익성 보고서 엑셀 (동일 입력이면 캐시 재사용)
            _route_for_xlsx = st.session_state.get("pf_route_info") or {}
            _diesel_for_xlsx = diesel_info if isinstance(diesel_info, dict) else {}
            try:
                _profit_xlsx = _cached_profitability_report_excel(
                    json.dumps(p, ensure_ascii=False, sort_keys=True, default=str),
                    json.dumps(r, ensure_ascii=False, sort_keys=True, default=str),
                    json.dumps(_route_for_xlsx, ensure_ascii=False, sort_keys=True, default=str),
                    json.dumps(_diesel_for_xlsx, ensure_ascii=False, sort_keys=True, default=str),
                )
                st.download_button(
                    "📥 수익성 분석 보고서 엑셀 내보내기",
                    data=_profit_xlsx,
                    file_name=f"수익성분석_{str(p.get('project_name') or '보고서')}_{datetime.date.today().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                    key="pf_report_xlsx_btn",
                    help="스크린샷과 같은 보고서 형태. 거리·통행료·경유시세 설명은 작은 글씨로 포함됩니다.",
                )
            except Exception as _xlsx_err:
                st.warning(f"보고서 엑셀 생성 실패: {_xlsx_err}")

    with tab9:
        _defer_tab9 = _dash_should_defer_light_tab(8)
        if _defer_tab9:
            _dash_defer_light_tab_stub("📈 수익성 분석", 8)
        elif not _defer_tab9:
            def _dash_body_8():
                _render_profitability_analysis_tab(latest_update_str)
            _dash_mount_tab_paint(8, _dash_body_8)

    if _DASH_CLOUD_TABS:
        with tab10:
            # 업무일지 — 로컬·Cloud 공통 (8501 통합)
            try:
                if _dash_should_defer_heavy_tab(_DASH_TAB_WORKLOG):
                    _dash_defer_heavy_stub(
                        "📝 일일업무일지",
                        _DASH_TAB_WORKLOG,
                        "_dash_bak_worklog",
                        _DASH_WL_STATE_PREFIXES,
                    )
                else:
                    _dash_restore_session_keys("_dash_bak_worklog")

                    import worklog_tab as _worklog_tab

                    _wl_path = getattr(_worklog_tab, "__file__", None) or ""
                    _wl_mtime = os.path.getmtime(_wl_path) if _wl_path and os.path.exists(_wl_path) else 0
                    if "_wl_mod_mtime" not in st.session_state:
                        st.session_state["_wl_mod_mtime"] = _wl_mtime
                    elif st.session_state.get("_wl_mod_mtime") != _wl_mtime:
                        _worklog_tab = importlib.reload(_worklog_tab)
                        st.session_state["_wl_mod_mtime"] = _wl_mtime
                        sys.modules["worklog_tab"] = _worklog_tab
                    _worklog_tab.render_worklog_tab(latest_update_str)
                    _dash_backup_session_keys(
                        "_dash_bak_worklog",
                        _DASH_WL_STATE_PREFIXES,
                    )
            except ModuleNotFoundError:
                st.error(
                    "일일업무일지 모듈(`worklog_tab.py`)을 찾을 수 없습니다. "
                    "배포 파일에 포함되었는지 확인해 주세요."
                )
                st.info("다른 탭은 정상 이용 가능합니다.")
            except Exception as _wl_err:
                if is_touch_ui():
                    st.error("일일업무일지 탭을 표시하지 못했습니다. 잠시 후 새로고침해 주세요.")
                    st.info("다른 탭은 정상 이용 가능합니다.")
                else:
                    st.error(f"일일업무일지 탭 오류: {_wl_err}")
                    st.info("다른 탭은 정상 이용 가능합니다.")
        _tab_market = tab11
        _tab_letter = tab12
        _tab_market_idx = _DASH_TAB_MARKET
    else:
        # 하위 호환 분기(현재 _dash_cloud_merged_tabs=True 로 미사용)
        _tab_market = tab10
        _tab_letter = None
        _tab_market_idx = _DASH_TAB_MARKET_LOCAL

    with _tab_market:
        # 시장조사 탭 전용 — 다른 탭과 공유 상태/헬퍼를 쓰지 않음.
        try:
            if _dash_should_defer_heavy_tab(_tab_market_idx):
                _dash_defer_heavy_stub(
                    "🔎 시장조사",
                    _tab_market_idx,
                    "_dash_bak_market",
                    _DASH_MR_STATE_PREFIXES,
                )
            else:
                _dash_restore_session_keys("_dash_bak_market")

                import market_research_tab as _mr_tab

                _mr_path = getattr(_mr_tab, "__file__", None) or ""
                _mr_mtime = os.path.getmtime(_mr_path) if _mr_path and os.path.exists(_mr_path) else 0
                if "_mr_mod_mtime" not in st.session_state:
                    st.session_state["_mr_mod_mtime"] = _mr_mtime
                elif st.session_state.get("_mr_mod_mtime") != _mr_mtime:
                    _mr_tab = importlib.reload(_mr_tab)
                    st.session_state["_mr_mod_mtime"] = _mr_mtime
                    sys.modules["market_research_tab"] = _mr_tab
                _mr_tab.render_market_research_tab(latest_update_str)
                _dash_backup_session_keys("_dash_bak_market", _DASH_MR_STATE_PREFIXES)
        except ModuleNotFoundError:
            st.error(
                "시장조사 모듈(`market_research_tab.py`)을 찾을 수 없습니다. "
                "배포 파일에 포함되었는지 확인해 주세요."
            )
            st.info("다른 탭은 정상 이용 가능합니다.")
        except Exception as _mr_err:
            st.error(f"시장조사 탭 오류: {_mr_err}")
            st.info("다른 탭은 정상 이용 가능합니다. 새로고침 후에도 같으면 관리자에게 오류 문구를 보내 주세요.")

    if _tab_letter is not None:
        with _tab_letter:
            # 공문 — 로컬·Cloud 공통 (8501 통합)
            try:
                if _dash_should_defer_heavy_tab(_DASH_TAB_LETTER):
                    _dash_defer_heavy_stub(
                        "📨 메일",
                        _DASH_TAB_LETTER,
                        "_dash_bak_letter",
                        _DASH_PI_STATE_PREFIXES,
                    )
                else:
                    _dash_restore_session_keys("_dash_bak_letter")

                    import price_increase_tab as _pi_tab

                    _pi_path = getattr(_pi_tab, "__file__", None) or ""
                    _pi_mtime = os.path.getmtime(_pi_path) if _pi_path and os.path.exists(_pi_path) else 0
                    # 세션이 아니라 모듈 적재 시각 기준 — 새로고침만 하면 예전 공문 코드가 남는 문제 방지
                    if getattr(_pi_tab, "_src_mtime", None) != _pi_mtime:
                        _pi_tab = importlib.reload(_pi_tab)
                        _pi_tab._src_mtime = _pi_mtime
                        sys.modules["price_increase_tab"] = _pi_tab
                    st.session_state["_pi_mod_mtime"] = _pi_mtime
                    _pi_df = full_df if isinstance(full_df, pd.DataFrame) else pd.DataFrame()
                    _pi_tab.render_price_increase_tab(_pi_df, latest_update_str=latest_update_str)
                    _dash_backup_session_keys("_dash_bak_letter", _DASH_PI_STATE_PREFIXES)
            except ModuleNotFoundError:
                st.error(
                    "공문 모듈(`price_increase_tab.py`)을 찾을 수 없습니다. "
                    "배포 파일에 포함되었는지 확인해 주세요."
                )
                st.info("다른 탭은 정상 이용 가능합니다.")
            except Exception as _pi_err:
                st.error(f"메일 탭 오류: {_pi_err}")
                st.info("다른 탭은 정상 이용 가능합니다.")

        with tab13:
            if _dash_skip_inactive_on_filter(12):
                _dash_inactive_tab_keep(12)
            else:
                try:
                    import google_calendar_tab as _gc_tab

                    if not is_touch_ui() and not _is_streamlit_cloud():
                        import visit_calendar_tab as _vc_tab

                        _gc_path = getattr(_gc_tab, "__file__", None) or ""
                        _gc_mtime = os.path.getmtime(_gc_path) if _gc_path and os.path.exists(_gc_path) else 0
                        if getattr(_gc_tab, "_GC_LOADED_MTIME", None) != _gc_mtime:
                            _gc_tab = importlib.reload(_gc_tab)
                            sys.modules["google_calendar_tab"] = _gc_tab
                        st.session_state["_gc_mod_mtime"] = _gc_mtime
                        _vc_path = getattr(_vc_tab, "__file__", None) or ""
                        _vc_mtime = os.path.getmtime(_vc_path) if _vc_path and os.path.exists(_vc_path) else 0
                        if "_vc_mod_mtime" not in st.session_state:
                            st.session_state["_vc_mod_mtime"] = _vc_mtime
                        elif st.session_state.get("_vc_mod_mtime") != _vc_mtime:
                            _vc_tab = importlib.reload(_vc_tab)
                            st.session_state["_vc_mod_mtime"] = _vc_mtime
                            sys.modules["visit_calendar_tab"] = _vc_tab
                    _gc_df = full_df if isinstance(full_df, pd.DataFrame) else pd.DataFrame()
                    _gc_tab.render_google_calendar_tab(
                        _gc_df, latest_update_str=latest_update_str
                    )
                except ModuleNotFoundError:
                    st.error(
                        "구글캘린더 모듈(`google_calendar_tab.py`)을 찾을 수 없습니다. "
                        "배포 파일에 포함되었는지 확인해 주세요."
                    )
                    st.info("다른 탭은 정상 이용 가능합니다.")
                except Exception as _gc_err:
                    st.error(f"구글캘린더 탭 오류: {_gc_err}")
                    st.info("다른 탭은 정상 이용 가능합니다.")

    if tab_biz is not None:
        with tab_biz:
            if _dash_skip_inactive_on_filter(14):
                _dash_inactive_tab_keep(14)
            else:
                try:
                    import biz_plan_tab as _bp_tab

                    _bp_path = getattr(_bp_tab, "__file__", None) or ""
                    _bp_mtime = os.path.getmtime(_bp_path) if _bp_path and os.path.exists(_bp_path) else 0
                    if getattr(_bp_tab, "_src_mtime", None) != _bp_mtime:
                        _bp_tab = importlib.reload(_bp_tab)
                        _bp_tab._src_mtime = _bp_mtime
                        sys.modules["biz_plan_tab"] = _bp_tab
                    _bp_df = full_df if isinstance(full_df, pd.DataFrame) else pd.DataFrame()
                    _bp_tab.render_biz_plan_tab(_bp_df)
                except Exception as _bp_err:
                    st.error(f"분기 사업분석 탭 오류: {_bp_err}")

    if tab_quote is not None:
        with tab_quote:
            if _dash_skip_inactive_on_filter(13):
                _dash_inactive_tab_keep(13)
            else:
                try:
                    import quote_tab as _qt_tab

                    _qt_path = getattr(_qt_tab, "__file__", None) or ""
                    _qt_mtime = os.path.getmtime(_qt_path) if _qt_path and os.path.exists(_qt_path) else 0
                    if getattr(_qt_tab, "_src_mtime", None) != _qt_mtime:
                        _qt_tab = importlib.reload(_qt_tab)
                        _qt_tab._src_mtime = _qt_mtime
                        sys.modules["quote_tab"] = _qt_tab
                    _qt_df = full_df if isinstance(full_df, pd.DataFrame) else pd.DataFrame()
                    _qt_tab.render_quote_tab(_qt_df)
                except Exception as _qt_err:
                    st.error(f"견적서 탭 오류: {_qt_err}")

    if tab_proposal is not None:
        with tab_proposal:
            if _dash_skip_inactive_on_filter(15):
                _dash_inactive_tab_keep(15)
            else:
                try:
                    import biz_proposal_tab as _bpr_tab

                    _bpr_path = getattr(_bpr_tab, "__file__", None) or ""
                    _bpr_mtime = os.path.getmtime(_bpr_path) if _bpr_path and os.path.exists(_bpr_path) else 0
                    if getattr(_bpr_tab, "_src_mtime", None) != _bpr_mtime:
                        _bpr_tab = importlib.reload(_bpr_tab)
                        _bpr_tab._src_mtime = _bpr_mtime
                        sys.modules["biz_proposal_tab"] = _bpr_tab
                    _bpr_tab.render_biz_proposal_tab(full_df if isinstance(full_df, pd.DataFrame) else pd.DataFrame())
                except Exception as _bpr_err:
                    st.error(f"사업계획서 탭 오류: {_bpr_err}")

    _dash_inject_filter_select_script_for_run()
    # 로컬·Cloud 공통: fragment/탭 전환·heavy 로드 후 고정바 1회 재동기화
    _dash_inject_sticky_resync_script(
        force=not bool(st.session_state.get("_dash_filter_changed_flag"))
    )
    st.session_state["_dash_full_tabs_once"] = True


_dash_tab_memory_fragment()
_dash_filter_and_tabs_fragment()
_dash_install_tab_opener()


# Cloud: 시드 캐시로 먼저 그리고, Drive는 백그라운드 fragment에서만 확인
if _is_streamlit_cloud() and st.session_state.get("_drive_deferred_sync_pending"):
    _dash_cloud_drive_followup_fragment()


# 첫 렌더(로그인·기본 로딩) 후 지도(tab5)를 뒤에서 1회 자동 활성화 — 로컬·Cloud·iPad 공통.
# 사용자가 「지도 새로고침/조회」를 누르지 않아도, 다른 작업 중 백그라운드에서 거래처
# 지오코딩을 미리 수행해 둔다(좌표는 디스크 캐시에 저장 → 이후 즉시 로드).
# 첫 페인트는 방해하지 않도록 arming(1 tick) 후 다음 tick에 1회만 활성화.
@st.fragment(run_every=datetime.timedelta(seconds=2))
def _dash_map_autowarm_fragment() -> None:
    # iPad(터치)에서는 지도 자동 활성화를 건너뛴다: 지도 렌더·거래처 지오코딩이 무거워
    # 로그인/첫 로딩이 길어지는 원인. iPad는 예전처럼 「지도 새로고침/조회」 버튼으로만 로드.
    # 맥 데스크톱·Cloud(데스크톱)는 is_touch_ui()=False 라 기존 동작 그대로(로직·레이아웃 불변).
    if is_touch_ui():
        st.session_state["_dash_map_autowarm_done"] = True
        return
    # Cloud 시작 직후 전 거래처 지오코딩+rerun 은 화면이 멈춘 것처럼 보임. 로컬은 기존 유지.
    if _is_streamlit_cloud():
        st.session_state["_dash_map_autowarm_done"] = True
        return
    if st.session_state.get("show_map"):
        st.session_state["_dash_map_autowarm_done"] = True
    if st.session_state.get("_dash_map_autowarm_done"):
        return
    if not st.session_state.get("_dash_map_autowarm_armed"):
        st.session_state["_dash_map_autowarm_armed"] = True
        return
    st.session_state["show_map"] = True
    st.session_state["map_force_rebuild"] = True
    st.session_state["_dash_map_autowarm_done"] = True
    st.rerun()


if not st.session_state.get("_dash_map_autowarm_done"):
    _dash_map_autowarm_fragment()
