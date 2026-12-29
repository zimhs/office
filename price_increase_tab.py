"""단가인상 공문 탭 — 거래처·메일·품목단가·공문작성·발송.

다른 탭과 공유 상태를 바꾸지 않음. sales_df / address는 인자로만 받음.
"""
from __future__ import annotations

import html as html_lib
import io
import json
import os
import re
import smtplib
import time
import unicodedata
import ssl
from copy import copy
from datetime import date, datetime, timedelta
from email.header import Header
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import formataddr
from typing import Any, Optional
from urllib.parse import quote
import sys

import pandas as pd
import streamlit as st

from dev_mode import dev_caption

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
except Exception:  # pragma: no cover
    Workbook = None  # type: ignore
    load_workbook = None  # type: ignore
    PatternFill = None  # type: ignore

PI_DIR = os.path.join("uploaded_cache", "price_increase")
PI_MAIL_CSV = os.path.join(PI_DIR, "mail_contacts.csv")
PI_SMTP_LOCAL = os.path.join(PI_DIR, "smtp_local.toml")
PI_TEMPLATE = os.path.join(PI_DIR, "공문양식.xlsx")
PI_DRAFTS = os.path.join(PI_DIR, "drafts")
PI_SENT_LOG = os.path.join(PI_DRAFTS, "sent_log.jsonl")
PI_HOLD_MAIL = os.path.join(PI_DRAFTS, "hold_mail.json")
PI_HOLD_FILES = os.path.join(PI_DRAFTS, "hold_files")
PI_COMPOSE_LIVE = os.path.join(PI_DRAFTS, "compose_live.json")
PI_UI_BUILD = "2026-09-14 · 단가표안정"
PI_FONTS_DIR = os.path.join(PI_DIR, "fonts")
PI_MAIL_CARD = os.path.join(PI_FONTS_DIR, "mail_card.png")
PI_MAIL_CARD_CID = "sinilgas-card@sigas"
PI_MAIL_CARD_SRC_W, PI_MAIL_CARD_SRC_H = 642, 334
PI_MAIL_CARD_DISP_W = 240
PI_MAIL_LOGO = os.path.join(PI_FONTS_DIR, "mail_logo.png")
PI_MAIL_LOGO_CID = "sinilgas-logo@sigas"
PI_MAIL_LOGO_SRC_W, PI_MAIL_LOGO_SRC_H = 532, 172
PI_MAIL_LOGO_DISP_W = 260
_KR_FONT_CANDIDATES = (
    os.path.join(PI_FONTS_DIR, "NotoSansKR-Regular.ttf"),
    os.path.join(PI_FONTS_DIR, "NanumGothic.ttf"),
    os.path.join(PI_FONTS_DIR, "wqy-microhei.ttf"),
    # macOS
    "/System/Library/Fonts/Supplemental/AppleGothic.ttf",
    "/Library/Fonts/AppleGothic.ttf",
    "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
    "/System/Library/Fonts/AppleSDGothicNeo.ttc",
    "/Library/Fonts/NanumGothic.ttf",
    "/Library/Fonts/NanumGothicBold.ttf",
    os.path.expanduser("~/Library/Fonts/NanumGothic.ttf"),
    os.path.expanduser("~/Library/Fonts/NotoSansKR-Regular.ttf"),
    os.path.expanduser("~/Library/Fonts/AppleGothic.ttf"),
    # Linux
    "/usr/share/fonts/truetype/noto/NotoSansKR-Regular.ttf",
    "/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
    "/usr/share/fonts/truetype/nanum/NanumBarunGothic.ttf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
)

# 기본 공문 후보 (캐시 원본 우선)
_TEMPLATE_CANDIDATES = (
    os.path.join(PI_DIR, "탄산단가인상공문.xlsx"),
    os.path.join("uploaded_cache", "price_increase", "탄산단가인상공문.xlsx"),
    "탄산단가인상공문.xlsx",
    os.path.expanduser("~/Desktop/탄산단가인상공문.xlsx"),
    os.path.expanduser("~/Desktop/업무/탄산단가인상공문.xlsx"),
    os.path.expanduser("~/Desktop/dashboard/탄산단가인상공문.xlsx"),
)

_NOISE_ITEM = re.compile(
    r"입금|이월|단가차액|잔액정리|기화기|공사|작업비|임대|운반비|회수|보증|수수료|운임",
    re.I,
)
_EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")


def _ensure_dirs() -> None:
    os.makedirs(PI_DIR, exist_ok=True)
    os.makedirs(PI_DRAFTS, exist_ok=True)


def _pi_is_streamlit_cloud() -> bool:
    env = (os.environ.get("STREAMLIT_RUNTIME_ENVIRONMENT") or "").strip().lower()
    if env in ("cloud", "streamlit_cloud"):
        return True
    try:
        if os.path.isfile("/home/appuser/.streamlit/secrets.toml"):
            # Streamlit Cloud 이미지에서 흔한 경로 (로컬 Mac은 아님)
            if not sys.platform.startswith("darwin"):
                return "STREAMLIT_SHARING" in os.environ or "STREAMLIT_CLOUD" in os.environ
    except Exception:
        pass
    return bool(os.environ.get("STREAMLIT_CLOUD") or os.environ.get("STREAMLIT_SHARING"))


def _parse_simple_toml_flat(text: str) -> dict[str, str]:
    """평면 key = \"value\" 만 파싱 (smtp_local.toml용)."""
    out: dict[str, str] = {}
    for raw in (text or "").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or line.startswith("["):
            continue
        if "=" not in line:
            continue
        k, v = line.split("=", 1)
        key = k.strip()
        val = v.strip()
        if len(val) >= 2 and val[0] == val[-1] and val[0] in ("'", '"'):
            val = val[1:-1]
        out[key] = val
    return out


def load_local_smtp() -> dict[str, str]:
    """로컬 Mac 전용 SMTP 저장본 (secrets.toml 없이도 연동)."""
    path = PI_SMTP_LOCAL
    if not os.path.isfile(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            return _parse_simple_toml_flat(f.read())
    except Exception:
        return {}


def save_local_smtp(
    *,
    user: str,
    password: str,
    provider: str = "daum",
    from_name: str = "신일가스",
    ssl_verify: str = "0",
) -> str:
    """smtp_local.toml 저장. 반환: 저장 경로."""
    _ensure_dirs()
    user = str(user or "").replace("\xa0", "").replace("\u200b", "").strip()
    password = (
        str(password or "")
        .replace("\xa0", "")
        .replace("\u200b", "")
        .replace(" ", "")
        .strip()
    )
    provider = (provider or "daum").strip().lower() or "daum"
    from_name = str(from_name or "신일가스").strip() or "신일가스"
    ssl_verify = "0" if str(ssl_verify).strip() in ("0", "false", "no", "off") else "1"
    body = (
        "# 로컬 공문 SMTP (git 무시 · 비밀번호 포함 — 공유 금지)\n"
        f'smtp_provider = "{provider}"\n'
        f'smtp_user = "{user}"\n'
        f'smtp_password = "{password}"\n'
        f'smtp_from_name = "{from_name}"\n'
        f'smtp_ssl_verify = "{ssl_verify}"\n'
    )
    with open(PI_SMTP_LOCAL, "w", encoding="utf-8") as f:
        f.write(body)
    # Streamlit secrets에도 맞춰 두면 재시작 후 st.secrets 경로도 동작
    try:
        _upsert_streamlit_secrets_smtp(
            user=user,
            password=password,
            provider=provider,
            from_name=from_name,
            ssl_verify=ssl_verify,
        )
    except Exception:
        pass
    return PI_SMTP_LOCAL


def _upsert_streamlit_secrets_smtp(
    *,
    user: str,
    password: str,
    provider: str,
    from_name: str,
    ssl_verify: str,
) -> None:
    secrets_path = os.path.join(".streamlit", "secrets.toml")
    os.makedirs(".streamlit", exist_ok=True)
    existing = ""
    if os.path.isfile(secrets_path):
        with open(secrets_path, "r", encoding="utf-8") as f:
            existing = f.read()
    flat = _parse_simple_toml_flat(existing)
    # 기존 비SMTP 키 유지: 원본에서 SMTP 관련 줄만 교체/추가
    smtp_keys = {
        "smtp_provider",
        "smtp_host",
        "smtp_port",
        "smtp_user",
        "smtp_password",
        "smtp_from_name",
        "smtp_ssl_verify",
        "smtp_from",
        "smtp_ssl",
    }
    lines_out: list[str] = []
    for raw in existing.splitlines():
        s = raw.strip()
        if s and not s.startswith("#") and "=" in s and not s.startswith("["):
            k = s.split("=", 1)[0].strip()
            if k in smtp_keys:
                continue
        lines_out.append(raw)
    # 끝에 평면 SMTP 블록 추가
    while lines_out and lines_out[-1].strip() == "":
        lines_out.pop()
    if lines_out and lines_out[-1].strip():
        lines_out.append("")
    host = {
        "daum": "smtp.daum.net",
        "kakao": "smtp.daum.net",
        "naver": "smtp.naver.com",
        "gmail": "smtp.gmail.com",
    }.get(provider, "smtp.daum.net")
    lines_out.extend(
        [
            "# --- 공문 SMTP (로컬 저장) ---",
            f'smtp_provider = "{provider}"',
            f'smtp_host = "{host}"',
            "smtp_port = 465",
            f'smtp_user = "{user}"',
            f'smtp_password = "{password}"',
            f'smtp_from_name = "{from_name}"',
            f'smtp_ssl_verify = "{ssl_verify}"',
            "",
        ]
    )
    with open(secrets_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines_out))
    _ = flat  # keep parse for future merge needs


def _local_smtp_get(*keys: str) -> str:
    data = load_local_smtp()
    if not data:
        return ""
    for k in keys:
        if not k:
            continue
        v = str(data.get(k) or "").strip()
        if v:
            return v
        low = str(k).strip().lower()
        # SMTP_USER → smtp_user
        if low.startswith("smtp_") or low in (
            "mail_user",
            "mail_password",
            "mail_app_password",
            "daum_mail_id",
            "daum_mail_password",
        ):
            aliases = {
                "smtp_user": ("smtp_user", "mail_user", "daum_mail_id"),
                "SMTP_USER": ("smtp_user",),
                "mail_user": ("smtp_user", "mail_user"),
                "daum_mail_id": ("smtp_user", "daum_mail_id"),
                "smtp_password": ("smtp_password", "mail_password", "mail_app_password", "daum_mail_password"),
                "SMTP_PASSWORD": ("smtp_password",),
                "mail_password": ("smtp_password", "mail_password"),
                "mail_app_password": ("smtp_password", "mail_app_password"),
                "daum_mail_password": ("smtp_password", "daum_mail_password"),
                "smtp_provider": ("smtp_provider",),
                "SMTP_PROVIDER": ("smtp_provider",),
                "smtp_host": ("smtp_host",),
                "SMTP_HOST": ("smtp_host",),
                "smtp_port": ("smtp_port",),
                "SMTP_PORT": ("smtp_port",),
                "smtp_from": ("smtp_from",),
                "SMTP_FROM": ("smtp_from",),
                "smtp_from_name": ("smtp_from_name",),
                "SMTP_FROM_NAME": ("smtp_from_name",),
                "smtp_ssl": ("smtp_ssl",),
                "SMTP_SSL": ("smtp_ssl",),
                "smtp_ssl_verify": ("smtp_ssl_verify",),
                "SMTP_SSL_VERIFY": ("smtp_ssl_verify",),
            }
            for alt in aliases.get(k, ()):
                vv = str(data.get(alt) or "").strip()
                if vv:
                    return vv
    return ""


def _pi_rerun(*, full: bool = False) -> None:
    """버튼·저장 후 갱신. 기본은 공문 fragment만(전체 앱 로딩 생략).

    dialog 닫기 등 앱 전역 상태가 필요할 때만 full=True.
    """
    if full:
        st.rerun(scope="app")
    try:
        st.rerun(scope="fragment")
    except TypeError:
        st.rerun()


def _secret_get(*keys: str) -> str:
    """secrets.toml / Cloud secrets / env / 로컬 smtp_local.toml 조회.

    평면 키(`smtp_user`)와 중첩(`[smtp].user`, `[mail].password`) 모두 지원.
    """
    nested_sections = ("smtp", "mail", "email", "daum", "gmail")

    def _from_mapping(obj: Any, key: str) -> str:
        if obj is None:
            return ""
        try:
            if hasattr(obj, "get"):
                v = obj.get(key)
            else:
                v = obj[key]
        except Exception:
            v = None
        if v is None:
            return ""
        # nested section object — not a leaf value
        if hasattr(v, "get") and not isinstance(v, (str, bytes, int, float, bool)):
            return ""
        s = str(v).strip()
        return s

    try:
        secrets = getattr(st, "secrets", None)
    except Exception:
        secrets = None
    if secrets is not None:
        for k in keys:
            got = _from_mapping(secrets, k)
            if got:
                return got
            # smtp_user → section smtp, key user
            low = str(k or "").strip().lower()
            for sec in nested_sections:
                prefix = f"{sec}_"
                if low.startswith(prefix) and len(low) > len(prefix):
                    leaf = low[len(prefix) :]
                    try:
                        section = secrets.get(sec) if hasattr(secrets, "get") else secrets[sec]
                    except Exception:
                        section = None
                    got = _from_mapping(section, leaf)
                    if got:
                        return got
                    # aliases inside section
                    for alt in (leaf, "user", "username", "id", "password", "pass", "app_password"):
                        if alt == leaf:
                            continue
                        if leaf in ("user", "username", "id") and alt in ("user", "username", "id"):
                            got = _from_mapping(section, alt)
                            if got:
                                return got
                        if leaf in ("password", "pass", "app_password") and alt in (
                            "password",
                            "pass",
                            "app_password",
                        ):
                            got = _from_mapping(section, alt)
                            if got:
                                return got
            # bare leaf inside [smtp]: user / password
            if low in ("user", "username", "password", "host", "port", "from", "from_name", "provider"):
                for sec in nested_sections:
                    try:
                        section = secrets.get(sec) if hasattr(secrets, "get") else secrets[sec]
                    except Exception:
                        section = None
                    got = _from_mapping(section, low)
                    if got:
                        return got
    for k in keys:
        v = (os.environ.get(k) or "").strip()
        if v:
            return v
    # 로컬 저장본 (Mac · secrets 없을 때)
    got = _local_smtp_get(*keys)
    if got:
        return got
    return ""


def _norm_name(s: Any) -> str:
    t = str(s or "").strip()
    t = re.sub(r"\s+", "", t)
    t = t.rstrip(".")
    return t.lower()


# 레이져/레이저처럼 ㅓ 자리에 ㅕ를 넣은 표기를 같은 검색으로 본다.
_CLIENT_SPELL_FOLD = str.maketrans(
    {
        "져": "저",
        "쳐": "처",
        "셔": "서",
        "녀": "너",
        "려": "러",
        "겨": "거",
        "며": "머",
        "벼": "버",
        "펴": "퍼",
        "혀": "허",
        "켜": "커",
    }
)


def _client_search_key(s: Any) -> str:
    """거래처 검색용. 공백과 져/저 같은 표기 차이를 접는다."""
    return _norm_name(s).translate(_CLIENT_SPELL_FOLD)


def _match_client_names(names: list[str], query: str) -> list[str]:
    """검색어가 들어간 거래처. 비어 있으면 전체."""
    q = _client_search_key(query)
    if not q:
        return list(names)
    return [name for name in names if q in _client_search_key(name)]


_CLIENT_ALIAS_PAIRS = (
    ("이저", "이져"),
    ("이처", "이쳐"),
    ("이서", "이셔"),
    ("이너", "이녀"),
    ("이러", "이려"),
    ("이거", "이겨"),
    ("이머", "이며"),
    ("이버", "이벼"),
    ("이퍼", "이펴"),
    ("이허", "이혀"),
    ("이커", "이켜"),
)


def _client_spell_aliases(name: str) -> list[str]:
    """목록 검색용 다른 표기. 드림레이저 ↔ 드림레이져."""
    src = str(name or "")
    found: list[str] = []
    for a, b in _CLIENT_ALIAS_PAIRS:
        if a in src:
            found.append(src.replace(a, b))
        if b in src:
            found.append(src.replace(b, a))
    out: list[str] = []
    seen = {src}
    for one in found:
        if one and one not in seen:
            seen.add(one)
            out.append(one)
    return out


def _client_options_with_aliases(names: list[str]) -> tuple[list[str], dict[str, str]]:
    """선택 목록과 다른 표기 → 원래 이름."""
    opts: list[str] = []
    alias_of: dict[str, str] = {}
    seen: set[str] = set()
    for name in names:
        if not name or name in seen:
            continue
        seen.add(name)
        opts.append(name)
        for alias in _client_spell_aliases(name):
            if alias in seen:
                continue
            seen.add(alias)
            opts.append(alias)
            alias_of[alias] = name
    return opts, alias_of


# 연락처 직함·호칭 (김도엽이사님 ↔ 김도엽이사)
_CONTACT_TITLE_RE = re.compile(
    r"(님|이사님|이사|과장|차장|부장|대리|사원|주임|계장|실장|팀장|"
    r"매니저|연구원|박사|대표|사장)+$"
)


def _core_name(s: Any) -> str:
    """매칭용 핵심명: (주)/주식회사/공백 제거, 흔한 접미 완화."""
    t = _norm_name(s)
    t = re.sub(r"^\(주\)|^㈜|^주식회사", "", t)
    t = re.sub(r"주식회사$", "", t)
    # 끝이 '상사'면 '상'까지도 허용 비교용으로 원본 core 유지
    return t


def _client_stem(s: Any) -> str:
    """매출·메일 거래처를 같은 업체로 묶는 짧은 이름. 괄호·법인 표기를 뺀다."""
    t = _norm_name(s)
    t = re.sub(r"\([^)]*\)|\[[^\]]*\]", "", t)
    t = re.sub(r"\(주\)|㈜|\(유\)", "", t)
    t = t.replace("주식회사", "").replace("유한회사", "")
    return t.strip()


def _sales_client_names(sales_df: pd.DataFrame | None) -> list[str]:
    """매출 원장의 거래처 정식 이름(세션 캐시)."""
    if sales_df is None or getattr(sales_df, "empty", True):
        return []
    token = ""
    try:
        token = str(st.session_state.get("pi_sales_cache_token") or "")
    except Exception:
        token = ""
    key = (token, int(len(sales_df)), id(sales_df))
    try:
        box = st.session_state.setdefault("_pi_sales_name_cache", {})
        if box.get("key") == key and isinstance(box.get("names"), list):
            return list(box["names"])
    except Exception:
        box = None
    names: set[str] = set()
    if "거래처" in sales_df.columns:
        names |= {
            _clean_client_label(n)
            for n in sales_df["거래처"].dropna().astype(str).str.strip().unique().tolist()
            if _clean_client_label(n)
        }
    if "거래처_원본" in sales_df.columns:
        names |= {
            _clean_client_label(n)
            for n in sales_df["거래처_원본"].dropna().astype(str).str.strip().unique().tolist()
            if _clean_client_label(n)
        }
    out = sorted(names)
    if isinstance(box, dict):
        box["key"] = key
        box["names"] = out
    return out


def _sales_client_lookup(sales_df: pd.DataFrame | None) -> dict[str, Any]:
    """매출 거래처 norm/stem 인덱스(세션 캐시). resolve·letter 목록 O(1) 조회용."""
    names = _sales_client_names(sales_df)
    token = ""
    try:
        token = str(st.session_state.get("pi_sales_cache_token") or "")
    except Exception:
        token = ""
    key = (token, len(names), id(sales_df) if sales_df is not None else 0)
    try:
        box = st.session_state.setdefault("_pi_sales_lookup_cache", {})
        if box.get("key") == key and isinstance(box.get("norm"), dict):
            return box
    except Exception:
        box = {}
    norm: dict[str, str] = {}
    stem: dict[str, list[str]] = {}
    for n in names:
        nk = _norm_name(n)
        if nk and nk not in norm:
            norm[nk] = n
        sk = _client_stem(n)
        if sk:
            stem.setdefault(sk, []).append(n)
    out = {"key": key, "names": names, "norm": norm, "stem": stem}
    try:
        st.session_state["_pi_sales_lookup_cache"] = out
    except Exception:
        pass
    return out


def resolve_sales_client_name(client: str, sales_df: pd.DataFrame | None) -> str:
    """연락처·짧은 표기를 상단 검색과 같은 매출 거래처명으로 맞춘다.

    비엘티(구.에스앤케이)와 에스앤케이는 다른 회사이므로 괄호 구표기로 합치지 않는다.
    """
    want = _clean_client_label(client)
    if not want:
        return ""
    lookup = _sales_client_lookup(sales_df)
    names = lookup.get("names") or []
    if not names:
        return want
    nk = _norm_name(want)
    hit = (lookup.get("norm") or {}).get(nk)
    if hit:
        return hit
    stem = _client_stem(want)
    if len(stem) < 2:
        return want
    stem_hits = (lookup.get("stem") or {}).get(stem) or []
    if len(stem_hits) == 1:
        return stem_hits[0]
    prefix_hits = [n for n in names if _norm_name(n).startswith(nk)]
    if len(prefix_hits) == 1:
        return prefix_hits[0]
    return want


def _person_key(s: Any) -> str:
    """사람 이름 매칭: 직함·님을 떼어 김도엽이사님 / 김도엽이사를 같게 봄."""
    t = _core_name(s)
    prev = ""
    while t and t != prev:
        prev = t
        t = _CONTACT_TITLE_RE.sub("", t)
    return t


@st.cache_data(show_spinner=False)
def _read_contacts_csv_bytes(data: bytes) -> pd.DataFrame:
    """다음/아웃룩/엑셀 주소록 CSV — 인코딩·구분자 자동 시도."""
    if not data:
        return pd.DataFrame()
    # UTF-16 BOM ( occasional Outlook exports )
    if data.startswith(b"\xff\xfe") or data.startswith(b"\xfe\xff"):
        try:
            return pd.read_csv(io.BytesIO(data), encoding="utf-16")
        except Exception:
            pass
    encodings = ("utf-8-sig", "utf-8", "cp949", "euc-kr", "latin1")
    seps = (",", ";", "\t")
    last_err: Exception | None = None
    for enc in encodings:
        for sep in seps:
            try:
                df = pd.read_csv(io.BytesIO(data), encoding=enc, sep=sep, engine="python")
            except Exception as e:
                last_err = e
                continue
            if df is None or df.empty:
                continue
            # 열이 1개뿐이면 구분자 오판 가능성 → 다른 sep 계속
            if len(df.columns) == 1 and sep != "\t":
                only = str(df.columns[0])
                if "," in only or ";" in only or "\t" in only:
                    continue
            return df
    if last_err:
        raise last_err
    return pd.DataFrame()


def _read_contacts_csv_path(path: str) -> pd.DataFrame:
    with open(path, "rb") as f:
        return _read_contacts_csv_bytes(f.read())


def _load_mail_contacts_cached(path: str, mtime: float) -> pd.DataFrame:
    """mtime을 키에 넣어 파일 변경 시에만 다시 읽음."""
    try:
        df = _read_contacts_csv_path(path)
    except Exception:
        return pd.DataFrame(columns=["거래처", "이메일", "비고"])
    return _normalize_mail_df(df)


def load_mail_contacts(path: str = PI_MAIL_CSV) -> pd.DataFrame:
    if not os.path.isfile(path):
        return pd.DataFrame(columns=["거래처", "이메일", "비고"])
    try:
        mtime = float(os.path.getmtime(path))
    except OSError:
        mtime = 0.0
    return _load_mail_contacts_cached(path, mtime)


def _mail_contact_candidate_paths() -> list[str]:
    """로컬/Cloud에서 자동 적재할 주소록 CSV 후보."""
    home = os.path.expanduser("~")
    desk = os.path.join(home, "Desktop")
    names = (
        "mail_contacts.csv",
        "daum-addrbook.csv",
        "daum_addrbook.csv",
        "주소록.csv",
        "다음주소록.csv",
        "카카오주소록.csv",
        "contacts.csv",
        "email_contacts.csv",
    )
    dirs = (
        PI_DIR,
        os.path.join("uploaded_cache", "price_increase"),
        desk,
        os.path.join(desk, "dashboard"),
        os.path.join(desk, "업무"),
        os.path.join(home, "Downloads"),
        os.path.join(home, "Desktop", "dashboard", "uploaded_cache", "price_increase"),
    )
    out: list[str] = []
    seen: set[str] = set()
    for d in dirs:
        for n in names:
            p = os.path.join(d, n)
            ap = os.path.abspath(p)
            if ap in seen:
                continue
            seen.add(ap)
            out.append(p)
    return out


def ensure_mail_contacts_autoload(path: str = PI_MAIL_CSV) -> tuple[pd.DataFrame, str]:
    """저장된 연락처를 읽고, 비어 있으면 Desktop/캐시 CSV를 자동 적재.

    한 번 업로드·저장되면 다음부터는 저장본을 자동 사용(재업로드 불필요).
    Returns: (mail_df, note) — note는 UI용 짧은 안내(없으면 '').
    """
    _ensure_dirs()
    cur = load_mail_contacts(path)
    if not cur.empty:
        if not st.session_state.get("_pi_mail_saved_noted"):
            st.session_state["_pi_mail_saved_noted"] = True
            return cur, f"연락처 저장본 자동사용 · {len(cur)}건 (재업로드 불필요)"
        return cur, ""
    # 이미 세션에서 자동적재 시도했으면 반복 스킵(업로더는 계속 가능)
    if st.session_state.get("_pi_mail_autoload_done"):
        return cur, ""
    st.session_state["_pi_mail_autoload_done"] = True
    best_df = pd.DataFrame(columns=["거래처", "이메일", "비고"])
    best_src = ""
    for cand in _mail_contact_candidate_paths():
        if not os.path.isfile(cand):
            continue
        if os.path.abspath(cand) == os.path.abspath(path):
            continue
        try:
            raw = _read_contacts_csv_path(cand)
            merged = _normalize_mail_df(raw)
        except Exception:
            continue
        if len(merged) > len(best_df):
            best_df = merged
            best_src = cand
    if best_df.empty:
        return cur, ""
    try:
        save_mail_contacts(best_df, path)
    except Exception:
        return best_df, f"자동 적재(메모리): `{os.path.basename(best_src)}` {len(best_df)}건"
    st.session_state["_pi_mail_saved_noted"] = True
    return load_mail_contacts(path), f"연락처 자동 적재: `{os.path.basename(best_src)}` → {len(best_df)}건"


def _col_key(label: Any) -> str:
    return str(label or "").strip().lower().replace(" ", "").replace("_", "").replace("-", "")


def _pick_mail_columns(df: pd.DataFrame) -> tuple[Any, Any, Any, Any]:
    """(회사열, 이름열, 메일열, 비고열) — 다음/아웃룩 CSV 대응."""
    company_c = None
    name_c = None
    mail_c = None
    note_c = None
    # 점수제로 우선순위 높은 열 선택 (부분일치 오탐 완화)
    company_score = -1
    name_score = -1
    mail_score = -1
    for c in df.columns:
        low = _col_key(c)
        if not low or low.startswith("unnamed"):
            continue
        # 회사/상호 (매출 거래처 매칭용) — 회사전화·회사주소 제외
        if any(x in low for x in ("회사전화", "회사주소", "회사fax", "회사팩스", "businessphone", "companymain")):
            pass
        else:
            cs = -1
            if low in ("회사", "회사명", "상호", "업체", "거래처", "company", "companyname", "organization", "org"):
                cs = 100
            elif any(k in low for k in ("회사명", "companyname", "거래처", "상호")):
                cs = 80
            elif low == "회사" or low.endswith("회사") or low.startswith("회사"):
                if "전화" not in low and "주소" not in low and "팩스" not in low:
                    cs = 70
            elif "company" in low and "phone" not in low and "fax" not in low and "street" not in low:
                cs = 60
            if cs > company_score:
                company_score = cs
                company_c = c
        # 이름/표시명
        ns = -1
        if low in ("이름", "성명", "표시이름", "displayname", "fullname", "fullname", "연락처이름"):
            ns = 100
        elif low in ("firstname", "first"):
            ns = 50
        elif low in ("lastname", "last"):
            ns = 40
        elif any(k in low for k in ("표시이름", "displayname", "fullname", "성명", "이름")):
            if "파일" not in low and "username" not in low:
                ns = 70
        elif "name" in low and "username" not in low and "filename" not in low:
            # First Name / Last Name / Full Name
            if low in ("fullname", "fullname") or "full" in low or "display" in low:
                ns = 90
            elif "first" in low:
                ns = 55
            elif "last" in low:
                ns = 45
            else:
                ns = 30
        if ns > name_score:
            name_score = ns
            name_c = c
        # 이메일 (E-mail Address, 전자 메일 등)
        ms = -1
        if low in ("이메일", "메일", "email", "e-mail", "mail", "전자우편", "전자메일", "전자메일주소"):
            ms = 100
        elif any(k in low for k in ("emailaddress", "e-mailaddress", "전자메일", "이메일")):
            ms = 90
        elif low.startswith("email") or low.startswith("e-mail") or "메일주소" in low:
            ms = 80
        elif "email" in low or "e-mail" in low or (low.endswith("메일") and "스팸" not in low):
            ms = 60
        elif low == "mail" or low.endswith("mail"):
            ms = 50
        if ms > mail_score:
            mail_score = ms
            mail_c = c
        if note_c is None and any(k in low for k in ("비고", "메모", "소속", "그룹", "note", "부서", "department")):
            note_c = c
    if mail_c is None:
        for c in df.columns:
            sample = df[c].astype(str).head(50).str.cat(sep=" ")
            if _EMAIL_RE.search(sample):
                mail_c = c
                break
    return company_c, name_c, mail_c, note_c


def _extract_email_cell(val: Any) -> str:
    s = str(val or "").strip()
    if not s or s.lower() in ("nan", "none", "null"):
        return ""
    m = _EMAIL_RE.search(s)
    return m.group(0) if m else ""


def _normalize_mail_df(df: pd.DataFrame) -> pd.DataFrame:
    """다음·아웃룩 주소록 → 거래처/이메일/비고.

    매출 거래처는 보통 회사명이므로 회사열이 있으면 회사명을 우선 키로 쓰고,
    이름(담당자)도 별도 행으로 넣어 둘 다 매칭 가능하게 한다.
    """
    if df is None or df.empty:
        return pd.DataFrame(columns=["거래처", "이메일", "비고"])
    # 헤더가 없는 경우 대비: 첫 행이 이메일처럼 보이면 그대로 진행
    company_c, name_c, mail_c, note_c = _pick_mail_columns(df)
    if mail_c is None and name_c is None and company_c is None:
        return pd.DataFrame(columns=["거래처", "이메일", "비고"])

    # First+Last Name 결합 (아웃룩)
    first_c = last_c = None
    for c in df.columns:
        low = _col_key(c)
        if low in ("firstname", "first", "이름(이름)", "이름"):
            if first_c is None and ("last" not in low):
                # '이름'은 전체 이름일 수도 있음 — First Name만 first_c
                if low in ("firstname", "first"):
                    first_c = c
        if low in ("lastname", "last", "성"):
            last_c = c

    rows: list[dict[str, str]] = []
    for _, r in df.iterrows():
        em = _extract_email_cell(r.get(mail_c)) if mail_c is not None else ""
        if not em:
            # 행 전체에서 이메일 스캔
            for c in df.columns:
                em = _extract_email_cell(r.get(c))
                if em:
                    break
        if not em:
            continue
        note = ""
        if note_c is not None:
            note = str(r.get(note_c) or "").strip()
            if note.lower() == "nan":
                note = ""
        company = ""
        if company_c is not None:
            company = str(r.get(company_c) or "").strip()
            if company.lower() == "nan":
                company = ""
        person = ""
        # 아웃룩 First+Last 가 있으면 결합명을 우선
        if first_c is not None:
            fn = str(r.get(first_c) or "").strip()
            ln = str(r.get(last_c) or "").strip() if last_c is not None else ""
            if fn.lower() == "nan":
                fn = ""
            if ln.lower() == "nan":
                ln = ""
            if fn or ln:
                # 한글 성은 앞, 영문은 First Last
                if fn and ln and re.search(r"[가-힣]", fn + ln):
                    person = f"{ln}{fn}".strip()
                else:
                    person = f"{fn} {ln}".strip()
        if not person and name_c is not None:
            person = str(r.get(name_c) or "").strip()
            if person.lower() == "nan":
                person = ""
        # 회사 우선 + 이름 보조 (둘 다 있으면 두 키로 저장)
        keys: list[str] = []
        if company:
            keys.append(company)
        if person and _norm_name(person) not in {_norm_name(k) for k in keys}:
            keys.append(person)
        if not keys:
            continue
        for i, key in enumerate(keys):
            n = note
            if i == 0 and company and person and _norm_name(company) != _norm_name(person):
                n = (f"{person} · {note}".strip(" ·") if note else person)
            elif i > 0 and company:
                n = (f"{company} · {note}".strip(" ·") if note else company)
            rows.append({"거래처": key, "이메일": em, "비고": n})

    out = pd.DataFrame(rows, columns=["거래처", "이메일", "비고"])
    if out.empty:
        return out
    out = out[(out["거래처"] != "") & (out["이메일"] != "")]
    out = out.drop_duplicates(subset=["거래처", "이메일"], keep="last")
    return out.reset_index(drop=True)


def _mirror_mail_contacts_to_drive(src_path: str) -> None:
    """맥 Drive 복사본의 메일연락처.csv도 같이 맞춰, 다음 실행 때 옛 파일로 덮이지 않게 한다."""
    if not src_path or not os.path.isfile(src_path):
        return
    try:
        from drive_autoload import resolve_drive_dashboard_copy

        root = resolve_drive_dashboard_copy()
    except Exception:
        return
    if not root or not os.path.isdir(root):
        return
    dst = os.path.join(root, "메일연락처.csv")
    tmp = dst + ".saving"
    try:
        with open(src_path, "rb") as src, open(tmp, "wb") as out:
            out.write(src.read())
        os.replace(tmp, dst)
    except OSError:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except OSError:
            pass


def save_mail_contacts(df: pd.DataFrame, path: str | None = None) -> None:
    target = path or PI_MAIL_CSV
    _ensure_dirs()
    folder = os.path.dirname(target)
    if folder:
        os.makedirs(folder, exist_ok=True)
    df.to_csv(target, index=False, encoding="utf-8-sig")
    _MAIL_INDEX_CACHE.clear()
    try:
        _load_mail_contacts_cached.clear()
    except Exception:
        pass
    live = os.path.abspath(os.path.join(PI_DIR, "mail_contacts.csv"))
    if os.path.abspath(target) == live:
        _mirror_mail_contacts_to_drive(target)


def _contact_group_label(name: str) -> str:
    """거래처 펼침 그룹 키 (한글 초성 / 영문 A-Z / #)."""
    t = str(name or "").strip()
    if not t:
        return "#"
    c = t[0]
    if "가" <= c <= "힣":
        cho = [
            "ㄱ",
            "ㄲ",
            "ㄴ",
            "ㄷ",
            "ㄸ",
            "ㄹ",
            "ㅁ",
            "ㅂ",
            "ㅃ",
            "ㅅ",
            "ㅆ",
            "ㅇ",
            "ㅈ",
            "ㅉ",
            "ㅊ",
            "ㅋ",
            "ㅌ",
            "ㅍ",
            "ㅎ",
        ]
        return cho[(ord(c) - 0xAC00) // 588]
    if c.isalpha():
        return c.upper()
    return "#"


def upsert_mail_contact(
    mail_df: pd.DataFrame,
    *,
    client: str,
    email: str,
    note: str = "",
) -> pd.DataFrame:
    """거래처 이메일 수동 저장(동일 거래처면 덮어씀)."""
    client = str(client or "").strip()
    email = str(email or "").strip()
    note = str(note or "").strip()
    if note.lower() == "nan":
        note = ""
    m = _EMAIL_RE.search(email)
    email = m.group(0) if m else email
    if not client or not email or "@" not in email:
        raise ValueError("거래처와 올바른 이메일을 입력하세요.")
    cols = ["거래처", "이메일", "비고"]
    base = (
        mail_df.copy()
        if mail_df is not None and not mail_df.empty
        else pd.DataFrame(columns=cols)
    )
    for c in cols:
        if c not in base.columns:
            base[c] = ""
    key = _norm_name(client)
    keep = []
    for _, row in base.iterrows():
        if _norm_name(row.get("거래처")) == key:
            continue
        keep.append(
            {
                "거래처": str(row.get("거래처") or "").strip(),
                "이메일": str(row.get("이메일") or "").strip(),
                "비고": str(row.get("비고") or "").strip(),
            }
        )
    keep.append({"거래처": client, "이메일": email, "비고": note})
    out = pd.DataFrame(keep, columns=cols)
    out = out[(out["거래처"] != "") & (out["이메일"] != "")]
    out = out.drop_duplicates(subset=["거래처", "이메일"], keep="last").reset_index(drop=True)
    save_mail_contacts(out)
    return out


def bind_manual_emails_to_clients(
    emails: str,
    clients: list[str] | None = None,
    *,
    mail_df: pd.DataFrame | None = None,
    note: str = "수신칸 수동저장",
) -> tuple[pd.DataFrame, list[str]]:
    """메일 없는 거래처에 수동 수신 주소를 연락처로 넣는다. (mail_df, 저장된 거래처)."""
    names = _norm_client_list(clients)
    addrs = split_email_addrs(emails)
    if not names or not addrs:
        base = mail_df if isinstance(mail_df, pd.DataFrame) else pd.DataFrame()
        return base, []
    if mail_df is None or not isinstance(mail_df, pd.DataFrame):
        try:
            mail_df = load_mail_contacts()
        except Exception:
            mail_df = pd.DataFrame(columns=["거래처", "이메일", "비고"])
    missing: list[str] = []
    for name in names:
        em, _as = lookup_email_with_meta(name, mail_df)
        if not em:
            missing.append(name)
    if not missing:
        return mail_df, []
    saved: list[str] = []
    # 거래처 하나면 첫 수신메일을, 여러 곳이면 메일 없는 곳부터 순서대로 붙인다.
    pairs: list[tuple[str, str]]
    if len(names) == 1 and names[0] in missing:
        pairs = [(names[0], addrs[0])]
    else:
        pairs = list(zip(missing, addrs))
    for client, email in pairs:
        try:
            mail_df = upsert_mail_contact(mail_df, client=client, email=email, note=note)
            saved.append(client)
        except ValueError:
            continue
    return mail_df, saved


def _pi_bind_manual_emails_to_selected(
    emails: str,
    clients: list[str] | None = None,
    *,
    note: str = "수신칸 수동저장",
) -> list[str]:
    """세션의 선택 거래처에 수동 메일을 연락처로 반영한다."""
    picked = _norm_client_list(clients if clients is not None else _pi_selected_clients())
    mail_df = st.session_state.get("_pi_mail_df_cache")
    if not isinstance(mail_df, pd.DataFrame):
        mail_df = None
    mail_df, saved = bind_manual_emails_to_clients(
        emails, picked, mail_df=mail_df, note=note
    )
    if saved:
        st.session_state["_pi_mail_df_cache"] = mail_df
        joined, matched, missing = lookup_emails_for_clients(picked, mail_df)
        st.session_state["pi_email_auto"] = joined
        st.session_state["pi_email_matched_as"] = "; ".join(matched)
        st.session_state["pi_email_client"] = "\n".join(picked)
        st.session_state["_pi_mail_missing"] = list(missing or [])
        st.session_state["_pi_mail_auto_cap"] = str(joined or "")
        st.session_state["_pi_mail_bound_flash"] = ", ".join(saved)
    return saved


def delete_mail_contact(mail_df: pd.DataFrame, client: str, email: str = "") -> pd.DataFrame:
    """거래처(·이메일) 연락처 삭제."""
    cols = ["거래처", "이메일", "비고"]
    if mail_df is None or mail_df.empty:
        return pd.DataFrame(columns=cols)
    key = _norm_name(client)
    em = str(email or "").strip().lower()
    rows = []
    for _, row in mail_df.iterrows():
        nm = str(row.get("거래처") or "").strip()
        ee = str(row.get("이메일") or "").strip()
        if _norm_name(nm) == key and (not em or ee.lower() == em):
            continue
        rows.append({"거래처": nm, "이메일": ee, "비고": str(row.get("비고") or "").strip()})
    out = pd.DataFrame(rows, columns=cols) if rows else pd.DataFrame(columns=cols)
    save_mail_contacts(out)
    return out


def lookup_email(client: str, mail_df: pd.DataFrame) -> str:
    """연락처에서 이메일 찾기. 정확·포함·핵심명(상사/(주) 완화) 순."""
    hit, _matched_as = lookup_email_with_meta(client, mail_df)
    return hit


_MAIL_INDEX_CACHE: dict = {}


def _mail_index(mail_df: pd.DataFrame) -> list[tuple[str, str, str, str, str]]:
    """연락처 행별 (원래이름, norm, core, 이메일, person). 일괄 목록 200곳이 표를 매번 iterrows 하면 시작이 30초 넘게 걸린다."""
    names = mail_df["거래처"].tolist() if "거래처" in mail_df.columns else [None] * len(mail_df)
    emails = mail_df["이메일"].tolist() if "이메일" in mail_df.columns else [None] * len(mail_df)
    sig = (len(mail_df), tuple(map(repr, names)), tuple(map(repr, emails)))
    if _MAIL_INDEX_CACHE.get("sig") == sig:
        return _MAIL_INDEX_CACHE["rows"]
    rows: list[tuple[str, str, str, str, str]] = []
    for _, row in mail_df.iterrows():
        raw = _clean_client_label(row.get("거래처"))
        rows.append(
            (
                raw,
                _norm_name(raw),
                _core_name(raw),
                str(row.get("이메일") or "").strip(),
                _person_key(raw),
            )
        )
    _MAIL_INDEX_CACHE.clear()
    _MAIL_INDEX_CACHE["sig"] = sig
    _MAIL_INDEX_CACHE["rows"] = rows
    return rows


def lookup_email_with_meta(client: str, mail_df: pd.DataFrame) -> tuple[str, str]:
    """(이메일, 매칭된연락처명). 없으면 ('', '')."""
    if not client or mail_df is None or mail_df.empty:
        return "", ""
    client = _clean_client_label(client)
    key = _norm_name(client)
    core = _core_name(client)
    idx = _mail_index(mail_df)
    # 1) 정확 일치
    for raw, n, _c, em, _pc in idx:
        if n == key:
            return em, raw
    # 2) 한쪽이 다른 쪽을 포함 (대영가스상 ⊂ 대영가스상사)
    best = ("", "", 0)  # email, name, score
    pk = _person_key(client)
    for raw, n, c, em, pc in idx:
        if not n or not em:
            continue
        score = 0
        if key in n or n in key:
            score = max(len(n), len(key))
        elif core and c and (core in c or c in core):
            score = max(len(c), len(core)) - 1
        elif core and c and (core.startswith(c) or c.startswith(core)) and min(len(c), len(core)) >= 4:
            score = min(len(c), len(core))
        else:
            if pk and pc and pk == pc and len(pk) >= 2:
                score = len(pk)
        if score > best[2]:
            best = (em, raw, score)
    if best[2] > 0:
        return best[0], best[1]
    return "", ""


def _clean_client_label(s: Any) -> str:
    """CSV 따옴표가 이름에 붙어 있으면 벗긴다."""
    t = str(s or "").strip()
    if t.lower() == "nan":
        return ""
    while len(t) >= 2 and t[0] == t[-1] and t[0] in "\"'“”‘’":
        t = t[1:-1].strip()
    return t


def _norm_client_list(clients: Any) -> list[str]:
    if clients is None:
        return []
    if isinstance(clients, str):
        raw = [clients]
    else:
        raw = list(clients)
    out: list[str] = []
    seen: set[str] = set()
    for x in raw:
        n = _clean_client_label(x)
        if not n or n.lower() == "nan" or n in seen:
            continue
        seen.add(n)
        out.append(n)
    return out


_EMAIL_SEP_RE = re.compile(r"[,;，、\n\r]+")


def split_email_addrs(raw: str) -> list[str]:
    """쉼표·세미콜론·공백으로 나눈 중복 없는 메일 주소."""
    out: list[str] = []
    seen: set[str] = set()
    for chunk in _EMAIL_SEP_RE.split(str(raw or "")):
        for part in str(chunk or "").split():
            em = part.strip().strip("<>").strip()
            if not em or "@" not in em:
                continue
            key = em.lower()
            if key in seen:
                continue
            seen.add(key)
            out.append(em)
    return out


def join_recipient_emails(emails: list[str]) -> str:
    """수신·참조칸용: 중복 없는 이메일을 쉼표+띄어쓰기로 이어 붙인다."""
    return ", ".join(split_email_addrs(", ".join(str(x or "") for x in (emails or []))))


def merge_keep_manual_emails(current: str, prev_auto: str, new_auto: str) -> str:
    """거래처 자동메일과 직접 입력 메일을 합친다. 빠진 거래처 자동메일만 제거."""
    cur = split_email_addrs(current)
    prev = {p.lower() for p in split_email_addrs(prev_auto)}
    new_joined = join_recipient_emails([new_auto])
    new_set = {p.lower() for p in split_email_addrs(new_joined)}
    kept: list[str] = []
    for em in cur:
        if em.lower() in prev and em.lower() not in new_set:
            continue
        kept.append(em)
    return join_recipient_emails(kept + [new_joined])


def remove_email_addr(current: str, drop: str) -> str:
    """수신·참조 목록에서 주소 하나만 뺀다."""
    drop_l = str(drop or "").strip().lower()
    if not drop_l:
        return join_recipient_emails([current])
    return join_recipient_emails(
        [em for em in split_email_addrs(current) if em.lower() != drop_l]
    )


def exclude_blocked_emails(raw: str, blocked: list[str] | set[str] | None) -> str:
    """삭제한 거래처 자동메일은 다시 채우지 않는다."""
    drop = {str(e).strip().lower() for e in (blocked or []) if str(e).strip()}
    if not drop:
        return join_recipient_emails([raw])
    return join_recipient_emails(
        [em for em in split_email_addrs(raw) if em.lower() not in drop]
    )


def clients_matching_email(
    clients: list[str], mail_df: pd.DataFrame, email: str
) -> list[str]:
    """해당 수신메일을 쓰는 선택 거래처."""
    want = str(email or "").strip().lower()
    if not want:
        return []
    hit: list[str] = []
    for name in _norm_client_list(clients):
        em, _as = lookup_email_with_meta(name, mail_df)
        if str(em or "").strip().lower() == want:
            hit.append(name)
    return hit


def lookup_emails_for_clients(
    clients: list[str], mail_df: pd.DataFrame
) -> tuple[str, list[str], list[str]]:
    """여러 거래처 → (수신이메일모음, 매칭된이름, 메일없는이름)."""
    hits: list[str] = []
    matched: list[str] = []
    missing: list[str] = []
    for name in _norm_client_list(clients):
        em, as_name = lookup_email_with_meta(name, mail_df)
        if em:
            hits.append(em)
            matched.append(str(as_name or name))
        else:
            missing.append(name)
    return join_recipient_emails(hits), matched, missing


def suggest_mail_matches(client: str, mail_df: pd.DataFrame, limit: int = 30) -> list[dict]:
    """비슷한 연락처 후보 (사용자가 목록에서 선택)."""
    if not client or mail_df is None or mail_df.empty:
        return []
    core = _core_name(client)
    prefix2 = core[:2] if len(core) >= 2 else core
    prefix3 = core[:3] if len(core) >= 3 else core
    rows: list[dict] = []
    seen: set[str] = set()
    for _, row in mail_df.iterrows():
        raw = str(row.get("거래처") or "").strip()
        c = _core_name(raw)
        em = str(row.get("이메일") or "").strip()
        if not em or not raw:
            continue
        uid = f"{raw}|{em}"
        if uid in seen:
            continue
        keep = False
        if prefix3 and prefix3 in c:
            keep = True
        elif prefix2 and c.startswith(prefix2):
            keep = True
        elif core and c and (core in c or c in core):
            keep = True
        if keep:
            seen.add(uid)
            rows.append({"거래처": raw, "이메일": em})

    def _pref(r: dict) -> tuple[int, int]:
        a, b = core, _core_name(r["거래처"])
        i = 0
        while i < min(len(a), len(b)) and a[i] == b[i]:
            i += 1
        # 포함이면 가산
        contain = 1 if (a in b or b in a) else 0
        return (contain, i)

    rows.sort(key=_pref, reverse=True)
    return rows[:limit]


def exact_mail_match(client: str, mail_df: pd.DataFrame) -> tuple[str, str]:
    """이름 정규화 후 완전 일치만."""
    if not client or mail_df is None or mail_df.empty:
        return "", ""
    key = _norm_name(client)
    for _, row in mail_df.iterrows():
        if _norm_name(row.get("거래처")) == key:
            return str(row.get("이메일") or "").strip(), str(row.get("거래처") or "")
    return "", ""


def list_staff_options(sales_df: pd.DataFrame) -> list[str]:
    if sales_df is None or sales_df.empty or "담당자" not in sales_df.columns:
        return []
    vals = sorted(
        {
            str(x).strip()
            for x in sales_df["담당자"].dropna().unique()
            if str(x).strip() and str(x).strip() not in ("nan", "거래종료")
        }
    )
    return vals


def list_clients_for_staff(sales_df: pd.DataFrame, staff: str) -> list[str]:
    if sales_df is None or sales_df.empty:
        return []
    df = sales_df
    if staff and staff != "전체" and "담당자" in df.columns:
        df = df[df["담당자"].astype(str).str.strip() == staff]
    names: set[str] = set()
    if "거래처" in df.columns:
        names |= set(df["거래처"].dropna().astype(str).str.strip().unique())
    if "거래처_원본" in df.columns:
        names |= set(df["거래처_원본"].dropna().astype(str).str.strip().unique())
    return sorted(n for n in names if n and n != "nan")


def list_mail_contact_names(mail_df: pd.DataFrame) -> list[str]:
    """연락처 CSV의 모든 이름(회사·김도엽이사님 같은 개인명)."""
    if mail_df is None or mail_df.empty or "거래처" not in mail_df.columns:
        return []
    names = mail_df["거래처"].dropna().astype(str).str.strip()
    return sorted({_clean_client_label(n) for n in names if _clean_client_label(n)})


def list_clients_for_letter(
    sales_df: pd.DataFrame,
    staff: str,
    mail_df: pd.DataFrame | None = None,
    extra: str | list[str] = "",
) -> list[str]:
    """개별 공문 거래처 검색: 담당자를 고르면 그 담당자 거래처만. 전체일 때만 연락처를 더한다."""
    sales_names = list_clients_for_staff(sales_df, staff)
    names = set(sales_names)
    staff_scoped = bool(str(staff or "").strip() and str(staff).strip() != "전체")
    if staff_scoped:
        return sorted({_clean_client_label(n) for n in names if _clean_client_label(n)})
    # norm 집합으로 흡수 판단 — contacts×sales O(n·m) 스캔을 피한다.
    have_norm = {_norm_name(n) for n in names if _norm_name(n)}
    for one in list_mail_contact_names(mail_df if mail_df is not None else pd.DataFrame()):
        resolved = resolve_sales_client_name(one, sales_df)
        rn = _norm_name(resolved) if resolved else ""
        if rn and rn in have_norm:
            continue
        one_c = _clean_client_label(one)
        if not one_c:
            continue
        names.add(one_c)
        on = _norm_name(one_c)
        if on:
            have_norm.add(on)
    extras = extra if isinstance(extra, (list, tuple, set)) else [extra]
    for one in extras:
        one = _clean_client_label(one)
        if not one:
            continue
        resolved = resolve_sales_client_name(one, sales_df) or one
        rn = _norm_name(resolved)
        if rn and rn in have_norm:
            continue
        names.add(resolved)
        if rn:
            have_norm.add(rn)
    return sorted({_clean_client_label(n) for n in names if _clean_client_label(n)})


def filter_letter_client_names(
    names: list[str],
    query: str,
    *,
    exclude: list[str] | None = None,
    limit: int = 12,
) -> list[str]:
    """검색어로 거래처 후보만 추림(전체 목록을 위젯에 넣지 않음)."""
    q = _norm_name(query)
    if not q:
        return []
    skip = set(_norm_client_list(exclude))
    pk = _person_key(query)
    exact: list[str] = []
    prefix: list[str] = []
    contain: list[str] = []
    for n in names:
        if n in skip:
            continue
        nn = _norm_name(n)
        if not nn:
            continue
        if nn == q or (pk and len(pk) >= 2 and _person_key(n) == pk):
            exact.append(n)
        elif nn.startswith(q):
            prefix.append(n)
        elif q in nn:
            contain.append(n)
        else:
            cn = _core_name(n)
            pn = _person_key(n)
            if (len(q) >= 2 and q in cn) or (
                pk and len(pk) >= 2 and (pk in pn or pn in pk)
            ):
                contain.append(n)
        if len(exact) >= limit:
            break
    out: list[str] = []
    seen: set[str] = set()
    for bucket in (exact, prefix, contain):
        for n in bucket:
            if n in seen:
                continue
            seen.add(n)
            out.append(n)
            if len(out) >= limit:
                return out
    return out


def classify_client_kind(name: str, sales_df: pd.DataFrame) -> str:
    """종속 | 단독(부모) | 단독."""
    if not name:
        return "단독"
    if "(" in name and name.endswith(")"):
        return "종속"
    if sales_df is not None and not sales_df.empty and "거래처_원본" in sales_df.columns:
        base = name.rstrip(".")
        kids = sales_df[
            sales_df["거래처"].astype(str).str.contains(re.escape(base) + r"\(", regex=True, na=False)
        ]
        if len(kids) > 0:
            return "단독(부모)"
    return "단독"


def latest_unit_prices(sales_df: pd.DataFrame, client: str) -> pd.DataFrame:
    """거래처 선택 시 최근 적용 단가 (품목별). session 캐시로 반복 계산·일괄 발송 부하 완화."""
    empty = pd.DataFrame(
        columns=["품목명", "기존단가", "최근매출일", "출고량합", "월평균사용량"]
    )
    if sales_df is None or sales_df.empty or not client:
        return empty
    client = resolve_sales_client_name(client, sales_df) or client
    token = "recent6-1|" + str(st.session_state.get("pi_sales_cache_token") or "")
    bucket = st.session_state.setdefault("_pi_unit_price_cache", {})
    if bucket.get("_token") != token:
        bucket.clear()
        bucket["_token"] = token
    cached = bucket.get(client)
    if isinstance(cached, pd.DataFrame):
        return cached.copy()
    out = _compute_latest_unit_prices(sales_df, client)
    bucket[client] = out
    return out.copy()


def _pi_sales_as_of(sales_df: pd.DataFrame):
    """단가표 직전 6개월의 끝. 품목별 마지막 매출이 아니라 매출 자료의 최근일이다."""
    if sales_df is None or sales_df.empty:
        return None
    for col in ("매출일_dt", "매출일"):
        if col not in sales_df.columns:
            continue
        parsed = pd.to_datetime(sales_df[col], errors="coerce")
        if parsed.notna().any():
            return parsed.max()
    return None


def _six_month_monthly_avg_qty(
    g: pd.DataFrame, date_col: Optional[str], as_of=None
) -> float:
    """매출 최근일 기준 직전 6개월 출고량 합 ÷ 6. 그 구간에 없으면 0."""
    if g is None or g.empty:
        return 0.0
    qty = pd.to_numeric(g.get("출고량"), errors="coerce").fillna(0.0)
    if date_col and date_col in g.columns and g[date_col].notna().any():
        dts = pd.to_datetime(g[date_col], errors="coerce")
        end = pd.to_datetime(as_of, errors="coerce") if as_of is not None else dts.max()
        if pd.isna(end):
            end = dts.max()
        if pd.notna(end):
            start = end - pd.DateOffset(months=6)
            mask = (dts > start) & (dts <= end)
            total = float(qty.loc[mask].sum()) if mask.any() else 0.0
            return round(total / 6.0, 1)
    total = float(qty.sum())
    return round(total / 6.0, 1)


def _compute_latest_unit_prices(sales_df: pd.DataFrame, client: str) -> pd.DataFrame:
    """거래처별 최근 단가 실계산 (캐시 미스 시)."""
    empty = pd.DataFrame(
        columns=["품목명", "기존단가", "최근매출일", "출고량합", "월평균사용량"]
    )
    df = sales_df
    client = resolve_sales_client_name(client, df)
    key = _norm_name(client)
    # 부모 선택 시 종속 포함 · 공백 차이(라쿨주식회사 vs 라쿨 주식회사)도 같게 본다.
    col = df["거래처"].astype(str)
    m = col.map(_norm_name) == key
    if "거래처_원본" in df.columns:
        m = m | (df["거래처_원본"].astype(str).map(_norm_name) == key)
    if not m.any() and len(_client_stem(client)) >= 2:
        stem = _client_stem(client)
        m = col.map(_client_stem) == stem
        if "거래처_원본" in df.columns:
            m = m | (df["거래처_원본"].astype(str).map(_client_stem) == stem)
    sub = df.loc[m]
    if sub.empty:
        return empty
    if "품목명" not in sub.columns or "단가" not in sub.columns:
        return empty
    sub = sub.copy()
    sub["품목명"] = sub["품목명"].astype(str).str.strip()
    sub = sub[~sub["품목명"].str.contains(_NOISE_ITEM, na=False)]
    # 공문 단가표만: 원본이 리터 벌크인 질소는 kg 이름 대신 liter로 올린다.
    letter_names = sub["품목명"].copy()
    if "_pi_bulk_unit" in sub.columns:
        liter = sub["_pi_bulk_unit"].astype(str).str.strip().eq("liter") & letter_names.eq(
            "N2 (kg, Bulk)"
        )
        letter_names = letter_names.where(~liter, "N2 (liter, Bulk)")
    sub["_letter_item"] = letter_names
    sub["단가"] = pd.to_numeric(sub["단가"], errors="coerce").fillna(0)
    if "출고량" in sub.columns:
        sub["출고량"] = pd.to_numeric(sub["출고량"], errors="coerce").fillna(0)
    else:
        sub["출고량"] = 0.0
    date_col = "매출일_dt" if "매출일_dt" in sub.columns else None
    if date_col is None and "매출일" in sub.columns:
        sub["매출일_dt"] = pd.to_datetime(sub["매출일"], errors="coerce")
        date_col = "매출일_dt"
    as_of = _pi_sales_as_of(sales_df)
    rows = []
    for item, g in sub.groupby("_letter_item", dropna=True):
        g2 = g[g["단가"] > 0]
        if g2.empty:
            continue
        if date_col and g2[date_col].notna().any():
            g2 = g2.sort_values(date_col)
            last = g2.iloc[-1]
            price = float(last["단가"])
            last_d = last[date_col]
            last_s = (
                last_d.strftime("%Y-%m-%d")
                if hasattr(last_d, "strftime")
                else str(last_d)[:10]
            )
        else:
            price = float(g2["단가"].mode().iloc[0]) if not g2["단가"].mode().empty else float(g2["단가"].iloc[-1])
            last_s = ""
        rows.append(
            {
                "품목명": str(item),
                "기존단가": round(price, 2),
                "최근매출일": last_s,
                "출고량합": float(g["출고량"].sum()),
                "월평균사용량": _six_month_monthly_avg_qty(g, date_col, as_of),
            }
        )
    if not rows:
        return empty
    return pd.DataFrame(rows).sort_values("출고량합", ascending=False).reset_index(drop=True)


def default_increase_price(old: float, pct: float) -> float:
    """기존단가 × (1 + pct/100). 10% → 225 → 247.5."""
    try:
        return round(float(old) * (1.0 + float(pct) / 100.0), 1)
    except Exception:
        return float(old or 0)


def apply_increase_by_amount(old: float, amount: float) -> float:
    try:
        return round(float(old) + float(amount), 1)
    except Exception:
        return float(old or 0)


# 기본 공문 본문. 번호 문단 사이 빈 줄은 입력칸과 같게 둔다.
_DEFAULT_LETTER_PARAS: dict[str, str] = {
    "C16": "1. 귀사의 일익 번창하심을 기원하며, 항상 폐사에 베풀어 주신 후의에 감사드립니다.",
    "C18": (
        "2. 당사는 안정적인 가스공급에 최선을 다해왔으나, 액메이커의 플랜트 정기/비정기 보수 및 "
        "생산량 감소로 인한 수급 불안정에 따른 질소가스 공급부족이 연이어지고 있는 가운데 "
        "물량 확보를 위한 고단가 구매 및 전북, 울산, 경남북 지역등 외부에서 제품을 조달하고 있어 "
        "운송비의 상승이 이어지고 있는 가운데, 액메이커의 제품 가격 조정으로 기존 공급가격을 "
        "유지하기 어려운 상황에 이르렀습니다."
    ),
    "C19": (
        "3. 이에 당사는 부득이하게 공급가격을 아래와 같이 조정하고자 하오니, 제품의 안정적인 공급과 "
        "어려운 상황을 극복하기 위한 불가피한 조치임을 감안하시어 깊은 이해를 부탁드립니다."
    ),
    "C21": (
        "4. 다시 한번 귀사의 일익 번창하심을 기원하며, 앞으로도 당사는 배전의 노력과 안전을 "
        "최우선으로 최상의 제품과 서비스를 제공해 드릴 것을 약속드립니다."
    ),
    "C35": "                                      단가 조정 내용",
}

# 한 칸 공문입력 → 엑셀 본문 셀 매핑 순서 (C35 제목 제외)
_BODY_CELL_ORDER = [
    "C16",
    "C18",
    "C19",
    "C21",
    "C22",
    "C23",
    "C24",
    "C26",
    "C27",
    "C29",
    "C31",
    "C33",
]


def _default_letter_body_text() -> str:
    lines = [
        _DEFAULT_LETTER_PARAS[c]
        for c in ("C16", "C18", "C19", "C21")
        if str(_DEFAULT_LETTER_PARAS.get(c) or "").strip()
    ]
    return "\n\n".join(lines)


_PI_PARA_START_RE = re.compile(r"^\s*(?:\d+\.\s*|[-•ㆍ]\s*)")


def _pi_flow_letter_body(text: str) -> str:
    """끊긴 줄은 띄어 붙여 빈칸을 없앤다. 번호·항목만 문단으로 나눈다."""
    paragraphs: list[str] = []
    buf = ""
    for raw in str(text or "").replace("\xa0", " ").splitlines():
        line = re.sub(r"[ \t]+", " ", raw).strip()
        if not line:
            continue
        if buf and not _PI_PARA_START_RE.match(line):
            buf = f"{buf} {line}".strip()
            continue
        if buf:
            paragraphs.append(buf)
        buf = line
    if buf:
        paragraphs.append(buf)
    return "\n".join(paragraphs)


_PI_LINE_H = 5.2
_PI_TIGHT_GAP = 0.6
# 보낸 공문보다 1·2·3·4 사이만 조금 넓힌다.
_PI_SECTION_GAP = 4.0
# 남는 세로 칸을 항목 사이·표 앞에 나누되, 표는 그보다 위에 둔다.
_PI_SECTION_EXTRA = 0.72
_PI_TABLE_EXTRA = 0.48


def _pi_letter_block_spacing(
    *,
    n_lines: int,
    n_section_gaps: int,
    n_tight_gaps: int,
    table_h: float,
    room: float,
    has_table: bool,
) -> tuple[float, float, float, bool]:
    """문단 안 줄간격은 고정. 항목 간격은 조금 좁히고 단가표는 그 위에 둔다.

    반환: (줄높이, 항목 간격, 표 앞 간격, 한 장에 들어감)
    """
    if n_lines <= 0:
        return _PI_LINE_H, _PI_SECTION_GAP, _PI_SECTION_GAP, False
    min_h = (
        n_lines * _PI_LINE_H
        + n_tight_gaps * _PI_TIGHT_GAP
        + n_section_gaps * _PI_SECTION_GAP
    )
    if has_table:
        min_h += _PI_SECTION_GAP + table_h
    if min_h > room + 0.4:
        return _PI_LINE_H, _PI_SECTION_GAP, _PI_SECTION_GAP, False
    extra = room - min_h
    slots = n_section_gaps + (1 if has_table else 0)
    add = (extra / slots) if slots else 0.0
    section_gap = _PI_SECTION_GAP + add * _PI_SECTION_EXTRA
    table_gap = _PI_SECTION_GAP + add * _PI_TABLE_EXTRA if has_table else _PI_SECTION_GAP
    return _PI_LINE_H, section_gap, table_gap, True


def _body_text_to_paras(text: str) -> dict[str, str]:
    """한 칸 본문 → 양식 셀 dict. 기본 양식 제목(C35)은 유지."""
    paras = dict(_DEFAULT_LETTER_PARAS)
    for c in _BODY_CELL_ORDER:
        paras[c] = ""
    lines = [ln.rstrip() for ln in _pi_flow_letter_body(text).splitlines()]
    if not any(ln.strip() for ln in lines):
        return dict(_DEFAULT_LETTER_PARAS)
    for i, line in enumerate(lines):
        if i < len(_BODY_CELL_ORDER):
            paras[_BODY_CELL_ORDER[i]] = line
        else:
            paras[_BODY_CELL_ORDER[-1]] = (paras[_BODY_CELL_ORDER[-1]] + "\n" + line).strip()
    paras["C35"] = _DEFAULT_LETTER_PARAS.get("C35", "                                      단가 조정 내용")
    return paras


def _pi_clean_para_cell(raw: Any) -> str:
    """임시저장 JSON에 따옴표가 한 겹 더 붙은 셀 값을 푼다."""
    s = str(raw or "").strip()
    if len(s) >= 2 and ((s[0] == s[-1] == "'") or (s[0] == s[-1] == '"')):
        inner = s[1:-1].strip()
        if inner:
            return inner
    return s


def _letter_paras_to_body_text(paras: dict | None) -> str:
    """양식 셀 dict → 공문 입력칸 본문."""
    if not isinstance(paras, dict):
        return ""
    lines = [_pi_clean_para_cell(paras.get(c)) for c in _BODY_CELL_ORDER]
    lines = [ln for ln in lines if ln]
    return "\n\n".join(lines)


def _strip_letter_body_from_kwargs(kwargs: dict) -> dict:
    """첨부파일용: 공문 본문 셀만 비움(헤더·단가표는 유지)."""
    out = dict(kwargs or {})
    paras = dict(out.get("letter_paras") or {})
    for c in _BODY_CELL_ORDER:
        paras[c] = ""
    out["letter_paras"] = paras
    out["body"] = ""
    return out


def ensure_default_template(path: str = PI_TEMPLATE) -> str:
    """원본 공문 양식이 없으면 기본 양식 생성."""
    _ensure_dirs()
    if os.path.isfile(path) and load_workbook is not None:
        return path
    if Workbook is None:
        return path
    wb = Workbook()
    ws = wb.active
    ws.title = "단가인상공문"
    thin = Border(
        left=Side(style="thin", color="94A3B8"),
        right=Side(style="thin", color="94A3B8"),
        top=Side(style="thin", color="94A3B8"),
        bottom=Side(style="thin", color="94A3B8"),
    )
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 28

    ws.merge_cells("B2:F2")
    ws["B2"] = "신일가스(주)"
    ws["B2"].font = Font(name="맑은 고딕", size=16, bold=True, color="0F766E")
    ws["B2"].alignment = Alignment(horizontal="center")

    ws.merge_cells("B3:F3")
    ws["B3"] = "단 가 인 상 안 내 공 문"
    ws["B3"].font = Font(name="맑은 고딕", size=18, bold=True)
    ws["B3"].alignment = Alignment(horizontal="center")

    ws["B5"] = "문서번호"
    ws["C5"] = "{{DOC_NO}}"
    ws["B6"] = "작성일"
    ws["C6"] = "{{DATE}}"
    ws["B7"] = "수신"
    ws["C7"] = "{{CLIENT}} 귀중"
    ws["B8"] = "참조"
    ws["C8"] = "{{EMAIL}}"
    ws["B9"] = "제목"
    ws.merge_cells("C9:F9")
    ws["C9"] = "{{TITLE}}"

    ws.merge_cells("B11:F11")
    ws["B11"] = (
        "항상 저희 신일가스를 이용해 주셔서 감사드립니다. "
        "원자재·물류비 상승에 따라 아래와 같이 공급 단가 조정을 안내드립니다."
    )
    ws["B11"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[11].height = 48

    headers = ["순번", "품목명", "기존단가(원)", "인상적용단가(원)", "비고"]
    for i, h in enumerate(headers, start=2):
        cell = ws.cell(14, i, h)
        cell.font = Font(name="맑은 고딕", bold=True, color="FFFFFF")
        cell.fill = __import__("openpyxl.styles", fromlist=["PatternFill"]).PatternFill(
            "solid", fgColor="0F766E"
        )
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin

    # 플레이스홀더 행 (최대 20)
    for r in range(15, 35):
        for c in range(2, 7):
            cell = ws.cell(r, c, "")
            cell.border = thin
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 2, f"{{{{ITEM_{r-14}_NO}}}}")
        ws.cell(r, 3, f"{{{{ITEM_{r-14}_NAME}}}}")
        ws.cell(r, 4, f"{{{{ITEM_{r-14}_OLD}}}}")
        ws.cell(r, 5, f"{{{{ITEM_{r-14}_NEW}}}}")
        ws.cell(r, 6, f"{{{{ITEM_{r-14}_NOTE}}}}")

    ws.merge_cells("B36:F36")
    ws["B36"] = "{{BODY}}"
    ws["B36"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[36].height = 80

    ws.merge_cells("B38:F38")
    ws["B38"] = "적용예정일: {{EFFECTIVE}}"
    ws.merge_cells("B40:F40")
    ws["B40"] = "신일가스(주) 화성공장"
    ws["B40"].alignment = Alignment(horizontal="right")
    ws.merge_cells("B41:F41")
    ws["B41"] = "문의: {{CONTACT}}"
    ws["B41"].alignment = Alignment(horizontal="right")

    wb.save(path)
    wb.close()
    return path


def _is_real_letter_template(ws) -> bool:
    v9 = str(ws["C9"].value or "")
    v10 = str(ws["C10"].value or "")
    return "문서번호" in v9 or "발송일자" in v10


def _format_doc_no(client: str, doc_no: str = "") -> str:
    if doc_no:
        return doc_no
    return f"신일(1)-{date.today().strftime('%y%m')}-{abs(hash(client)) % 10000:04d}"


def _format_korean_effective(effective: str) -> str:
    t = str(effective or "").strip()
    if not t:
        return f"{date.today().strftime('%Y년 %m월 %d일')} 출고분부터"
    m = re.match(r"^(\d{4})[-./](\d{1,2})[-./](\d{1,2})", t)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return f"{y}년 {mo:02d}월 {d:02d}일 출고분부터"
    if "년" in t and "월" in t:
        return t if "출고" in t else f"{t} 출고분부터"
    return t


def _format_c37_target_items(items: list[dict]) -> str:
    names = [str(it.get("품목명") or "").strip() for it in items if str(it.get("품목명") or "").strip()]
    joined = ", ".join(names) if names else "-"
    return f"                           • 대상 품목 : {joined} "


def _format_c38_price_lines(items: list[dict]) -> str:
    parts: list[str] = []
    for it in items:
        name = str(it.get("품목명") or "").strip()
        if not name:
            continue
        old = float(it.get("기존단가") or 0)
        new = float(it.get("인상적용단가") or 0)
        diff = new - old
        if len(items) == 1:
            parts.append(f"기존단가 {name} {old:,.0f}원 ➠ {new:,.0f}원 (+{diff:,.0f}원)")
        else:
            parts.append(f"{name} {old:,.0f}원 ➠ {new:,.0f}원 (+{diff:,.0f}원)")
    body = " / ".join(parts) if parts else "별도 협의"
    return f"                           • 단가 인상 금액 : {body} "


def _unmerge_row(ws, row: int) -> None:
    from openpyxl.utils import range_boundaries

    merged = [mr for mr in list(ws.merged_cells.ranges) if mr.min_row <= row <= mr.max_row]
    for mr in merged:
        rng = str(mr)
        try:
            min_c, min_r, max_c, max_r = range_boundaries(rng)
            for r in range(min_r, max_r + 1):
                for c in range(min_c, max_c + 1):
                    if (r, c) not in ws._cells:
                        ws.cell(row=r, column=c, value=None)
            ws.unmerge_cells(rng)
        except Exception:
            try:
                ws.merged_cells.ranges.remove(mr)
            except Exception:
                pass


def _shrink_letter_body_for_table(ws, n_items: int) -> None:
    """표 칸이 모자라면 공문 본문 문단 행 높이를 줄임."""
    if n_items <= 2:
        return
    # 본문·인상요인 구간 압축
    for r in range(16, 34):
        h = ws.row_dimensions[r].height
        if h is None:
            continue
        if n_items >= 5:
            ws.row_dimensions[r].height = max(8, float(h) * 0.55)
        elif n_items >= 3:
            ws.row_dimensions[r].height = max(10, float(h) * 0.75)
    if n_items >= 5:
        for coord in ("C27", "C29", "C31"):
            v = ws[coord].value
            if isinstance(v, str) and len(v) > 50:
                ws[coord].value = v[:50].rstrip() + "…"


def _pi_representative_label(ws) -> str:
    """양식에 있는 대표자 줄. 단가표가 그 줄을 덮기 전에 옮긴다."""
    _rep, _company = _pi_footer_rows(ws)
    if not _rep:
        return ""
    for col in range(1, 28):
        value = ws.cell(_rep, col).value
        if isinstance(value, str) and "대표자" in value:
            return value
    return ""


def _pi_representative_is_anchored(ws) -> bool:
    """대표자 글자가 병합의 시작 칸에 있어야 저장해도 남는다."""
    rep_row, _company = _pi_footer_rows(ws)
    if not rep_row:
        return False
    for mr in ws.merged_cells.ranges:
        if mr.min_row <= rep_row <= mr.max_row and mr.min_col <= 16 <= mr.max_col:
            origin = ws.cell(mr.min_row, mr.min_col).value
            return isinstance(origin, str) and "대표자" in origin
    value = ws.cell(rep_row, 16).value
    return isinstance(value, str) and "대표자" in value


def _pi_restore_representative_label(ws, after_row: int, label: str) -> None:
    """품목이 많아 대표자 줄이 지워졌으면 시행일 바로 아래에 다시 둔다."""
    if not label or _pi_representative_is_anchored(ws):
        return
    target = after_row + 1
    _rep, company = _pi_footer_rows(ws)
    del _rep
    if company and target >= company:
        ws.insert_rows(company, 1)
        target = company
    # 시행일 아래로 밀린 빈 병합이 대표자 글자를 저장 때 지운다.
    def _drop_row_merges() -> None:
        for mr in [mr for mr in ws.merged_cells.ranges if mr.min_row <= target <= mr.max_row]:
            try:
                ws.unmerge_cells(str(mr))
            except Exception:
                ws.merged_cells.ranges.discard(mr)
        for col in range(1, 28):
            cell = ws._cells.get((target, col))
            if cell is not None and cell.__class__.__name__ == "MergedCell":
                ws._cells.pop((target, col), None)

    _drop_row_merges()
    for col in range(3, 16):
        value = ws.cell(target, col).value
        if isinstance(value, str) and not value.strip():
            ws.cell(target, col).value = None
    try:
        ws.merge_cells(start_row=target, start_column=16, end_row=target, end_column=27)
    except Exception:
        pass
    cell = ws.cell(target, 16, label)
    cell.font = Font(name="맑은 고딕", size=11, bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
    if not ws.row_dimensions[target].height or float(ws.row_dimensions[target].height) < 40:
        ws.row_dimensions[target].height = 54.0
    # 넓은 병합이 다시 생기면 대표자 글자가 저장되지 않는다.
    wide = [
        mr
        for mr in ws.merged_cells.ranges
        if mr.min_row <= target <= mr.max_row and mr.min_col < 16
    ]
    if wide:
        _drop_row_merges()
        try:
            ws.merge_cells(start_row=target, start_column=16, end_row=target, end_column=27)
        except Exception:
            pass
        cell = ws.cell(target, 16, label)
        cell.font = Font(name="맑은 고딕", size=11, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)


def _write_price_adjust_table(
    ws, items: list[dict], effective: str, *, include_old: bool | None = None
) -> None:
    """단가 조정 내용. 현재 공급가액 대비 인상액과 적용일자를 적는다."""
    del include_old
    rep_label = _pi_representative_label(ws)
    clean = [it for it in items if str(it.get("품목명") or "").strip()]
    n = len(clean)
    _shrink_letter_body_for_table(ws, max(n, 1))

    need_rows = 1 + max(n, 1) + 1  # header + data + 단위 안내
    avail = 5  # rows 36..40
    if need_rows > avail:
        try:
            ws.insert_rows(41, need_rows - avail)
        except Exception:
            # 삽입 실패 시 품목 수를 가용 칸에 맞춤
            clean = clean[: max(1, avail - 2)]
            n = len(clean)
            need_rows = 1 + max(n, 1) + 1

    table_end = 35 + need_rows  # inclusive-ish
    for r in range(36, table_end + 1):
        _unmerge_row(ws, r)
        for c in range(3, 28):
            try:
                ws.cell(r, c).value = None
            except Exception:
                pass

    thin = Border(
        left=Side(style="thin", color="64748B"),
        right=Side(style="thin", color="64748B"),
        top=Side(style="thin", color="64748B"),
        bottom=Side(style="thin", color="64748B"),
    )
    header_fill = PatternFill("solid", fgColor="0F766E") if PatternFill else None
    spans = _pi_price_table_spans()

    header_row = 36
    for title, (c1, c2) in spans.items():
        try:
            if c2 > c1:
                ws.merge_cells(start_row=header_row, start_column=c1, end_row=header_row, end_column=c2)
        except Exception:
            pass
        cell = ws.cell(header_row, c1, title)
        cell.font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        if header_fill is not None:
            cell.fill = header_fill
        for c in range(c1, c2 + 1):
            try:
                ws.cell(header_row, c).border = thin
            except Exception:
                pass
    ws.row_dimensions[header_row].height = 18

    data_start = 37
    rows_src = _pi_letter_price_rows(clean, effective) or [
        {"품명": "-", "단위": "", "조정 가격": "", "적용일자": "", "비고": ""}
    ]
    for i, vals in enumerate(rows_src):
        r = data_start + i
        for title, (c1, c2) in spans.items():
            try:
                if c2 > c1:
                    ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
            except Exception:
                pass
            cell = ws.cell(r, c1, vals[title])
            cell.font = Font(name="맑은 고딕", size=10)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for c in range(c1, c2 + 1):
                try:
                    ws.cell(r, c).border = thin
                except Exception:
                    pass
        ws.row_dimensions[r].height = 20

    eff_row = data_start + len(rows_src)
    _unmerge_row(ws, eff_row)
    try:
        ws.merge_cells(start_row=eff_row, start_column=3, end_row=eff_row, end_column=27)
    except Exception:
        pass
    cell = ws.cell(
        eff_row,
        3,
        "(단위: 원, VAT 별도)",
    )
    cell.font = Font(name="맑은 고딕", size=10)
    cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[eff_row].height = 18
    _pi_clear_other_effective_lines(ws, eff_row)
    _pi_restore_representative_label(ws, eff_row, rep_label)


def _pi_clear_other_effective_lines(ws, keep_row: int) -> None:
    """양식에 박혀 있던 시행일자는 지운다. 지금 쓴 한 줄만 남긴다."""
    last = int(getattr(ws, "max_row", None) or keep_row)
    for row in range(1, last + 1):
        if row == keep_row:
            continue
        hit = False
        for col in range(1, 28):
            value = ws.cell(row, col).value
            if isinstance(value, str) and "시행" in value and "일자" in value:
                hit = True
                break
        if not hit:
            continue
        _unmerge_row(ws, row)
        for col in range(1, 28):
            try:
                ws.cell(row, col).value = None
            except Exception:
                pass


def _fill_real_template_cells(
    ws,
    *,
    client: str,
    title: str,
    effective: str,
    items: list[dict],
    doc_no: str,
    send_date: Optional[date] = None,
    letter_paras: Optional[dict[str, str]] = None,
    c37_override: str = "",
    c38_override: str = "",
    include_old_price: bool | None = None,
) -> None:
    """양식(레이아웃·로고)은 유지하고 내용 셀만 채움. 단가조정은 표로 기록."""
    del c37_override, c38_override  # 문구 대신 표 사용
    send_date = send_date or date.today()
    ws["C9"].value = f"문서번호 : {doc_no}"
    ws["C10"].value = f"발송일자 : {send_date.strftime('%Y.%m.%d')}"
    ws["C11"].value = f"수    신 : {client}"
    ws["C12"].value = f"제    목 : {title}"
    paras = letter_paras if letter_paras is not None else _DEFAULT_LETTER_PARAS
    for coord, text in paras.items():
        if coord in ws:
            ws[coord].value = text
    # C35 이하 단가표: 품목이 있을 때만 (공문 종류에 따라 선택)
    clean_items = [it for it in items if str(it.get("품목명") or "").strip()]
    if clean_items:
        if not str(ws["C35"].value or "").strip():
            ws["C35"].value = "                                      단가 조정 내용"
        _write_price_adjust_table(ws, clean_items, effective, include_old=include_old_price)
    else:
        # 단가표 미사용 — 양식 기본 단가 문구/표 자리를 비움
        for coord in ("C35", "C36", "C37", "C38", "C39", "C40"):
            try:
                if coord in ws:
                    ws[coord].value = ""
            except Exception:
                pass
        for r in range(35, 41):
            _unmerge_row(ws, r)
            for c in range(3, 28):
                try:
                    ws.cell(r, c).value = None
                except Exception:
                    pass


def fill_letter_workbook(
    template_path: str,
    *,
    client: str,
    email: str,
    title: str,
    body: str,
    effective: str,
    contact: str,
    items: list[dict],
    doc_no: str = "",
    send_date: Optional[date] = None,
    letter_paras: Optional[dict[str, str]] = None,
    c37_override: str = "",
    c38_override: str = "",
    include_old_price: bool | None = None,
) -> bytes:
    if load_workbook is None:
        raise RuntimeError("openpyxl 필요")
    ensure_default_template(template_path)
    wb = load_workbook(template_path)
    ws = wb.active
    today = send_date or date.today()
    today_s = today.strftime("%Y-%m-%d") if hasattr(today, "strftime") else str(today)[:10]
    doc_no = _format_doc_no(client, doc_no)

    if _is_real_letter_template(ws):
        _fill_real_template_cells(
            ws,
            client=client,
            title=title,
            effective=effective,
            items=items,
            doc_no=doc_no,
            send_date=today if isinstance(today, date) else date.today(),
            letter_paras=letter_paras,
            c37_override=c37_override,
            c38_override=c38_override,
            include_old_price=include_old_price,
        )
    else:
        mapping = {
            "{{DOC_NO}}": doc_no,
            "{{DATE}}": today_s,
            "{{CLIENT}}": client,
            "{{EMAIL}}": email or "-",
            "{{TITLE}}": title,
            "{{BODY}}": body,
            "{{EFFECTIVE}}": effective,
            "{{CONTACT}}": contact,
        }
        for i in range(1, 21):
            if i <= len(items):
                it = items[i - 1]
                mapping[f"{{{{ITEM_{i}_NO}}}}"] = str(i)
                mapping[f"{{{{ITEM_{i}_NAME}}}}"] = str(it.get("품목명") or "")
                mapping[f"{{{{ITEM_{i}_OLD}}}}"] = f"{float(it.get('기존단가') or 0):,.1f}"
                mapping[f"{{{{ITEM_{i}_NEW}}}}"] = f"{float(it.get('인상적용단가') or 0):,.1f}"
                mapping[f"{{{{ITEM_{i}_NOTE}}}}"] = str(it.get("비고") or "")
            else:
                mapping[f"{{{{ITEM_{i}_NO}}}}"] = ""
                mapping[f"{{{{ITEM_{i}_NAME}}}}"] = ""
                mapping[f"{{{{ITEM_{i}_OLD}}}}"] = ""
                mapping[f"{{{{ITEM_{i}_NEW}}}}"] = ""
                mapping[f"{{{{ITEM_{i}_NOTE}}}}"] = ""

        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str):
                    for k, rep in mapping.items():
                        if k in v:
                            v = v.replace(k, rep)
                    cell.value = v

        for r in range(15, 35):
            if not ws.cell(r, 3).value:
                for c in range(2, 7):
                    ws.cell(r, c).value = None

    bio = io.BytesIO()
    wb.save(bio)
    wb.close()
    return bio.getvalue()


def resolve_letter_template() -> str:
    """탄산단가인상공문.xlsx 우선, 없으면 기본 생성 양식."""
    try:
        custom = st.session_state.get("pi_template_path")
    except Exception:
        custom = None
    if custom and os.path.isfile(custom):
        return custom
    for p in _TEMPLATE_CANDIDATES:
        if p and os.path.isfile(p):
            return p
    return ensure_default_template(PI_TEMPLATE)


def smtp_settings() -> dict:
    """다음메일(Daum) SMTP 기본. secrets로 덮어씀."""
    provider = (_secret_get("smtp_provider", "SMTP_PROVIDER") or "daum").strip().lower()
    defaults = {
        "daum": {"host": "smtp.daum.net", "port": 465, "ssl": True},
        "kakao": {"host": "smtp.daum.net", "port": 465, "ssl": True},
        "naver": {"host": "smtp.naver.com", "port": 465, "ssl": True},
        "gmail": {"host": "smtp.gmail.com", "port": 465, "ssl": True},
    }
    base = dict(defaults.get(provider, defaults["daum"]))
    host = _secret_get("smtp_host", "SMTP_HOST") or base["host"]
    port_s = _secret_get("smtp_port", "SMTP_PORT")
    port = int(port_s) if port_s else int(base["port"])
    ssl_s = (_secret_get("smtp_ssl", "SMTP_SSL") or ("1" if base["ssl"] else "0")).strip().lower()
    use_ssl = ssl_s in ("1", "true", "yes", "ssl")
    user = _secret_get("smtp_user", "SMTP_USER", "mail_user", "daum_mail_id")
    password = _secret_get(
        "smtp_password",
        "SMTP_PASSWORD",
        "mail_password",
        "mail_app_password",
        "daum_mail_password",
    )
    # 복사 붙여넣기 NBSP 등 제거 (Gmail 앱 비밀번호에서 자주 발생)
    user = str(user or "").replace("\xa0", "").replace("\u200b", "").strip()
    password = str(password or "").replace("\xa0", "").replace("\u200b", "").replace(" ", "").strip()
    from_addr = _secret_get("smtp_from", "SMTP_FROM") or user
    from_name = _secret_get("smtp_from_name", "SMTP_FROM_NAME") or "신일가스"
    from_addr = str(from_addr or "").replace("\xa0", "").strip()
    from_name = str(from_name or "신일가스").replace("\xa0", " ").strip()
    return {
        "provider": provider,
        "host": host,
        "port": port,
        "ssl": use_ssl,
        "user": user,
        "password": password,
        "from_addr": from_addr,
        "from_name": from_name,
        "ready": bool(user and password),
    }


def smtp_status_label(cfg: Optional[dict] = None) -> str:
    cfg = cfg or smtp_settings()
    if cfg.get("ready"):
        # 이메일·호스트는 화면에 노출하지 않음
        return "연동됨"
    has_user = bool(cfg.get("user"))
    has_pw = bool(cfg.get("password"))
    if not has_user and not has_pw:
        return "미연동 — 아래「SMTP 계정 설정」에서 저장"
    if not has_user:
        return "미연동 — 메일 아이디 없음"
    return "미연동 — 메일 비밀번호 없음"


def _smtp_ssl_contexts() -> list[ssl.SSLContext]:
    """기본 검증 → (실패 시) 검증 완화. Mac/프록시 self-signed 체인 대응."""
    contexts: list[ssl.SSLContext] = []
    try:
        contexts.append(ssl.create_default_context())
    except Exception:
        pass
    # secrets로 강제 완화
    relax = (_secret_get("smtp_ssl_verify", "SMTP_SSL_VERIFY") or "1").strip().lower()
    if relax in ("0", "false", "no", "off"):
        return [ssl._create_unverified_context()]
    unverified = ssl._create_unverified_context()
    if not contexts:
        contexts.append(unverified)
    else:
        contexts.append(unverified)
    return contexts


def _smtp_run(
    cfg: dict,
    *,
    timeout: int = 45,
    send_fn: Optional[Any] = None,
) -> tuple[bool, str]:
    """로그인(+선택 발송). CERTIFICATE_VERIFY_FAILED 시 검증 완화로 1회 재시도."""
    host, port = cfg["host"], int(cfg["port"])
    user, password = cfg["user"], cfg["password"]
    use_ssl = bool(cfg.get("ssl") or port == 465)
    last_err: Optional[BaseException] = None
    contexts = _smtp_ssl_contexts()
    for i, context in enumerate(contexts):
        try:
            if use_ssl:
                with smtplib.SMTP_SSL(host, port, context=context, timeout=timeout) as server:
                    server.login(user, password)
                    if send_fn is not None:
                        send_fn(server)
            else:
                with smtplib.SMTP(host, port, timeout=timeout) as server:
                    server.ehlo()
                    server.starttls(context=context)
                    server.ehlo()
                    server.login(user, password)
                    if send_fn is not None:
                        send_fn(server)
            note = ""
            if i > 0:
                note = " (SSL 인증서 검증 완화로 연결)"
            return True, note
        except smtplib.SMTPAuthenticationError:
            raise
        except Exception as e:
            last_err = e
            msg = str(e).lower()
            # 인증서 문제만 다음 컨텍스트로 재시도
            if "certificate" in msg or "cert verify" in msg or "ssl:" in msg:
                continue
            break
    assert last_err is not None
    raise last_err


def test_smtp_connection(cfg: Optional[dict] = None) -> tuple[bool, str]:
    cfg = cfg or smtp_settings()
    if not cfg.get("ready"):
        return False, "메일 아이디/비밀번호가 없습니다. 위「SMTP 계정 설정」에서 저장하세요."
    try:
        ok, note = _smtp_run(cfg, timeout=20, send_fn=None)
        host, port = cfg["host"], int(cfg["port"])
        return True, f"로그인 성공 ({host}:{port}){note}"
    except smtplib.SMTPAuthenticationError:
        return (
            False,
            "로그인 실패 — 다음메일: 메일설정→POP3/IMAP 사용 ON, 아이디는 전체메일(예: id@daum.net)",
        )
    except Exception as e:
        return False, str(e)


def _mail_clean_text(value: Any, *, keep_newlines: bool = False) -> str:
    """복사/붙여넣기 NBSP(\\xa0) 등 비가시 문자 제거 — ascii encode 오류 방지."""
    text = str(value or "")
    # non-breaking space 및 zero-width 문자
    for ch in ("\xa0", "\u202f", "\u2007", "\u200b", "\u200c", "\u200d", "\ufeff"):
        text = text.replace(ch, " " if ch in ("\xa0", "\u202f", "\u2007") else "")
    if keep_newlines:
        # 본문: 줄바꿈 유지, 양끝만 정리
        return text.replace("\r\n", "\n").replace("\r", "\n")
    return re.sub(r"[ \t]+", " ", text).strip()


_MAIL_SUBTYPE = {
    "pdf": "pdf",
    "xlsx": "vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "xls": "vnd.ms-excel",
    "docx": "vnd.openxmlformats-officedocument.wordprocessingml.document",
    "doc": "msword",
    "png": "png",
    "jpg": "jpeg",
    "jpeg": "jpeg",
    "gif": "gif",
    "csv": "csv",
    "txt": "plain",
    "zip": "zip",
    "hwp": "x-hwp",
    "hwpx": "x-hwpx",
}


def _mime_attach(msg: MIMEMultipart, name: str, data: bytes) -> None:
    safe_name = _mail_clean_text(name) or "attachment.bin"
    ext = os.path.splitext(safe_name)[1].lower().lstrip(".")
    part = MIMEApplication(data, _subtype=_MAIL_SUBTYPE.get(ext, "octet-stream"))
    part.add_header(
        "Content-Disposition",
        "attachment",
        filename=("utf-8", "", safe_name),
    )
    msg.attach(part)


def _uploaded_mail_attachments(files: Any) -> list[tuple[str, bytes]]:
    if not files:
        return []
    if not isinstance(files, (list, tuple)):
        files = [files]
    out: list[tuple[str, bytes]] = []
    for f in files:
        try:
            name = str(getattr(f, "name", None) or "attachment.bin")
            data = f.getvalue() if hasattr(f, "getvalue") else bytes(f.read())
            if data:
                out.append((name, data))
        except Exception:
            continue
    return out


def _smtp_send_timeout(
    attachment_bytes: Optional[bytes] = None,
    extra_attachments: Optional[list[tuple[str, bytes]]] = None,
) -> int:
    """큰 첨부는 20초 안에 못 올라가 연결이 끊긴다. 크기에 맞춰 기다린다."""
    total = len(attachment_bytes or b"")
    for _name, data in extra_attachments or []:
        total += len(data or b"")
    # base64로 커진 본문을 느린 회선에서도 올릴 시간
    return min(300, max(60, 30 + (total * 2) // (40 * 1024)))


def send_mail_smtp(
    *,
    to_addr: str,
    subject: str,
    body: str,
    attachment_bytes: Optional[bytes] = None,
    attachment_name: str = "단가인상공문.pdf",
    extra_attachments: Optional[list[tuple[str, bytes]]] = None,
    cc: str = "",
) -> tuple[bool, str]:
    cfg = smtp_settings()
    if not cfg.get("ready"):
        return (
            False,
            "메일 미연동: `.streamlit/secrets.toml` 또는 Cloud Secrets에 "
            "smtp_user / smtp_password 를 넣으세요. (Gmail: smtp.gmail.com:465)",
        )
    if not to_addr:
        return False, "수신 메일 없음"

    # secrets·본문에 섞인 NBSP 정리 (앱 비밀번호 복사 시 자주 발생)
    from_name = _mail_clean_text(cfg.get("from_name") or "신일가스")
    from_addr = _mail_clean_text(cfg.get("from_addr") or cfg.get("user") or "")
    user = _mail_clean_text(cfg.get("user") or "")
    password = _mail_clean_text(cfg.get("password") or "")
    cfg = dict(cfg)
    cfg["user"] = user
    cfg["password"] = password
    cfg["from_addr"] = from_addr
    cfg["from_name"] = from_name

    subject = _mail_clean_text(subject)
    body = _mail_clean_text(body, keep_newlines=True)
    to_addr = _mail_clean_text(to_addr)
    cc = _mail_clean_text(cc)
    attachment_name = _mail_clean_text(attachment_name) or "letter.pdf"

    recipients = split_email_addrs(to_addr)
    cc_list = split_email_addrs(cc)

    msg = MIMEMultipart("mixed")
    # 한글 From/Subject는 Header로 UTF-8 인코딩 (ascii codec 오류 방지)
    msg["From"] = formataddr((str(Header(from_name, "utf-8")), from_addr))
    msg["To"] = ", ".join(recipients)
    if cc_list:
        msg["Cc"] = ", ".join(cc_list)
    msg["Subject"] = str(Header(subject, "utf-8"))

    alt = MIMEMultipart("alternative")
    alt.attach(MIMEText(body, "plain", "utf-8"))
    alt.attach(MIMEText(_mail_body_html(body), "html", "utf-8"))
    msg.attach(alt)

    if attachment_bytes:
        _mime_attach(msg, attachment_name or "letter.pdf", attachment_bytes)
    for extra_name, extra_bytes in extra_attachments or []:
        if extra_bytes:
            _mime_attach(msg, extra_name, extra_bytes)

    all_rcpt = recipients + cc_list

    def _do_send(server: smtplib.SMTP) -> None:
        # as_string()의 기본 ascii 인코딩을 피하기 위해 bytes로 전송
        server.sendmail(from_addr, all_rcpt, msg.as_bytes())

    try:
        ok, note = _smtp_run(
            cfg,
            timeout=_smtp_send_timeout(attachment_bytes, extra_attachments),
            send_fn=_do_send,
        )
        return True, f"발송 완료 → {', '.join(all_rcpt)}{note}"
    except smtplib.SMTPAuthenticationError:
        return (
            False,
            "SMTP 인증 실패 — Gmail은 앱 비밀번호(16자리)를 쓰세요. "
            "secrets의 smtp_password를 다시 붙여넣고(공백/특수공백 주의), "
            "https://myaccount.google.com/apppasswords",
        )
    except Exception as e:
        err = str(e)
        if "CERTIFICATE_VERIFY_FAILED" in err or "certificate verify failed" in err.lower():
            return (
                False,
                "발송 실패: SSL 인증서 검증 오류입니다. "
                "Mac은 Python 인증서 설치(Install Certificates) 후 재시도하거나, "
                "secrets에 smtp_ssl_verify = \"0\" 을 넣고 다시 보내 보세요. "
                f"({err})",
            )
        if "ascii" in err.lower() and "encode" in err.lower():
            return (
                False,
                "발송 실패: 문자 인코딩 오류입니다. "
                "메일 제목/본문 또는 secrets(비밀번호)에 특수 공백이 있는지 확인하고 "
                "앱 비밀번호를 다시 입력해 주세요. "
                f"({err})",
            )
        if "server not connected" in err.lower() or "connection unexpectedly closed" in err.lower():
            return (
                False,
                "발송 실패: 첨부파일을 올리는 동안 메일 서버 연결이 끊겼습니다. "
                "잠시 뒤 선택 발송을 다시 눌러 주세요. "
                f"({err})",
            )
        return False, f"발송 실패: {e}"


_LAST_SENT_MEMO: dict = {"sig": None, "df": None, "hits": {}}


def append_sent_log(
    *,
    client: str,
    email: str,
    subject: str,
    ok: bool,
    mode: str = "single",
    staff: str = "",
    items: int = 0,
    msg: str = "",
    body: str = "",
    attach_letter: bool = False,
    letter_kwargs: dict | None = None,
) -> None:
    _ensure_dirs()
    row = {
        "ts": datetime.now().isoformat(timespec="seconds"),
        "date": date.today().isoformat(),
        "client": client,
        "email": email,
        "subject": subject,
        "ok": bool(ok),
        "mode": mode,
        "staff": staff,
        "items": int(items or 0),
        "msg": msg or "",
        "body": body or "",
        "attach_letter": bool(attach_letter),
        "letter_kwargs": _pi_json_ready(letter_kwargs or {}),
    }
    try:
        with open(PI_SENT_LOG, "a", encoding="utf-8") as f:
            f.write(json.dumps(row, ensure_ascii=False) + "\n")
            f.flush()
            os.fsync(f.fileno())
    except OSError:
        pass
    _LAST_SENT_MEMO.update(sig=None, df=None, hits={})
    try:
        extra = list(st.session_state.get("_pi_sent_log_extra") or [])
        extra.append(row)
        st.session_state["_pi_sent_log_extra"] = extra[-200:]
        st.session_state["pi_sent_log_rev"] = int(st.session_state.get("pi_sent_log_rev") or 0) + 1
    except Exception:
        pass


def _sent_log_columns() -> list[str]:
    return [
        "ts",
        "date",
        "client",
        "email",
        "subject",
        "ok",
        "mode",
        "staff",
        "items",
        "msg",
        "body",
        "attach_letter",
        "letter_kwargs",
    ]


def _sent_log_df_from_rows(rows: list) -> pd.DataFrame:
    cols = _sent_log_columns()
    if not rows:
        return pd.DataFrame(columns=cols)
    df = pd.DataFrame(rows)
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    if "date" not in df.columns or df["date"].isna().all():
        df["date"] = df["ts"].astype(str).str[:10]
    out = df[cols].copy()
    if "ts" in out.columns and not out.empty:
        out = out.sort_values("ts", ascending=False, kind="mergesort").reset_index(drop=True)
    return out


def _sent_increase_yyyymm(raw: Any, fallback: str = "") -> int:
    """공문 시행일 또는 발송일을 202612 같은 달 키로."""
    text = str(raw or fallback or "").strip()
    found = re.search(r"(20\d{2})\s*[-./년]\s*(\d{1,2})", text)
    if not found:
        found = re.search(r"(\d{2})년\s*(\d{1,2})월", text)
        if not found:
            return 0
        year = 2000 + int(found.group(1))
        month = int(found.group(2))
    else:
        year = int(found.group(1))
        month = int(found.group(2))
    if month < 1 or month > 12:
        return 0
    return year * 100 + month


def _sent_increase_items(letter_kwargs: Any) -> list[dict]:
    kw = letter_kwargs
    if isinstance(kw, str) and kw.strip():
        try:
            kw = json.loads(kw)
        except json.JSONDecodeError:
            return []
    if not isinstance(kw, dict):
        return []
    items = kw.get("items") or []
    if not isinstance(items, list):
        return []
    out = []
    for it in items:
        if not isinstance(it, dict):
            continue
        if it.get("선택") is False:
            continue
        name = str(it.get("품목명") or "").strip()
        try:
            price = float(it.get("인상적용단가") or 0)
        except (TypeError, ValueError):
            price = 0.0
        if name and price > 0:
            one = {"품목명": name, "인상적용단가": price}
            if it.get("기존확인"):
                one["기존확인"] = True
                try:
                    one["기존단가"] = float(it.get("기존단가") or 0)
                except (TypeError, ValueError):
                    one["기존단가"] = 0.0
            out.append(one)
    return out


def sent_increase_price_rows(rows: list | None = None) -> list[dict]:
    """발송 성공한 인상단가. 같은 거래처·품목은 나중 공문이 이긴다."""
    from_log = rows is None
    if rows is None:
        log_df = load_sent_log()
        rows = log_df.to_dict("records") if log_df is not None and not log_df.empty else []
    best: dict[tuple[str, str], dict] = {}
    for row in rows:
        if not isinstance(row, dict):
            continue
        ok = row.get("ok")
        if ok is False or str(ok).strip().lower() in {"0", "false", "no", "실패"}:
            continue
        client = str(row.get("client") or "").strip()
        if not client:
            continue
        kw = row.get("letter_kwargs")
        if isinstance(kw, str) and kw.strip():
            try:
                kw = json.loads(kw)
            except json.JSONDecodeError:
                kw = {}
        eff = _sent_increase_yyyymm((kw or {}).get("effective") if isinstance(kw, dict) else "")
        sent_m = _sent_increase_yyyymm("", str(row.get("date") or row.get("ts") or ""))
        months = [m for m in (eff, sent_m) if m]
        yyyymm = min(months) if months else 0
        ts = str(row.get("ts") or row.get("date") or "")
        for one_client in re.split(r"[,;]", client):
            one_client = one_client.strip()
            if not one_client:
                continue
            for it in _sent_increase_items(kw):
                key = (_norm_name(one_client), it["품목명"])
                prev = best.get(key)
                if prev is not None and str(prev.get("ts") or "") > ts:
                    continue
                best[key] = {
                    "client": one_client,
                    "품목명": it["품목명"],
                    "인상적용단가": it["인상적용단가"],
                    "기존단가": float(it.get("기존단가") or 0),
                    "기존확인": bool(it.get("기존확인")),
                    "yyyymm": yyyymm,
                    "ts": ts,
                }
    if from_log:
        sent_norms = set()
        for row in rows:
            if not isinstance(row, dict):
                continue
            ok = row.get("ok")
            if ok is False or str(ok).strip().lower() in {"0", "false", "no", "실패"}:
                continue
            if not str(row.get("date") or "").startswith("2026-11-26"):
                continue
            sent_norms.add(_norm_name(row.get("client")))
        for plan in _load_nov26_plan_prices():
            if _norm_name(plan.get("client")) not in sent_norms:
                continue
            key = (_norm_name(plan.get("client")), str(plan.get("품목명") or ""))
            if not key[0] or not key[1] or key in best:
                continue
            best[key] = {
                "client": str(plan.get("client") or ""),
                "품목명": key[1],
                "인상적용단가": float(plan.get("인상적용단가") or 0),
                "기존단가": float(plan.get("기존단가") or 0),
                "기존확인": True,
                "yyyymm": int(plan.get("yyyymm") or 202612),
                "ts": "2026-11-26T23:59:59",
            }
    return list(best.values())


def _load_nov26_plan_prices() -> list[dict]:
    """11월 26일 공문에는 단가표가 없어서, 12월 인상안의 확정 단가를 쓴다."""
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "price_increase_plan_202612.json")
    if not os.path.isfile(path):
        return []
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, json.JSONDecodeError):
        return []
    return [row for row in data if isinstance(row, dict)]


_LETTER_ITEM_ON_DASH = {"N2 (liter, Bulk)": "N2 (kg, Bulk)"}


def _dash_price_col_key(label: str) -> int:
    found = re.search(r"(\d{2})년\s*(\d{1,2})월", str(label or ""))
    if not found:
        return 0
    year = 2000 + int(found.group(1))
    month = int(found.group(2))
    if month < 1 or month > 12:
        return 0
    return year * 100 + month


def apply_sent_increase_to_unit_prices(
    unit_price_df: pd.DataFrame,
    qty_df: pd.DataFrame,
    sales_df: pd.DataFrame,
    years,
    all_months,
    sent_rows: list | None = None,
) -> pd.DataFrame:
    """출고가 없는 달의 단가를 공문 인상단가로 채운다. 출고가 있으면 매출 단가를 유지한다."""
    if unit_price_df is None or unit_price_df.empty:
        return unit_price_df
    if sales_df is None or sales_df.empty or "거래처" not in sales_df.columns:
        return unit_price_df
    client_names = {
        str(v).strip() for v in sales_df["거래처"].dropna().astype(str).tolist() if str(v).strip()
    }
    if len(client_names) != 1:
        return unit_price_df
    letters = sent_increase_price_rows(sent_rows)
    if not letters:
        return unit_price_df
    client_norms = {
        _norm_name(v)
        for v in sales_df["거래처"].dropna().astype(str).tolist()
        if _norm_name(v)
    }
    if "거래처_원본" in sales_df.columns:
        client_norms |= {
            _norm_name(v)
            for v in sales_df["거래처_원본"].dropna().astype(str).tolist()
            if _norm_name(v)
        }
    by_item: dict[str, dict] = {}
    for row in letters:
        resolved = resolve_sales_client_name(row["client"], sales_df) or row["client"]
        if _norm_name(row["client"]) not in client_norms and _norm_name(resolved) not in client_norms:
            continue
        name = str(row["품목명"])
        prev = by_item.get(name)
        if prev is not None and str(prev.get("ts") or "") > str(row.get("ts") or ""):
            continue
        by_item[name] = {
            "ts": str(row.get("ts") or ""),
            "yyyymm": int(row["yyyymm"] or 0),
            "price": float(row["인상적용단가"]),
            "old": float(row.get("기존단가") or 0),
            "check_old": bool(row.get("기존확인")),
        }
    if not by_item:
        return unit_price_df
    out = unit_price_df.copy()
    chron = [
        f"{str(yr)[2:]}년 {m}"
        for yr in sorted(str(y) for y in years)
        for m in all_months
    ]
    needed = set()
    for info in by_item.values():
        yyyymm = int(info.get("yyyymm") or 0)
        if not yyyymm:
            continue
        needed.add(f"{str(yyyymm)[2:4]}년 {int(str(yyyymm)[4:6]):02d}월")
    new_cols = [c for c in needed if c not in out.columns]
    for col in new_cols:
        out[col] = 0.0
        if qty_df is not None and col not in qty_df.columns:
            qty_df = qty_df.copy()
            qty_df[col] = 0.0
    chron = [c for c in chron if c in out.columns]
    new_col_set = set(new_cols)
    for col in chron:
        if col not in new_col_set:
            continue
        prev = ""
        for older in chron:
            if older == col:
                break
            prev = older
        if prev:
            out[col] = out[prev]
    index_names = {str(i) for i in out.index}

    def _targets(letter_name: str) -> list[str]:
        if letter_name in index_names:
            return [letter_name]
        alias = _LETTER_ITEM_ON_DASH.get(letter_name)
        if alias and alias in index_names and letter_name not in index_names:
            return [alias]
        return []

    def _prior_price(item: str, yyyymm: int) -> float:
        last = 0.0
        for col in chron:
            key = _dash_price_col_key(col)
            if not key or key >= yyyymm:
                break
            if item not in out.index or col not in out.columns or pd.isna(out.at[item, col]):
                continue
            val = float(out.at[item, col])
            if val > 0:
                last = val
        return last

    for letter_name, info in by_item.items():
        yyyymm = int(info.get("yyyymm") or 0)
        price = float(info.get("price") or 0)
        if not yyyymm or price <= 0:
            continue
        targets = _targets(letter_name)
        if info.get("check_old"):
            old = float(info.get("old") or 0)
            targets = [item for item in targets if abs(_prior_price(item, yyyymm) - old) <= 1.0]
        for item in targets:
            seen_shipment = False
            for col in chron:
                key = _dash_price_col_key(col)
                if not key or key < yyyymm:
                    continue
                qty = 0.0
                if (
                    qty_df is not None
                    and item in qty_df.index
                    and col in qty_df.columns
                    and pd.notna(qty_df.at[item, col])
                ):
                    qty = float(qty_df.at[item, col])
                if qty > 0:
                    seen_shipment = True
                    continue
                if seen_shipment:
                    continue
                out.at[item, col] = float(price)
    order = [
        f"{str(yr)[2:]}년 {m}"
        for yr in years
        for m in reversed(list(all_months))
        if f"{str(yr)[2:]}년 {m}" in out.columns
    ]
    rest = [c for c in out.columns if c not in order]
    if order:
        out = out[order + rest]
    return out


def load_sent_log() -> pd.DataFrame:
    """파일+이번 세션 기록을 항상 다시 읽는다. 캐시하면 발송 직후 이력이 비어 보인다."""
    cols = _sent_log_columns()
    rows = []
    if os.path.isfile(PI_SENT_LOG):
        try:
            with open(PI_SENT_LOG, "r", encoding="utf-8") as f:
                for line in f:
                    line = line.strip()
                    if not line:
                        continue
                    try:
                        rows.append(json.loads(line))
                    except Exception:
                        continue
        except OSError:
            rows = []
    seen = {
        (
            str(r.get("ts") or ""),
            str(r.get("client") or ""),
            str(r.get("email") or ""),
            str(r.get("subject") or ""),
        )
        for r in rows
        if isinstance(r, dict)
    }
    extra_rows = []
    try:
        extra_rows = list(st.session_state.get("_pi_sent_log_extra") or [])
    except Exception:
        extra_rows = []
    for r in extra_rows:
        if not isinstance(r, dict):
            continue
        key = (
            str(r.get("ts") or ""),
            str(r.get("client") or ""),
            str(r.get("email") or ""),
            str(r.get("subject") or ""),
        )
        if key in seen:
            continue
        seen.add(key)
        rows.append(r)
    if not rows:
        return pd.DataFrame(columns=cols)
    return _sent_log_df_from_rows(rows)


def last_sent_for_client(client: str, log_df: Optional[pd.DataFrame] = None) -> dict:
    """성공 발송만, 가장 최근 1건."""
    if not client:
        return {}
    if log_df is not None:
        return _last_sent_from_df(client, log_df)
    try:
        sig = (PI_SENT_LOG, float(os.path.getmtime(PI_SENT_LOG))) if os.path.isfile(PI_SENT_LOG) else None
    except OSError:
        sig = None
    if sig is None:
        return _last_sent_from_df(client, load_sent_log())
    if _LAST_SENT_MEMO["sig"] != sig:
        _LAST_SENT_MEMO.update(sig=sig, df=load_sent_log(), hits={})
    hits = _LAST_SENT_MEMO["hits"]
    key = str(client)
    if key not in hits:
        hits[key] = _last_sent_from_df(client, _LAST_SENT_MEMO["df"])
    return dict(hits[key])


def _last_sent_from_df(client: str, df: Optional[pd.DataFrame]) -> dict:
    if not client:
        return {}
    if df is None or df.empty:
        return {}
    sub = df[df["client"].astype(str).str.strip() == str(client).strip()]
    if "ok" in sub.columns:
        sub = sub[sub["ok"].astype(str).isin(["True", "true", "1"]) | (sub["ok"] == True)]  # noqa: E712
    if sub.empty:
        return {}
    sub = sub.sort_values("ts")
    last = sub.iloc[-1].to_dict()
    return {
        "date": str(last.get("date") or str(last.get("ts") or "")[:10]),
        "subject": str(last.get("subject") or ""),
        "email": str(last.get("email") or ""),
        "ts": str(last.get("ts") or ""),
    }


def sent_summary_by_client(log_df: Optional[pd.DataFrame] = None) -> pd.DataFrame:
    df = log_df if log_df is not None else load_sent_log()
    if df is None or df.empty:
        return pd.DataFrame(columns=["거래처", "최근발송일", "최근제목", "발송횟수"])
    ok = df[df["ok"].astype(str).isin(["True", "true", "1"]) | (df["ok"] == True)].copy()  # noqa: E712
    if ok.empty:
        return pd.DataFrame(columns=["거래처", "최근발송일", "최근제목", "발송횟수"])
    ok = ok.sort_values("ts")
    rows = []
    for client, g in ok.groupby(ok["client"].astype(str).str.strip()):
        last = g.iloc[-1]
        rows.append(
            {
                "거래처": client,
                "최근발송일": str(last.get("date") or str(last.get("ts") or "")[:10]),
                "최근제목": str(last.get("subject") or ""),
                "발송횟수": int(len(g)),
            }
        )
    return pd.DataFrame(rows).sort_values("최근발송일", ascending=False).reset_index(drop=True)


def _pi_client_search_fold(s: str) -> str:
    """발송이력 검색용. 레이져/레이저 표기 차이를 같게 본다."""
    t = _norm_name(s)
    return t.replace("레이져", "레이저")


def filter_sent_log_by_client(log_df: Optional[pd.DataFrame], query: str) -> pd.DataFrame:
    """거래처명에 검색어가 들어 있는 발송만 남긴다."""
    if log_df is None:
        return pd.DataFrame(columns=_sent_log_columns())
    if log_df.empty or "client" not in log_df.columns:
        return log_df
    q = str(query or "").strip()
    if not q:
        return log_df
    clients = log_df["client"].astype(str)
    mask = clients.str.contains(q, case=False, na=False, regex=False)
    qn = _pi_client_search_fold(q)
    if qn:
        folded = clients.map(_pi_client_search_fold)
        mask = mask | folded.str.contains(qn, case=False, na=False, regex=False)
    return log_df.loc[mask].reset_index(drop=True)


def _pi_json_ready(value: Any) -> Any:
    """임시저장 파일에 넣을 수 있는 값으로 바꾼다."""
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, dict):
        return {str(k): _pi_json_ready(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [_pi_json_ready(v) for v in value]
    if isinstance(value, (str, int, float, bool)) or value is None:
        return value
    item = getattr(value, "item", None)
    if callable(item):
        try:
            return _pi_json_ready(item())
        except Exception:
            pass
    return str(value)


def _pi_restore_letter_kwargs(raw: Any) -> dict:
    """임시저장에 넣어 둔 공문 인자를 발송용으로 되돌린다."""
    if not isinstance(raw, dict):
        return {}
    out = dict(raw)
    send_date = out.get("send_date")
    if isinstance(send_date, str) and send_date.strip():
        try:
            out["send_date"] = date.fromisoformat(send_date.strip()[:10])
        except ValueError:
            out.pop("send_date", None)
    return out


def load_hold_mail(path: str | None = None) -> list[dict]:
    """임시저장 메일. 최신 저장이 앞에 온다."""
    target = path or PI_HOLD_MAIL
    if not os.path.isfile(target):
        return []
    try:
        with open(target, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, json.JSONDecodeError):
        return []
    if not isinstance(data, list):
        return []
    rows = [row for row in data if isinstance(row, dict) and str(row.get("id") or "").strip()]
    rows.sort(key=lambda row: str(row.get("ts") or ""), reverse=True)
    return rows


def save_hold_mail(rows: list[dict], path: str | None = None) -> None:
    """임시저장 목록을 덮어쓴다."""
    target = path or PI_HOLD_MAIL
    _ensure_dirs()
    folder = os.path.dirname(target)
    if folder:
        os.makedirs(folder, exist_ok=True)
    clean = [_pi_json_ready(row) for row in rows if isinstance(row, dict)]
    with open(target, "w", encoding="utf-8") as f:
        json.dump(clean, f, ensure_ascii=False, indent=2)
        f.write("\n")


def append_hold_mail(row: dict, path: str | None = None) -> dict:
    """작성 중인 메일을 임시저장 목록 맨 앞에 넣는다."""
    saved = dict(row)
    saved["id"] = str(saved.get("id") or datetime.now().strftime("%Y%m%d%H%M%S%f"))
    saved["ts"] = str(saved.get("ts") or datetime.now().isoformat(timespec="seconds"))
    saved["send"] = bool(saved.get("send", True))
    rows = [saved] + [one for one in load_hold_mail(path) if str(one.get("id")) != saved["id"]]
    save_hold_mail(rows[:200], path)
    return saved


def update_hold_mail(hold_id: str, changes: dict, path: str | None = None) -> dict | None:
    """연 임시저장의 제목·수신·본문·거래처를 바꾼다. 같은 메일이고, 새 줄은 만들지 않는다."""
    target = str(hold_id or "").strip()
    if not target or not isinstance(changes, dict):
        return None
    found = None
    for row in load_hold_mail(path):
        if str(row.get("id") or "") == target:
            found = dict(row)
            break
    if found is None:
        return None
    for key in ("subject", "body", "to", "cc", "client", "staff", "pdf_name"):
        if key in changes:
            found[key] = str(changes.get(key) or "")
    if "attach_letter" in changes:
        found["attach_letter"] = bool(changes.get("attach_letter"))
    if "letter_kwargs" in changes and isinstance(changes.get("letter_kwargs"), dict):
        found["letter_kwargs"] = dict(changes.get("letter_kwargs") or {})
    if "extra_files" in changes and isinstance(changes.get("extra_files"), list):
        found["extra_files"] = [
            dict(one) for one in changes.get("extra_files") or [] if isinstance(one, dict)
        ]
    found["id"] = target
    found["ts"] = datetime.now().isoformat(timespec="microseconds")
    return append_hold_mail(found, path)


def delete_hold_mail(hold_id: str, path: str | None = None) -> bool:
    """임시저장 한 통을 목록에서 뺀다."""
    target = str(hold_id or "").strip()
    if not target:
        return False
    rows = load_hold_mail(path)
    remain = [row for row in rows if str(row.get("id") or "") != target]
    if len(remain) == len(rows):
        return False
    save_hold_mail(remain, path)
    _delete_hold_extra_files(target, path)
    return True


def _hold_files_root(path: str | None = None) -> str:
    """임시저장 첨부 폴더. 시험에서는 임시저장 파일 옆에 둔다."""
    if path:
        return os.path.join(os.path.dirname(os.path.abspath(path)), "hold_files")
    return PI_HOLD_FILES


def _hold_files_dir(hold_id: str, path: str | None = None) -> str:
    safe = re.sub(r"[^0-9A-Za-z_-]", "_", str(hold_id or "").strip()) or "hold"
    return os.path.join(_hold_files_root(path), safe)


def _safe_hold_attach_name(name: str) -> str:
    base = os.path.basename(str(name or "").replace("\\", "/")).strip() or "attachment.bin"
    return base[:180]


def _delete_hold_extra_files(hold_id: str, path: str | None = None) -> None:
    folder = _hold_files_dir(hold_id, path)
    if not os.path.isdir(folder):
        return
    for name in os.listdir(folder):
        one = os.path.join(folder, name)
        try:
            if os.path.isfile(one):
                os.remove(one)
        except OSError:
            continue
    try:
        os.rmdir(folder)
    except OSError:
        return


def write_hold_extra_files(
    hold_id: str,
    files: list[tuple[str, bytes]],
    path: str | None = None,
) -> list[dict]:
    """임시저장 추가 첨부를 파일로 남긴다. 같은 메일의 이전 첨부는 이 목록으로 바꾼다."""
    target = str(hold_id or "").strip()
    if not target:
        return []
    _delete_hold_extra_files(target, path)
    folder = _hold_files_dir(target, path)
    os.makedirs(folder, exist_ok=True)
    meta: list[dict] = []
    for idx, (name, data) in enumerate(files or []):
        raw = bytes(data or b"")
        if not raw:
            continue
        shown = _safe_hold_attach_name(name)
        stored = f"{idx}_{shown}"
        dest = os.path.join(folder, stored)
        with open(dest, "wb") as f:
            f.write(raw)
        meta.append({"name": shown, "stored": stored})
    if not meta:
        _delete_hold_extra_files(target, path)
    return meta


def load_hold_extra_files(row: dict | None, path: str | None = None) -> list[tuple[str, bytes]]:
    """임시저장에 남겨 둔 추가 첨부. 파일이 없으면 그 줄은 건너뛴다."""
    if not isinstance(row, dict):
        return []
    hold_id = str(row.get("id") or "").strip()
    meta = row.get("extra_files")
    if not hold_id or not isinstance(meta, list):
        return []
    folder = _hold_files_dir(hold_id, path)
    out: list[tuple[str, bytes]] = []
    for one in meta:
        if not isinstance(one, dict):
            continue
        stored = os.path.basename(str(one.get("stored") or ""))
        shown = _safe_hold_attach_name(str(one.get("name") or stored))
        if not stored:
            continue
        dest = os.path.join(folder, stored)
        if not os.path.isfile(dest):
            continue
        try:
            with open(dest, "rb") as f:
                data = f.read()
        except OSError:
            continue
        if data:
            out.append((shown, data))
    return out


def resolve_hold_client(
    *,
    client: str = "",
    letter_kwargs: dict | None = None,
    to: str = "",
    picked: list[str] | None = None,
) -> str:
    """임시저장 거래처명. 고른 거래처·공문 거래처를 우선하고, 없을 때만 수신메일로 찾는다."""
    names = _norm_client_list(picked)
    if names:
        return ", ".join(names)
    letter_who = str((letter_kwargs or {}).get("client") or "").strip()
    if letter_who and letter_who != "일반메일":
        return letter_who
    who = str(client or "").strip()
    if who and who != "일반메일":
        return who
    named = client_names_for_emails(to)
    if named:
        return named
    return who or "일반메일"


def save_compose_hold(
    *,
    edit_id: str = "",
    subject: str = "",
    body: str = "",
    to: str = "",
    cc: str = "",
    client: str = "",
    staff: str = "",
    attach_letter: bool = False,
    pdf_name: str = "",
    letter_kwargs: dict | None = None,
    picked: list[str] | None = None,
    extra_files: list[tuple[str, bytes]] | None = None,
    path: str | None = None,
) -> tuple[dict, bool]:
    """처음이면 새 임시저장, 수정 중이면 그 메일을 덮어쓴다."""
    who = resolve_hold_client(
        client=client,
        letter_kwargs=letter_kwargs,
        to=to,
        picked=picked,
    )
    fields = {
        "subject": str(subject or "").strip() or "(제목 없음)",
        "body": str(body or ""),
        "to": str(to or ""),
        "cc": str(cc or ""),
        "client": who,
        "staff": str(staff or ""),
        "attach_letter": bool(attach_letter),
        "pdf_name": str(pdf_name or "공문.pdf"),
        "letter_kwargs": letter_kwargs or {},
    }
    target = str(edit_id or "").strip()
    if target:
        saved = update_hold_mail(target, fields, path)
        if saved is not None:
            if extra_files is not None:
                meta = write_hold_extra_files(str(saved.get("id") or target), extra_files, path)
                saved = update_hold_mail(str(saved.get("id") or target), {"extra_files": meta}, path) or saved
            return saved, True
    saved = append_hold_mail({**fields, "send": True}, path)
    if extra_files:
        meta = write_hold_extra_files(str(saved.get("id") or ""), extra_files, path)
        saved = update_hold_mail(str(saved.get("id") or ""), {"extra_files": meta}, path) or saved
    return saved, False


def _pi_commit_hold_from_screen(path: str | None = None) -> None:
    """임시저장 버튼. 화면을 다시 그리기 전에 파일에 넣는다."""
    if st.session_state.get("_pi_nav_blocked_now"):
        return
    subject = str(st.session_state.get("pi_mail_compose_subject") or "").strip()
    body = _with_mail_signature(str(st.session_state.get("pi_mail_compose_body") or ""))
    to_live, cc_live = compose_addrs_from_fields(
        str(st.session_state.get("pi_single_email") or ""),
        str(st.session_state.get("pi_single_cc") or ""),
    )
    draft = dict(st.session_state.get("pi_mail_draft") or {})
    to_addr = to_live or join_recipient_emails([str(draft.get("to") or "")])
    cc_addr = cc_live or join_recipient_emails([str(draft.get("cc") or "")])
    if not subject and not to_addr:
        st.session_state["pi_hold_save_error"] = "임시저장하려면 메일 제목 또는 수신자를 입력하세요."
        return
    st.session_state.pop("pi_hold_save_error", None)
    pack = dict(st.session_state.get("_pi_left_pack") or {})
    letter_kwargs = _pi_json_ready(dict(pack.get("letter_kwargs") or {}))
    edit_id = str(st.session_state.get("pi_hold_editing_id") or "").strip()
    picked_now = _pi_selected_clients() or _norm_client_list(pack.get("picked"))
    if to_addr and picked_now:
        _pi_bind_manual_emails_to_selected(to_addr, picked_now, note="임시저장 수동수신")
    hold_client = resolve_hold_client(
        client=str(pack.get("client") or draft.get("client") or ""),
        letter_kwargs=letter_kwargs if isinstance(letter_kwargs, dict) else {},
        to=to_addr,
        picked=picked_now,
    )
    saved, updated = save_compose_hold(
        edit_id=edit_id,
        subject=subject,
        body=body,
        to=to_addr,
        cc=cc_addr or str(draft.get("cc") or ""),
        client=hold_client,
        staff=str(draft.get("staff") or pack.get("staff") or ""),
        attach_letter=bool(st.session_state.get("pi_mail_attach_letter")),
        pdf_name=str(pack.get("pdf_name") or draft.get("pdf_name") or "공문.pdf"),
        letter_kwargs=letter_kwargs if isinstance(letter_kwargs, dict) else {},
        picked=picked_now,
        extra_files=_pi_compose_extra_attachments(),
        path=path,
    )
    if updated:
        draft_now = dict(st.session_state.get("pi_mail_draft") or {})
        draft_now["hold_id"] = str(saved.get("id") or edit_id)
        draft_now["subject"] = str(saved.get("subject") or "")
        draft_now["body"] = _strip_mail_signature(str(saved.get("body") or ""))
        st.session_state["pi_mail_draft"] = draft_now
        st.session_state["pi_hold_editing_id"] = str(saved.get("id") or edit_id)
        save_compose_live(draft_now)
    else:
        st.session_state.pop("pi_hold_editing_id", None)
    st.session_state["pi_fresh_mail"] = True
    st.session_state["pi_hold_rev"] = int(st.session_state.get("pi_hold_rev") or 0) + 1
    st.session_state["pi_hold_flash"] = hold_mail_label(saved)
    st.session_state["pi_hold_show"] = True


def client_names_for_emails(raw: str, mail_df: pd.DataFrame | None = None) -> str:
    """수신 메일로 연락처의 거래처 이름을 찾는다."""
    emails = {e.lower() for e in split_email_addrs(raw)}
    if not emails:
        return ""
    if mail_df is None:
        try:
            mail_df = load_mail_contacts()
        except Exception:
            return ""
    if mail_df is None or getattr(mail_df, "empty", True):
        return ""
    found: list[str] = []
    seen: set[str] = set()
    for raw_name, _n, _c, em, _pc in _mail_index(mail_df):
        if str(em or "").strip().lower() not in emails:
            continue
        name = str(raw_name or "").strip()
        if not name or name in seen:
            continue
        seen.add(name)
        found.append(name)
    return ", ".join(found)


def hold_recipient_label(row: dict, mail_df: pd.DataFrame | None = None) -> str:
    """임시저장 수신자. 거래처가 없으면 연락처에서 이름을 붙인다."""
    email = str(row.get("to") or "").strip() or "(수신 없음)"
    client = str(row.get("client") or "").strip()
    if not client or client == "일반메일":
        client = client_names_for_emails(str(row.get("to") or ""), mail_df)
    if not client:
        return email
    return f"{client} · {email}"


def hold_letter_preview_fields(row: dict) -> dict | None:
    """임시저장·발송이력 행에서 첨부 공문 미리보기용 필드. 공문이 없으면 None."""
    if row is None:
        return None
    if not isinstance(row, dict):
        try:
            row = dict(row)
        except Exception:
            return None
    raw_kw = row.get("letter_kwargs")
    if isinstance(raw_kw, str) and raw_kw.strip():
        try:
            raw_kw = json.loads(raw_kw)
        except Exception:
            raw_kw = {}
    kw = _pi_restore_letter_kwargs(raw_kw)
    paras = kw.get("letter_paras") if isinstance(kw.get("letter_paras"), dict) else {}
    letter_body = _letter_paras_to_body_text(paras)
    if not str(letter_body or "").strip():
        letter_body = str(kw.get("body") or "").strip()
    items = list(kw.get("items") or []) if isinstance(kw.get("items"), list) else []
    attach_flag = row.get("attach_letter")
    attach_on = str(attach_flag).lower() in ("true", "1") or attach_flag is True
    has_letter = attach_on or bool(paras) or bool(items) or bool(
        str(kw.get("title") or "").strip()
    ) or bool(str(letter_body or "").strip())
    if not has_letter:
        return None
    send_date = kw.get("send_date")
    if not isinstance(send_date, date):
        send_date = date.today()
    return {
        "client": str(kw.get("client") or row.get("client") or "").strip(),
        "title": str(kw.get("title") or "").strip(),
        "doc_no": str(kw.get("doc_no") or "").strip(),
        "send_date": send_date,
        "effective_s": str(kw.get("effective") or "").strip(),
        "letter_body": letter_body,
        "items": items,
        "letter_kwargs": kw,
    }


def _pi_hist_letter_title(subject: str) -> str:
    title = str(subject or "").strip()
    for prefix in ("[신일가스] ", "[신일가스]"):
        if title.startswith(prefix):
            return title[len(prefix) :].strip() or title
    return title


def _pi_preview_has_price_items(items) -> bool:
    return any(
        str((it or {}).get("품목명") or "").strip()
        for it in (items or [])
        if isinstance(it, dict)
    )


def _pi_items_have_raise(items) -> bool:
    """인상단가가 기존과 다른 행이 있으면 True. 매출 추정(동일 단가)과 구분한다."""
    for it in items or []:
        if not isinstance(it, dict):
            continue
        if not str(it.get("품목명") or "").strip():
            continue
        try:
            old = float(it.get("기존단가") or 0)
            new = float(it.get("인상적용단가") or 0)
        except (TypeError, ValueError):
            continue
        if abs(new - old) > 1e-9:
            return True
    return False


def _pi_hist_price_items(client: str) -> list[dict]:
    """발송 로그에 단가가 없을 때만 쓴다.

    보낸 인상단가와 같은 값만 허용한다.
    - 세션에 인상≠기존으로 남아 있는 표
    - 아직 남은 임시저장의 같은 거래처 표
    매출 단가(기존=인상)로 채우지 않는다.
    """
    who = str(client or "").strip()
    if not who:
        return []
    want = _norm_name(who)

    def _usable(raw) -> list[dict]:
        if not isinstance(raw, list):
            return []
        rows = _selected_items(_normalize_items_selection(list(raw)))
        if not _pi_preview_has_price_items(rows):
            return []
        if not _pi_items_have_raise(rows):
            return []
        return rows

    try:
        key = _items_key(who)
        found = _usable(st.session_state.get(key))
        if found:
            return found
    except Exception:
        pass
    try:
        for row in load_hold_mail():
            if _norm_name(str(row.get("client") or "")) != want:
                continue
            kw = row.get("letter_kwargs")
            if isinstance(kw, str) and kw.strip():
                try:
                    kw = json.loads(kw)
                except Exception:
                    kw = {}
            if not isinstance(kw, dict):
                continue
            found = _usable(kw.get("items"))
            if found:
                return found
    except Exception:
        pass
    return []


_PI_BODY_PRICE_RE = re.compile(
    r"^[·•\-\*]\s*(.+?)\s*:\s*([\d,]+)\s*원\s*(?:➠|➡|→|->)\s*([\d,]+)\s*원\s*$"
)
_PI_BODY_EFFECTIVE_RE = re.compile(
    r"시행일\s*:\s*(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일"
)


def _pi_parse_mail_price_lines(body: str) -> tuple[list[dict], str]:
    """메일 본문의 `· 품목: 기존원 ➠ 인상원` 줄을 공문 단가표로 만든다.

    기존단가와 인상단가가 같아도 보낸 표이므로 그대로 둔다.
    """
    items: list[dict] = []
    text = str(body or "")
    for line in text.splitlines():
        matched = _PI_BODY_PRICE_RE.match(line.strip())
        if not matched:
            continue
        name = matched.group(1).strip()
        if not name:
            continue
        old = float(matched.group(2).replace(",", ""))
        new = float(matched.group(3).replace(",", ""))
        items.append(
            {
                "선택": True,
                "품목명": name,
                "기존단가": old,
                "월평균사용량": 0.0,
                "인상적용단가": new,
                "비고": "",
            }
        )
    effective = ""
    found_date = _PI_BODY_EFFECTIVE_RE.search(text)
    if found_date:
        effective = (
            f"{int(found_date.group(1)):04d}-"
            f"{int(found_date.group(2)):02d}-"
            f"{int(found_date.group(3)):02d}"
        )
    return items, effective


def _pi_normalize_preview_items(
    preview: dict | None, *, client: str = ""
) -> dict | None:
    """발송에 저장된 단가표를 쓰고, 없으면 그 메일 본문에 적힌 단가만 올린다."""
    if not preview:
        return preview
    out = dict(preview)
    items = [dict(it) for it in (out.get("items") or []) if isinstance(it, dict)]
    estimated = False
    source = ""
    recovered_eff = ""
    if not _pi_preview_has_price_items(items):
        found, recovered_eff = _pi_parse_mail_price_lines(str(out.get("source_body") or ""))
        if found:
            items = found
            source = "body"
        else:
            filled = _pi_hist_price_items(str(out.get("client") or client or ""))
            if filled:
                items = [dict(it) for it in filled]
                estimated = True
                source = "raise"
    out["items"] = items
    out["items_missing"] = not _pi_preview_has_price_items(items)
    out["items_estimated"] = bool(estimated and not out["items_missing"])
    out["items_source"] = source if not out["items_missing"] else ""
    if recovered_eff and not str(out.get("effective_s") or "").strip():
        out["effective_s"] = recovered_eff
    kw = dict(out.get("letter_kwargs") or {})
    kw["items"] = items
    if not str(kw.get("effective") or "").strip() and str(out.get("effective_s") or "").strip():
        kw["effective"] = out["effective_s"]
    out["letter_kwargs"] = kw
    return out


def sent_letter_preview_fields(row) -> dict | None:
    """발송이력용 공문 미리보기.

    단가표는 그 발송에 저장된 표를 우선하고, 없으면 그 메일 본문에 적힌 단가만 붙인다.
    다른 발송이나 매출 단가로 채우지 않는다.
    """
    client_hint = ""
    source_body = ""
    try:
        client_hint = str((row or {}).get("client") or "").strip()
    except Exception:
        client_hint = ""
    try:
        raw_row = dict(row) if row is not None and not isinstance(row, dict) else (row or {})
        source_body = _strip_mail_signature(_sent_log_body_text(raw_row.get("body")))
    except Exception:
        source_body = ""

    def _done(preview: dict | None) -> dict | None:
        if preview is not None:
            preview = dict(preview)
            preview["source_body"] = source_body
        return _pi_normalize_preview_items(preview, client=client_hint)

    preview = hold_letter_preview_fields(row)
    if preview is not None and str(preview.get("letter_body") or "").strip():
        return _done(preview)
    if row is None:
        return None
    try:
        data = dict(row) if not isinstance(row, dict) else row
    except Exception:
        return _done(preview)
    mail_body = _strip_mail_signature(_sent_log_body_text(data.get("body")))
    if not mail_body.strip():
        return _done(preview)
    client = str(data.get("client") or "").strip()
    title = _pi_hist_letter_title(str(data.get("subject") or ""))
    send_date = date.today()
    raw_date = str(data.get("date") or data.get("ts") or "")[:10]
    if raw_date:
        try:
            send_date = date.fromisoformat(raw_date)
        except ValueError:
            pass
    paras = _body_text_to_paras(mail_body)
    letter_body = _letter_paras_to_body_text(paras) or mail_body
    items: list[dict] = []
    kw = {
        "client": client,
        "title": title,
        "doc_no": "",
        "send_date": send_date.isoformat(),
        "effective": "",
        "letter_paras": paras,
        "items": items,
        "body": letter_body,
    }
    return _pi_normalize_preview_items(
        {
            "client": client,
            "title": title,
            "doc_no": "",
            "send_date": send_date,
            "effective_s": "",
            "letter_body": letter_body,
            "items": items,
            "letter_kwargs": kw,
            "from_mail_body": True,
            "source_body": mail_body,
        },
    )


def hold_mail_label(row: dict) -> str:
    """임시저장 목록에서 제목과 수신자로 구분한다."""
    subject = str(row.get("subject") or "").strip() or "(제목 없음)"
    who = hold_recipient_label(row)
    when = str(row.get("ts") or "")[:16].replace("T", " ")
    label = f"{subject} · {who}"
    if when:
        label = f"{label} · {when}"
    return label


def _sent_log_body_text(value) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    text = str(value).strip()
    if text.lower() == "nan":
        return ""
    return text


def _sent_history_show(log_df: pd.DataFrame) -> pd.DataFrame:
    show = log_df.copy()
    show["ok"] = show["ok"].map(
        lambda x: "✅" if str(x) in ("True", "true", "1") or x is True else "❌"
    )
    show = show.rename(
        columns={
            "date": "발송일",
            "client": "거래처",
            "email": "이메일",
            "subject": "제목",
            "mode": "모드",
            "staff": "담당자",
            "items": "품목수",
            "msg": "결과",
            "ts": "시각",
        }
    )
    cols = ["발송일", "거래처", "제목", "이메일", "ok", "모드", "담당자", "품목수", "결과", "시각"]
    return show[cols]


def _pi_dataframe_selected_rows(state) -> list[int]:
    """st.dataframe on_select 결과/세션 상태에서 선택된 행 번호."""
    if state is None:
        return []
    try:
        if isinstance(state, dict):
            sel = state.get("selection") or {}
            rows = sel.get("rows") if isinstance(sel, dict) else []
        else:
            sel = getattr(state, "selection", None)
            if sel is None:
                return []
            rows = sel.get("rows") if isinstance(sel, dict) else getattr(sel, "rows", None)
        return [int(x) for x in list(rows or [])]
    except Exception:
        return []


def _pi_sheet_col_width(ws, col_idx: int) -> float:
    """열 너비. 구간으로 묶인 열은 그 구간의 너비를 쓴다."""
    best = None
    for dim in ws.column_dimensions.values():
        if dim.min is None or dim.max is None or dim.width is None:
            continue
        if dim.min <= col_idx <= dim.max:
            span = dim.max - dim.min
            if best is None or span < best[0]:
                best = (span, float(dim.width))
    if best:
        return best[1]
    return float(ws.sheet_format.defaultColWidth or 8.43)


def _pi_excel_width_px(width: float) -> int:
    """엑셀 열 너비 → px. 양식 기본 글꼴(맑은 고딕 11) 숫자 너비 기준."""
    w = float(width or 0)
    mdw = 9
    return max(1, int(((256 * w + int(128 / 7)) / 256) * mdw))


def _pi_row_height_pt(ws, row: int) -> float:
    """행 높이(pt). 0은 접힌 행이다. 비어 있을 때만 시트 기본 높이를 쓴다."""
    height = ws.row_dimensions[row].height
    if height is None:
        return float(ws.sheet_format.defaultRowHeight or 15)
    return float(height)


def _pi_row_height_px(ws, row: int) -> int:
    return max(0, int(round(_pi_row_height_pt(ws, row) * 96 / 72)))


def _pi_mm_pt(mm: float) -> float:
    """보낸 공문 PDF(mm)와 같은 길이를 엑셀 행 높이(pt)로."""
    return float(mm) * 72.0 / 25.4


def _pi_print_bounds(ws) -> tuple[int, int, int, int]:
    """인쇄 영역. 없으면 양식 기본 C2:AA 마지막 행."""
    from openpyxl.utils import range_boundaries

    area = str(ws.print_area or "").split("!")[-1].replace("$", "")
    if ":" in area:
        min_c, min_r, max_c, max_r = range_boundaries(area)
        return int(min_c), int(min_r), int(max_c), int(max_r)
    return 3, 2, 27, int(ws.max_row or 43)


def _pi_restore_template_body_heights(ws, template_path: str) -> None:
    """단가표 때문에 줄인 본문 행 높이를 양식 높이로 되돌린다."""
    if load_workbook is None or not template_path or not os.path.isfile(template_path):
        return
    src = load_workbook(template_path)
    try:
        base = src.active
        for row in range(16, 35):
            height = base.row_dimensions[row].height
            if height:
                ws.row_dimensions[row].height = height
    finally:
        src.close()


def _pi_body_line_count(text: str, width_px: float, font_pt: float) -> int:
    """칸 너비에 들어가는 줄 수. 미리 잘라 넣지 않고 높이만 잡는다."""
    em = float(font_pt) * 96 / 72
    per_line = max(12.0, float(width_px) / em)
    units = 0.0
    for ch in str(text or ""):
        units += 0.55 if ord(ch) < 128 else 0.86
    return max(1, int((units + per_line - 1) // per_line))


def _pi_write_print_body(ws, text: str, min_c: int, max_c: int) -> None:
    """본문은 단가표와 같은 글자. 칸 오른쪽 끝까지 두고, 문단 간격만 고정한다.

    줄을 미리 끊어 넣으면 글자가 칸보다 일찍 끝나고 오른쪽에 빈칸이 생긴다.
    """
    width_px = sum(
        _pi_excel_width_px(_pi_sheet_col_width(ws, col)) for col in range(min_c, max_c + 1)
    )
    # 단가표도 10pt지만 칸 안에서 더 커 보인다. 본문은 12pt로 맞춘다.
    font_pt = 12.0
    line_h = font_pt * 1.25
    gap_h = _pi_mm_pt(_PI_SECTION_GAP)
    paras = [p.strip() for p in _pi_flow_letter_body(text).splitlines() if p.strip()]
    for row in range(16, 35):
        try:
            ws.cell(row, 3).value = None
        except Exception:
            pass
    row = 16
    for idx, para in enumerate(paras):
        if row > 34:
            return
        cell = ws.cell(row, 3, para)
        cell.font = Font(name="맑은 고딕", size=font_pt)
        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        lines = _pi_body_line_count(para, width_px, font_pt)
        ws.row_dimensions[row].height = max(line_h, lines * line_h)
        row += 1
        if idx < len(paras) - 1 and row <= 34:
            ws.row_dimensions[row].height = gap_h
            row += 1
    # 양식에 남아 있던 빈 문단 높이가 단가표를 아래로 밀지 않게 접는다.
    for blank in range(row, 35):
        ws.row_dimensions[blank].height = 0


def _pi_print_content_height_pt(ws) -> float:
    """A4에 배율까지 반영한 인쇄 가능 높이. 시트 행 높이 합이 이 값이면 한 장이다."""
    margins = ws.page_margins
    top = float(margins.top if margins.top is not None else 0.7480314960629921)
    bottom = float(margins.bottom if margins.bottom is not None else 0.7480314960629921)
    scale_raw = ws.page_setup.scale
    try:
        scale = float(scale_raw) / 100.0 if scale_raw and float(scale_raw) > 1.5 else float(scale_raw or 88) / 100.0
    except (TypeError, ValueError):
        scale = 0.88
    if not 0.3 <= scale <= 1.5:
        scale = 0.88
    printable = (297.0 / 25.4 - top - bottom) * 72.0
    return printable / scale


def _pi_print_blocks(ws) -> tuple[int, int | None, int | None, int | None, int | None]:
    """본문 마지막 행, 단가표 제목 행, 시행일 행, 대표자 행, 회사명 행."""
    body_last = 15
    table_first = None
    table_last = None
    for row in range(16, int(ws.max_row or 16) + 1):
        value = ws.cell(row, 3).value
        if not isinstance(value, str) or not value.strip():
            continue
        if table_first is None and "단가 조정" in value:
            table_first = row
            continue
        if "시행 일자" in value or "VAT 별도" in value:
            table_last = row
            continue
        if table_first is None:
            body_last = row
    rep_row, company_row = _pi_footer_rows(ws)
    return body_last, table_first, table_last, rep_row, company_row


def _pi_insert_blank_row(ws, at_row: int) -> None:
    ws.insert_rows(at_row, 1)
    _unmerge_row(ws, at_row)
    for col in range(1, 28):
        try:
            ws.cell(at_row, col).value = None
        except Exception:
            pass
    ws.row_dimensions[at_row].height = 1


def _pi_ensure_table_gap_rows(ws) -> None:
    """본문·단가표·로고가 붙어 있으면 가운데 간격을 둘 빈 행을 하나 만든다."""
    body_last, table_first, table_last, rep_row, _company_row = _pi_print_blocks(ws)
    if table_first and table_first <= body_last + 1:
        _pi_insert_blank_row(ws, table_first)
        body_last, table_first, table_last, rep_row, _company_row = _pi_print_blocks(ws)
    if table_last and rep_row and rep_row <= table_last + 1:
        _pi_insert_blank_row(ws, rep_row)


def _pi_center_table_between_body_and_logo(ws) -> None:
    """단가표를 본문과 하단 로고 사이 남은 칸의 정중앙에 둔다.

    로고 줄 높이를 양식대로 되돌린 뒤에 호출한다. 그 전에 재면
    로고 높이가 빠진 만큼 간격이 커져 한 장을 넘긴다.
    빈 줄을 접어 표를 본문이나 로고에 붙이지 않는다.
    """
    body_last, table_first, table_last, rep_row, company_row = _pi_print_blocks(ws)
    if not table_first or not table_last or not rep_row or not company_row:
        return
    if table_first <= body_last or rep_row <= table_last:
        return
    min_c, min_r, _max_c, _max_r = _pi_print_bounds(ws)
    del min_c
    above = range(body_last + 1, table_first)
    below = range(table_last + 1, rep_row)
    used = 0.0
    for row in range(min_r, company_row + 1):
        if row in above or row in below:
            continue
        used += _pi_row_height_pt(ws, row)
    each = max(12.0, (_pi_print_content_height_pt(ws) - used) / 2.0)

    def _apply(rows: range, target: float) -> None:
        found = list(rows)
        if not found:
            return
        ws.row_dimensions[found[0]].height = target
        for row in found[1:]:
            ws.row_dimensions[row].height = 0

    _apply(above, each)
    _apply(below, each)


def _pi_footer_rows(ws) -> tuple[int | None, int | None]:
    """대표자 행, 회사명 행."""
    rep_row = None
    company_row = None
    for row in range(1, int(ws.max_row or 1) + 1):
        for col in range(1, 28):
            value = ws.cell(row, col).value
            if not isinstance(value, str):
                continue
            if rep_row is None and "대표자" in value:
                rep_row = row
            if company_row is None and "신 일 가 스" in value:
                company_row = row
        if rep_row and company_row:
            break
    return rep_row, company_row


def _pi_restore_footer_merges(ws) -> None:
    """행 삽입으로 풀린 대표자·회사명 병합을 양식대로 다시 붙인다."""
    rep_row, company_row = _pi_footer_rows(ws)
    if rep_row:
        # 병합 칸 안에 대표자 글자가 따로 들어 있다. 병합을 풀면 그 글자가 지워진다.
        kept = ""
        for col in range(1, 28):
            value = ws.cell(rep_row, col).value
            if isinstance(value, str) and "대표자" in value:
                kept = value
                break
        _unmerge_row(ws, rep_row)
        for col in range(3, 16):
            value = ws.cell(rep_row, col).value
            if isinstance(value, str) and not value.strip():
                ws.cell(rep_row, col).value = None
        try:
            ws.merge_cells(start_row=rep_row, start_column=16, end_row=rep_row, end_column=27)
        except Exception:
            pass
        name = ws.cell(rep_row, 16)
        if kept:
            name.value = kept
        name.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
    if company_row and rep_row and company_row - 1 > rep_row:
        line = company_row - 1
        _unmerge_row(ws, line)
        try:
            ws.merge_cells(start_row=line, start_column=3, end_row=line, end_column=27)
        except Exception:
            pass
        rule = Border(bottom=Side(style="thin", color="B4B4B4"))
        for col in range(3, 28):
            try:
                ws.cell(line, col).border = rule
                ws.cell(line, col).value = None
            except Exception:
                pass
    if company_row:
        _unmerge_row(ws, company_row)
        try:
            ws.merge_cells(start_row=company_row, start_column=3, end_row=company_row, end_column=27)
        except Exception:
            pass
        title = ws.cell(company_row, 3)
        title.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)


def _pi_move_footer_images(ws, template_path: str) -> None:
    """하단 로고·도장을 대표자 줄에 두고, 그 줄 높이는 양식과 같게 둔다."""
    rep_row, company_row = _pi_footer_rows(ws)
    if not rep_row:
        return
    rep_h, line_h, name_h = 54.0, 18.0, 22.5
    if load_workbook is not None and template_path and os.path.isfile(template_path):
        src = load_workbook(template_path)
        try:
            base = src.active
            if base.row_dimensions[41].height:
                rep_h = float(base.row_dimensions[41].height)
            if base.row_dimensions[42].height:
                line_h = float(base.row_dimensions[42].height)
            if base.row_dimensions[43].height:
                name_h = float(base.row_dimensions[43].height)
        finally:
            src.close()
    ws.row_dimensions[rep_row].height = rep_h
    if company_row and company_row - 1 > rep_row:
        ws.row_dimensions[company_row - 1].height = line_h
    if company_row:
        ws.row_dimensions[company_row].height = name_h
    for img in getattr(ws, "_images", []) or []:
        anchor = getattr(img, "anchor", None)
        origin = getattr(anchor, "_from", None)
        if origin is None or int(origin.row) <= 5:
            continue
        origin.row = max(0, rep_row - 1)
        if int(origin.col) >= 15:
            # 도장 중심을 대표자 글자 중심에 맞춘다. 도장이 줄보다 커서 시작점은 글자 위다.
            cy = int(getattr(getattr(anchor, "ext", None), "cy", 0) or 0)
            stamp_pt = (cy / 12700.0) if cy else 69.0
            origin.rowOff = int(round((rep_h - stamp_pt) / 2.0 * 12700))
        else:
            origin.rowOff = 0


def _pi_extend_print_area(ws) -> tuple[int, int, int, int]:
    """회사명까지 인쇄 영역에 포함한다."""
    from openpyxl.utils import get_column_letter

    min_c, min_r, max_c, max_r = _pi_print_bounds(ws)
    last = max_r
    for row in range(int(ws.max_row or max_r), min_r - 1, -1):
        if any(ws.cell(row, col).value not in (None, "") for col in range(min_c, max_c + 1)):
            last = max(last, row)
            break
    ws.print_area = f"{get_column_letter(min_c)}{min_r}:{get_column_letter(max_c)}{last}"
    return min_c, min_r, max_c, last


def _pi_prepare_letter_print_sheet(ws, *, template_path: str, letter_body: str, doc_no: str) -> None:
    """인쇄용 시트. 본문은 보낸 공문, 배율·여백·로고 자리는 양식 그대로."""
    _pi_restore_template_body_heights(ws, template_path)
    min_c, _min_r, max_c, _max_r = _pi_print_bounds(ws)
    _pi_write_print_body(ws, letter_body, min_c, max_c)
    if not str(doc_no or "").strip():
        try:
            current = str(ws["C9"].value or "")
            if current.startswith("문서번호"):
                ws["C9"].value = "문서번호 :"
        except Exception:
            pass
    _pi_ensure_table_gap_rows(ws)
    _pi_move_footer_images(ws, template_path)
    _pi_restore_footer_merges(ws)
    _pi_center_table_between_body_and_logo(ws)
    _pi_extend_print_area(ws)


def _pi_css_color(rgb: Any) -> str:
    text = str(rgb or "")
    if text.lower() in ("", "none", "00000000"):
        return ""
    if len(text) == 8:
        text = text[2:]
    if len(text) != 6:
        return ""
    return f"#{text}"


def _pi_cell_font_css(cell, scale: float) -> str:
    font = cell.font
    name = str(getattr(font, "name", "") or "굴림체")
    size = float(font.size or 10)
    size = round(size * scale, 2)
    weight = "700" if font.bold else "400"
    color = "#111111"
    try:
        painted = _pi_css_color(getattr(font.color, "rgb", None))
        if painted and painted.lower() not in ("#000000",):
            color = painted
    except Exception:
        pass
    stack = f"'{html_lib.escape(name)}','굴림체','GulimChe','굴림','Apple SD Gothic Neo',sans-serif"
    return f"font-family:{stack};font-size:{size}pt;font-weight:{weight};color:{color};"


def _pi_cell_fill_css(cell) -> str:
    try:
        fill = cell.fill
        if not fill or not fill.fgColor:
            return ""
        if getattr(fill.fgColor, "type", None) != "rgb":
            return ""
        color = _pi_css_color(fill.fgColor.rgb)
    except Exception:
        return ""
    if not color or color.lower() in ("#000000", "#ffffff"):
        return ""
    return f"background:{color};"


def _pi_cell_border_css(cell) -> str:
    sides = {"left": "border-left", "right": "border-right", "top": "border-top", "bottom": "border-bottom"}
    parts: list[str] = []
    border = cell.border
    for key, css_name in sides.items():
        side = getattr(border, key, None)
        if not side or not side.style:
            continue
        color = "#64748B"
        try:
            painted = _pi_css_color(getattr(side.color, "rgb", None))
            if painted:
                color = painted
        except Exception:
            pass
        parts.append(f"{css_name}:1px solid {color};")
    return "".join(parts)


def _pi_image_uris(ws) -> list[dict]:
    import base64

    boxes: list[dict] = []
    for img in getattr(ws, "_images", []) or []:
        try:
            raw = img._data()
        except Exception:
            continue
        if not raw:
            continue
        if raw[:8] == b"\x89PNG\r\n\x1a\n":
            mime = "image/png"
        elif raw[:2] == b"\xff\xd8":
            mime = "image/jpeg"
        elif raw[:6] in (b"GIF87a", b"GIF89a"):
            mime = "image/gif"
        else:
            continue
        anchor = img.anchor
        origin = getattr(anchor, "_from", None)
        ext = getattr(anchor, "ext", None)
        if origin is None or ext is None:
            continue
        boxes.append(
            {
                "uri": f"data:{mime};base64,{base64.b64encode(raw).decode('ascii')}",
                "col": int(origin.col),
                "row": int(origin.row),
                "col_off": int(getattr(origin, "colOff", 0) or 0),
                "row_off": int(getattr(origin, "rowOff", 0) or 0),
                "cx": int(getattr(ext, "cx", 0) or 0),
                "cy": int(getattr(ext, "cy", 0) or 0),
            }
        )
    return boxes


def _pi_sheet_print_html(ws) -> tuple[str, int]:
    """양식 시트를 엑셀 인쇄 설정(배율·여백·가운데) 그대로 HTML로 만든다."""
    from openpyxl.utils import get_column_letter

    min_c, min_r, max_c, max_r = _pi_print_bounds(ws)
    scale_raw = ws.page_setup.scale
    try:
        scale = float(scale_raw) / 100.0 if scale_raw and float(scale_raw) > 1.5 else float(scale_raw or 88) / 100.0
    except (TypeError, ValueError):
        scale = 0.88
    if not 0.3 <= scale <= 1.5:
        scale = 0.88
    margins = ws.page_margins
    top = float(margins.top if margins.top is not None else 0.75)
    right = float(margins.right if margins.right is not None else 0.71)
    bottom = float(margins.bottom if margins.bottom is not None else 0.75)
    left = float(margins.left if margins.left is not None else 0.71)
    page_margin = f"{top:.2f}in {right:.2f}in {bottom:.2f}in {left:.2f}in"

    col_px = [
        max(1, int(round(_pi_excel_width_px(_pi_sheet_col_width(ws, col)) * scale)))
        for col in range(min_c, max_c + 1)
    ]
    row_px = [
        max(0, int(round(_pi_row_height_px(ws, row) * scale))) for row in range(min_r, max_r + 1)
    ]
    sheet_w = sum(col_px)
    sheet_h = sum(row_px)

    merge_map: dict[tuple[int, int], tuple[int, int]] = {}
    skip: set[tuple[int, int]] = set()
    for merged in ws.merged_cells.ranges:
        if merged.max_row < min_r or merged.min_row > max_r:
            continue
        if merged.max_col < min_c or merged.min_col > max_c:
            continue
        r1, c1 = max(merged.min_row, min_r), max(merged.min_col, min_c)
        r2, c2 = min(merged.max_row, max_r), min(merged.max_col, max_c)
        merge_map[(r1, c1)] = (r2 - r1 + 1, c2 - c1 + 1)
        for row in range(r1, r2 + 1):
            for col in range(c1, c2 + 1):
                if (row, col) != (r1, c1):
                    skip.add((row, col))

    rows_html: list[str] = []
    for row in range(min_r, max_r + 1):
        if row_px[row - min_r] <= 0:
            continue
        cells: list[str] = []
        for col in range(min_c, max_c + 1):
            if (row, col) in skip:
                continue
            cell = ws.cell(row, col)
            span_r, span_c = merge_map.get((row, col), (1, 1))
            value = cell.value
            text = "" if value is None else str(value)
            align = cell.alignment
            horizontal = align.horizontal or "left"
            vertical = align.vertical or "center"
            if horizontal == "general":
                horizontal = "left"
            if vertical == "center":
                vertical = "middle"
            wrap = bool(align.wrap_text) or "\n" in text
            white = "pre-wrap" if wrap else "nowrap"
            # 본문 줄 높이(12pt × 1.25)와 맞춘다. 단가표 칸은 한 줄이라 그대로 둔다.
            line_css = "1.25" if wrap and not (align.horizontal == "center" and align.vertical in ("center", "middle")) else "1.15"
            c0 = col - min_c
            span_w = sum(col_px[c0 : c0 + span_c])
            span_attr = ""
            if span_r > 1:
                span_attr += f' rowspan="{span_r}"'
            if span_c > 1:
                span_attr += f' colspan="{span_c}"'
            shown = html_lib.escape(text).replace("\n", "<br>")
            style = (
                f"box-sizing:border-box;width:{span_w}px;max-width:{span_w}px;"
                f"{_pi_cell_font_css(cell, scale)}"
                f"text-align:{horizontal};vertical-align:{vertical};"
                f"{_pi_cell_fill_css(cell)}{_pi_cell_border_css(cell)}"
                f"white-space:{white};overflow:hidden;padding:0 2px 0 0;line-height:{line_css};"
            )
            cells.append(f"<td{span_attr} style=\"{style}\">{shown}</td>")
        rows_html.append(
            f'<tr style="height:{row_px[row - min_r]}px;">{"".join(cells)}</tr>'
        )

    images: list[str] = []
    for box in _pi_image_uris(ws):
        anchor_col = box["col"] + 1
        anchor_row = box["row"] + 1
        if anchor_col < min_c or anchor_row < min_r:
            continue
        x = sum(col_px[: max(0, anchor_col - min_c)]) + (box["col_off"] / 9525.0) * scale
        y = sum(row_px[: max(0, anchor_row - min_r)]) + (box["row_off"] / 9525.0) * scale
        iw = max(1, int(round((box["cx"] / 9525.0) * scale)))
        ih = max(1, int(round((box["cy"] / 9525.0) * scale)))
        images.append(
            f'<img alt="" src="{box["uri"]}" style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;'
            f'width:{iw}px;height:{ih}px;">'
        )

    colgroup = "".join(f'<col style="width:{w}px">' for w in col_px)
    pct = int(round(scale * 100))
    # 화면에서는 칸 너비에 맞추고, 인쇄할 때만 엑셀 배율·여백을 쓴다.
    page = f"""<!DOCTYPE html><html><head><meta charset="utf-8"><title>공문 인쇄</title>
<style>
@page {{ size: A4 portrait; margin: {page_margin}; }}
html, body {{ margin:0; padding:0; background:#F8FAFC; }}
.no-print {{ box-sizing:border-box; padding:8px 10px 4px; text-align:center; }}
.no-print button {{ width:100%; max-width:420px; height:40px; border:1px solid #CBD5E1; border-radius:8px; background:#fff; color:#0F172A; font-size:14px; font-weight:600; cursor:pointer; }}
.no-print .hint {{ display:block; margin-top:6px; color:#64748B; font:12px/1.4 sans-serif; }}
.sheet {{ position:relative; width:{sheet_w}px; height:{sheet_h}px; margin:8px auto 12px; background:#fff; }}
.sheet table {{ border-collapse:collapse; table-layout:fixed; width:{sheet_w}px; background:#fff; }}
.sheet td {{ box-sizing:border-box; }}
@media print {{
  html, body {{ background:#fff !important; height:auto !important; }}
  .no-print {{ display:none !important; }}
  #pi-xl-fit {{ height:auto !important; overflow:visible !important; }}
  .sheet {{ transform:none !important; margin:0 auto !important; }}
}}
</style></head>
<body>
<div id="pi-xl-fit">
<div class="sheet" id="pi-xl">
<table><colgroup>{colgroup}</colgroup><tbody>{''.join(rows_html)}</tbody></table>
{''.join(images)}
</div>
</div>
<div class="no-print">
  <button type="button" id="pi-xl-print">인쇄하기</button>
  <span class="hint">원본 엑셀 인쇄 설정입니다 (배율 {pct}%, 여백 동일). 브라우저 인쇄창에서 「용지에 맞춤」을 끄세요.</span>
</div>
<script>
(function(){{
  var sheet = document.getElementById('pi-xl');
  var fitBox = document.getElementById('pi-xl-fit');
  var btn = document.getElementById('pi-xl-print');
  function fit(){{
    if (!sheet) return;
    sheet.style.transform = 'none';
    var frame = window.frameElement;
    var hostW = (frame && frame.clientWidth) ? frame.clientWidth : window.innerWidth;
    var w = sheet.offsetWidth || {sheet_w};
    var s = 1;
    if (hostW && w > hostW - 12) s = (hostW - 12) / w;
    sheet.style.transformOrigin = 'top center';
    sheet.style.transform = 'scale(' + s + ')';
    var visual = Math.ceil((sheet.offsetHeight || {sheet_h}) * s);
    if (fitBox) fitBox.style.height = visual + 'px';
    var h = visual + 78;
    if (frame) {{
      frame.style.height = h + 'px';
      frame.setAttribute('height', String(h));
      var host = frame.parentElement;
      if (host) host.style.height = h + 'px';
    }}
  }}
  function goPrint(){{
    if (sheet) sheet.style.transform = 'none';
    var fire = function(){{
      try {{ window.focus(); window.print(); }} catch (e) {{}}
      setTimeout(fit, 300);
    }};
    if (document.fonts && document.fonts.ready) document.fonts.ready.then(fire).catch(fire);
    else setTimeout(fire, 200);
  }}
  if (btn) btn.addEventListener('click', function(ev){{ ev.preventDefault(); goPrint(); }});
  window.addEventListener('beforeprint', function(){{ if (sheet) sheet.style.transform = 'none'; }});
  if (document.readyState === 'complete') setTimeout(fit, 30);
  else window.addEventListener('load', function(){{ setTimeout(fit, 30); }});
}})();
</script>
</body></html>"""
    del get_column_letter
    return page, int(sheet_h + 78)


def _pi_history_print_kwargs(preview: dict, client: str) -> dict:
    """발송 이력 한 건을 엑셀 공문 인자로 만든다."""
    kw = _pi_restore_letter_kwargs((preview or {}).get("letter_kwargs") or {})
    who = str((preview or {}).get("client") or kw.get("client") or client or "").strip()
    title = str((preview or {}).get("title") or kw.get("title") or "").strip()
    doc_no = str((preview or {}).get("doc_no") or kw.get("doc_no") or "").strip()
    effective = str((preview or {}).get("effective_s") or kw.get("effective") or "").strip()
    items = list((preview or {}).get("items") or kw.get("items") or [])
    send_date = (preview or {}).get("send_date") or kw.get("send_date") or date.today()
    letter_body = str((preview or {}).get("letter_body") or "").strip()
    paras = kw.get("letter_paras") if isinstance(kw.get("letter_paras"), dict) else {}
    if not letter_body:
        letter_body = _letter_paras_to_body_text(paras)
    return {
        "client": who,
        "email": str(kw.get("email") or ""),
        "title": title,
        "body": letter_body,
        "effective": effective,
        "contact": str(kw.get("contact") or "031-366-0799"),
        "items": items,
        "doc_no": doc_no,
        "send_date": send_date,
        "letter_paras": paras,
        "letter_body": letter_body,
    }


def _pi_letter_excel_print_html(preview: dict, client: str = "") -> tuple[str, int]:
    """발송 이력 공문을 양식 엑셀 인쇄 미리보기 HTML로 만든다."""
    fields = _pi_history_print_kwargs(preview, client)
    raw = _build_letter_bytes(
        client=fields["client"],
        email=fields["email"],
        title=fields["title"],
        body=fields["body"],
        effective=fields["effective"],
        contact=fields["contact"],
        items=list(fields["items"] or []),
        doc_no=fields["doc_no"],
        send_date=fields["send_date"] if isinstance(fields["send_date"], date) else date.today(),
        letter_paras=fields["letter_paras"] if fields["letter_paras"] else None,
    )
    if load_workbook is None:
        raise RuntimeError("openpyxl 필요")
    wb = load_workbook(io.BytesIO(raw))
    try:
        ws = wb.active
        _pi_prepare_letter_print_sheet(
            ws,
            template_path=resolve_letter_template(),
            letter_body=str(fields["letter_body"] or ""),
            doc_no=str(fields["doc_no"] or ""),
        )
        return _pi_sheet_print_html(ws)
    finally:
        wb.close()


def _render_pi_history_excel_print(preview: dict, client: str) -> None:
    """발송 이력 첨부 공문. 인쇄는 양식 엑셀 인쇄 미리보기."""
    html, height = _pi_letter_excel_print_html(preview, client)
    st.components.v1.html(html, height=height, scrolling=True)


def _pi_hist_remember_selection() -> None:
    """발송 이력 표에서 줄 선택을 세션에 남긴다 (fragment 안에서도 본문이 열리게)."""
    rows = _pi_dataframe_selected_rows(st.session_state.get("pi_sent_hist_pick"))
    if rows:
        st.session_state["pi_hist_sel_pos"] = int(rows[0])
        st.session_state["pi_hist_sel_q"] = str(st.session_state.get("pi_hist_client_q") or "")


def _render_pi_sent_history() -> None:
    """발송 이력: 거래처 검색, 줄 선택 시 그 메일의 본문.

    fragment 안에서 dataframe 선택이 비는 경우가 있어 fragment를 쓰지 않는다.
    """
    rev = int(st.session_state.get("pi_sent_log_rev") or 0)
    if st.session_state.get("pi_hist_sel_rev") != rev:
        st.session_state["pi_hist_sel_rev"] = rev
        st.session_state.pop("pi_hist_sel_pos", None)
    log_all = load_sent_log()
    st.text_input("거래처 검색", key="pi_hist_client_q", placeholder="거래처명")
    q = str(st.session_state.get("pi_hist_client_q") or "")
    if st.session_state.get("pi_hist_sel_q") != q:
        st.session_state.pop("pi_hist_sel_pos", None)
        st.session_state["pi_hist_sel_q"] = q
    if log_all is None or log_all.empty:
        st.info("발송 이력이 없습니다.")
        return
    log_df = filter_sent_log_by_client(log_all, q).reset_index(drop=True)
    if log_df.empty:
        st.info("해당하는 거래처가 없습니다.")
        return
    summary = sent_summary_by_client(log_df)
    if summary.empty and not q.strip():
        st.info("발송 이력이 없습니다.")
    elif not summary.empty:
        st.markdown("##### 거래처별 최근 발송")
        st.caption("최신 발송이 위에 있습니다.")
        st.dataframe(summary, use_container_width=True, hide_index=True)

    show = _sent_history_show(log_df).reset_index(drop=True)
    st.markdown("##### 전체 이력")
    st.caption("왼쪽 체크 또는 행을 누르면 아래에 메일 본문과 첨부 공문이 같이 열립니다.")
    event = st.dataframe(
        show,
        use_container_width=True,
        hide_index=True,
        height=min(420, 88 + 35 * min(len(show), 10)),
        on_select=_pi_hist_remember_selection,
        selection_mode="single-row",
        key="pi_sent_hist_pick",
    )
    rows = _pi_dataframe_selected_rows(event)
    if not rows:
        rows = _pi_dataframe_selected_rows(st.session_state.get("pi_sent_hist_pick"))
    pos = int(rows[0]) if rows else st.session_state.get("pi_hist_sel_pos")
    try:
        pos_i = int(pos) if pos is not None else None
    except (TypeError, ValueError):
        pos_i = None
    if pos_i is None or pos_i < 0 or pos_i >= len(log_df):
        return
    st.session_state["pi_hist_sel_pos"] = pos_i
    rec = log_df.iloc[pos_i]
    client = str(rec.get("client") or "")
    subject = str(rec.get("subject") or "")
    when = str(rec.get("date") or "")
    body = _sent_log_body_text(rec["body"] if "body" in getattr(rec, "index", []) else "")
    preview = sent_letter_preview_fields(rec)
    st.markdown(f"**{client}** · {subject} · {when}")
    col_mail, col_letter = st.columns([1, 1], gap="medium")
    with col_mail:
        st.markdown("##### 메일 본문")
        st.text_area(
            "메일 본문",
            value=body or "이 발송은 본문이 기록되어 있지 않습니다.",
            height=420,
            disabled=True,
            label_visibility="collapsed",
            key=f"pi_hist_body_{pos_i}_{rec.get('ts')}",
        )
    with col_letter:
        st.markdown("##### 첨부 공문")
        if preview is None or not str(preview.get("letter_body") or "").strip():
            st.info("이 발송은 첨부 공문 기록이 없습니다.")
        else:
            if preview.get("from_mail_body"):
                st.caption("이전 발송은 공문 원본이 없어 메일 본문으로 공문을 복원했습니다.")
            price_source = str(preview.get("items_source") or "")
            if price_source == "body":
                st.caption("보낸 메일에 적힌 단가를 공문 단가표로 올렸습니다.")
            elif preview.get("items_estimated"):
                st.caption(
                    "발송 로그에 단가가 없어, 같은 거래처의 저장된 인상표로 표시했습니다. "
                    "보낸 PDF와 다르면 PDF를 기준으로 하세요."
                )
            elif preview.get("items_missing"):
                st.warning(
                    "이 발송은 단가표가 로그에 없어 공문 단가를 복원할 수 없습니다. "
                    "보낸 메일 첨부 PDF를 확인해 주세요. "
                    "이후 새로 보낸 메일부터는 보낸 단가가 그대로 저장됩니다."
                )
            try:
                _render_pi_history_excel_print(
                    preview, client=str(preview.get("client") or client)
                )
            except Exception as e:
                st.warning(f"엑셀 인쇄 미리보기 표시 실패: {e}")
                try:
                    _render_pi_live_letter_page(
                        client=str(preview.get("client") or client),
                        title=str(preview.get("title") or ""),
                        doc_no=str(preview.get("doc_no") or ""),
                        send_date=preview.get("send_date") or date.today(),
                        effective_s=str(preview.get("effective_s") or ""),
                        letter_body=str(preview.get("letter_body") or ""),
                        items=list(preview.get("items") or []),
                        compact=True,
                        show_print=True,
                    )
                except Exception:
                    st.text_area(
                        "공문 본문",
                        value=str(preview.get("letter_body") or ""),
                        height=420,
                        disabled=True,
                        label_visibility="collapsed",
                        key=f"pi_hist_letter_fallback_{pos_i}_{rec.get('ts')}",
                    )
            try:
                pdf_bytes = _build_letter_pdf_bytes(
                    **_pi_restore_letter_kwargs(preview.get("letter_kwargs") or {})
                )
            except Exception:
                pdf_bytes = None
            if pdf_bytes:
                st.download_button(
                    "공문 PDF 다운로드",
                    data=pdf_bytes,
                    file_name=f"공문_{client or '발송'}_{when or date.today().isoformat()}.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                    key=f"pi_hist_pdf_{pos_i}_{rec.get('ts')}",
                )


def _pi_apply_fresh_mail() -> None:
    """임시저장·다시 임시저장 후 새 작성. 이전 거래처와 수신 메일은 비운다."""
    # 수정 열기와 겹치면 수신·초안을 지우지 않는다.
    if st.session_state.get("pi_hold_edit_pending"):
        st.session_state.pop("pi_fresh_mail", None)
        return
    if not st.session_state.pop("pi_fresh_mail", None):
        return
    st.session_state["pi_single_email"] = ""
    st.session_state["pi_single_cc"] = ""
    st.session_state["pi_email_auto"] = ""
    st.session_state["pi_email_matched_as"] = ""
    st.session_state["pi_email_client"] = ""
    st.session_state.pop("pi_blocked_auto_emails", None)
    st.session_state.pop("pi_skip_email_fill", None)
    st.session_state.pop("pi_hold_addr_lock", None)
    st.session_state.pop("pi_hold_editing_id", None)
    st.session_state.pop("pi_hold_title_freeform", None)
    st.session_state.pop("pi_hold_letter_body_pending", None)
    st.session_state.pop("pi_hold_extra_kept", None)
    st.session_state.pop("pi_mail_extra_files", None)
    st.session_state["pi_single_clients"] = []
    st.session_state["pi_single_client"] = ""
    draft = dict(st.session_state.get("pi_mail_draft") or {})
    if draft:
        draft["to"] = ""
        draft["cc"] = ""
        draft["client"] = ""
        draft.pop("hold_id", None)
        st.session_state["pi_mail_draft"] = draft
        save_compose_live(draft)


def _pi_title_from_hold_subject(subject: str) -> str:
    """메일 제목에서 공문 제목을 건진다. 예: [신일가스] 가스가격 조정의 건."""
    subj = str(subject or "").strip()
    if not subj or subj == "(제목 없음)":
        return ""
    for prefix in ("[신일가스]", "[신일 가스]", "신일가스"):
        if subj.startswith(prefix):
            return subj[len(prefix) :].strip(" :-")
    return subj


def _pi_hold_letter_restore_payload(pending: dict) -> dict:
    """수정 열 때 공문·단가표를 되돌릴 값."""
    lk = _pi_restore_letter_kwargs(pending.get("letter_kwargs"))
    client = str(pending.get("client") or lk.get("client") or "").strip()
    paras = lk.get("letter_paras") if isinstance(lk.get("letter_paras"), dict) else {}
    letter_body = _letter_paras_to_body_text(paras)
    if not letter_body.strip():
        letter_body = str(lk.get("letter_body") or "").strip()
    if not letter_body.strip():
        letter_body = _strip_mail_signature(str(lk.get("body") or ""))
    # 공문 첨부를 끄고 저장한 건(에스앤케이. 등)은 letter_kwargs가 비어 메일 본문에서 복원
    if not letter_body.strip():
        letter_body = _strip_mail_signature(str(pending.get("body") or ""))
    title = str(lk.get("title") or "").strip()
    if not title:
        title = _pi_title_from_hold_subject(str(pending.get("subject") or ""))
    items = list(lk.get("items") or [])
    attach = bool(pending.get("attach_letter", True))
    # 본문이 있으면 수정 화면에서 공문 입력을 연다(첨부가 꺼져 저장된 경우 포함)
    if letter_body.strip():
        attach = True
    return {
        "client": client,
        "title": title,
        "doc_no": str(lk.get("doc_no") or "").strip(),
        "contact": str(lk.get("contact") or "").strip(),
        "effective": lk.get("effective"),
        "send_date": lk.get("send_date"),
        "letter_body": letter_body,
        "items": items,
        "attach_letter": attach,
        "include_price": bool(items),
        "include_old_price": lk.get("include_old_price", True),
    }


def _pi_hold_client_matches(want: str, client: str) -> bool:
    """임시저장 거래처와 현재 선택 거래처가 같은지(표기 차이 허용)."""
    w = str(want or "").strip()
    c = str(client or "").strip()
    if not w or not c:
        return not w
    if _norm_name(w) == _norm_name(c):
        return True
    sw, sc = _client_stem(w), _client_stem(c)
    return bool(sw) and sw == sc and len(sw) >= 2


def _apply_hold_letter_restore(*, client: str, body_key: str, items_key: str) -> None:
    """임시저장에 있던 공문 본문·단가표를 오른쪽 입력에 넣는다."""
    payload = st.session_state.pop("pi_hold_letter_restore", None)
    if not isinstance(payload, dict):
        return
    want = str(payload.get("client") or "").strip()
    editing = bool(str(st.session_state.get("pi_hold_editing_id") or "").strip())
    # 수정 중이면 표기만 달라도 공문을 넣고, 그 외에는 stem까지 맞을 때만 넣는다.
    if want and client and not _pi_hold_client_matches(want, client) and not editing:
        st.session_state["pi_hold_letter_restore"] = payload
        return
    if want and not client and not editing:
        st.session_state["pi_hold_letter_restore"] = payload
        return
    title = str(payload.get("title") or "").strip()
    if title:
        _pi_set_single_title(title)
        st.session_state.pop("pi_letter_src", None)
        st.session_state.pop("_pi_letter_src_applied", None)
        st.session_state.pop("_pi_letter_src_token", None)
        st.session_state.pop("_pi_letter_src_body", None)
        # 양식 selectbox 대신 복원 제목을 보이게
        st.session_state["pi_hold_title_freeform"] = True
    doc_no = str(payload.get("doc_no") or "").strip()
    if doc_no:
        st.session_state["pi_letter_doc_no"] = doc_no
    contact = str(payload.get("contact") or "").strip()
    if contact:
        st.session_state["pi_single_contact"] = contact
    effective = payload.get("effective")
    if effective is not None and str(effective).strip():
        if isinstance(effective, date):
            st.session_state["pi_single_eff"] = effective
        else:
            try:
                st.session_state["pi_single_eff"] = date.fromisoformat(str(effective).strip()[:10])
            except ValueError:
                pass
    send_date = payload.get("send_date")
    if isinstance(send_date, date):
        st.session_state["pi_letter_send_date"] = send_date
    elif send_date is not None and str(send_date).strip():
        try:
            st.session_state["pi_letter_send_date"] = date.fromisoformat(str(send_date).strip()[:10])
        except ValueError:
            pass
    letter_body = str(payload.get("letter_body") or "")
    if letter_body.strip():
        # fragment 본문칸이 같은 실행에서 읽도록 pending에도 남긴다
        st.session_state["pi_hold_letter_body_pending"] = letter_body
        if body_key:
            st.session_state[body_key] = letter_body
    items = list(payload.get("items") or [])
    if items_key and items:
        st.session_state[items_key] = [dict(it) for it in items]
        st.session_state[f"{items_key}_avg_col_v1"] = True
        _bump_editor_widget(items_key)
    st.session_state["pi_include_letter_body"] = bool(payload.get("attach_letter", True))
    st.session_state["pi_mail_attach_letter"] = bool(payload.get("attach_letter", True))
    st.session_state["pi_include_price"] = bool(payload.get("include_price", bool(items)))
    if "include_old_price" in payload:
        st.session_state["pi_include_old_price"] = bool(payload.get("include_old_price", True))
    st.session_state["pi_body_client"] = client or want


def _consume_hold_edit_open() -> None:
    """임시저장 수정을 메일 작성 칸에 넣는다. 위젯보다 먼저 실행한다."""
    pending = st.session_state.pop("pi_hold_edit_pending", None)
    if not isinstance(pending, dict):
        return
    st.session_state.pop("pi_fresh_mail", None)
    hold_id = str(pending.get("id") or "").strip()
    subject = str(pending.get("subject") or "").strip()
    if subject == "(제목 없음)":
        subject = ""
    body = _pi_hold_edit_body(
        str(pending.get("body") or ""),
        hold_id=hold_id,
        subject=subject,
        client=str(pending.get("client") or "").strip(),
    )
    to_addr = str(pending.get("to") or "")
    cc_addr = str(pending.get("cc") or "")
    client = str(pending.get("client") or "").strip()
    letter_restore = _pi_hold_letter_restore_payload(pending)
    if not subject:
        title = str(letter_restore.get("title") or "").strip()
        subject = f"[신일가스] {title}" if title else ""
    draft = {
        "to": to_addr,
        "cc": cc_addr,
        "subject": subject,
        "body": body,
        "pdf_name": str(pending.get("pdf_name") or ""),
        "client": client,
        "staff": str(pending.get("staff") or ""),
        "items": len(letter_restore.get("items") or []),
        "plain": not bool(pending.get("attach_letter", True)),
        "hold_id": hold_id,
        "letter_kwargs": _pi_json_ready(dict(pending.get("letter_kwargs") or {})),
    }
    st.session_state["pi_mail_draft"] = draft
    # 이전 위젯 값이 덮지 않도록 키를 다시 심는다.
    st.session_state.pop("pi_mail_compose_subject", None)
    st.session_state.pop("pi_mail_compose_body", None)
    st.session_state["pi_mail_compose_subject"] = subject
    st.session_state["pi_mail_compose_body"] = body
    st.session_state["pi_mail_text_edited"] = True
    st.session_state["pi_left_mode"] = "mail"
    st.session_state["pi_hold_editing_id"] = hold_id
    st.session_state["pi_single_email"] = to_addr
    st.session_state["pi_single_cc"] = cc_addr
    if client and client != "일반메일":
        st.session_state["pi_single_clients"] = [client]
        st.session_state["pi_single_client"] = client
        st.session_state["pi_email_client"] = client
    else:
        st.session_state["pi_single_clients"] = []
        st.session_state["pi_single_client"] = ""
        st.session_state["pi_email_client"] = ""
    st.session_state["pi_email_auto"] = to_addr
    st.session_state["pi_hold_addr_lock"] = True
    st.session_state["pi_skip_email_fill"] = True
    st.session_state["pi_hold_letter_restore"] = letter_restore
    st.session_state.pop("pi_hold_show", None)
    st.session_state["pi_hold_open_mail_tab"] = True
    st.session_state["pi_hold_edit_flash"] = hold_mail_label({**draft, "subject": subject or "(제목 없음)"})
    st.session_state["pi_hold_extra_kept"] = [
        {"name": name, "data": data} for name, data in load_hold_extra_files(pending)
    ]
    st.session_state.pop("pi_mail_extra_files", None)
    save_compose_live(draft)


def _pi_click_session_button(widget_key: str, nonce: str = "") -> None:
    """같은 메일 탭 안의 숨은 버튼을 누른다. 앱 전체를 다시 열지 않는다.

    스크립트 내용이 같으면 두 번째부터는 브라우저가 다시 실행하지 않는다.
    nonce 로 매번 다른 스크립트를 보낸다.
    """
    key = str(widget_key or "")
    stamp = str(nonce or time.time_ns())
    st.html(
        f"""<script>
        (function(){{
          var key = {key!r};
          var stamp = {stamp!r};
          var d;
          try {{ d = window.parent.document; }} catch (e) {{ d = document; }}
          function clickBtn(){{
            var nodes = d.querySelectorAll('[class*="st-key-' + key + '"] button');
            var host = nodes.length ? nodes[nodes.length - 1] : null;
            if (!host) return false;
            host.setAttribute('data-pi-stamp', stamp);
            host.click();
            return true;
          }}
          function go(n){{
            if (clickBtn() || n >= 8) return;
            setTimeout(function(){{ go(n + 1); }}, 60);
          }}
          go(0);
        }})();
        </script>""",
        unsafe_allow_javascript=True,
    )


def _pi_rerun_mail_fragment() -> None:
    """임시저장 조각에서 메일 탭만 다시 그린다. 대시보드 전체는 다시 열지 않는다."""
    try:
        from streamlit.runtime.scriptrunner import RerunData, get_script_run_ctx
        from streamlit.runtime.scriptrunner_utils.script_run_context import ThreadState

        ctx = get_script_run_ctx()
        cur = str(getattr(ThreadState.get(), "fragment_id", "") or "")
        parent_id = ""
        storage = getattr(ctx, "fragment_storage", None) if ctx is not None else None
        parents = getattr(storage, "_parent_by_id", None) if storage is not None else None
        if isinstance(parents, dict) and cur:
            parent_id = str(parents.get(cur) or "")
        requests = getattr(ctx, "script_requests", None) if ctx is not None else None
        if parent_id and requests is not None:
            requests.request_rerun(
                RerunData(
                    query_string=str(getattr(ctx, "query_string", "") or ""),
                    page_script_hash=str(getattr(ctx, "page_script_hash", "") or ""),
                    fragment_id_queue=[parent_id],
                    is_fragment_scoped_rerun=True,
                    cached_message_hashes=getattr(ctx, "cached_message_hashes", frozenset()),
                    context_info=getattr(ctx, "context_info", None),
                )
            )
            st.empty()
            return
    except Exception:
        pass
    seq = int(st.session_state.get("pi_hold_edit_seq") or 0)
    _pi_click_session_button("_pi_hold_edit_kick", nonce=str(seq or time.time_ns()))


def _pi_request_hold_tab() -> bool:
    """임시저장 목록으로 간다. 메일 탭만 다시 그리고, 이미 요청했으면 다시 누르지 않는다."""
    if st.session_state.get("_pi_hold_kick_sent"):
        st.session_state.pop("_pi_hold_kick_sent", None)
        return False
    st.session_state["_pi_hold_kick_sent"] = True
    _pi_click_session_button(
        "_pi_hold_edit_kick",
        nonce=f"hold:{time.time_ns()}",
    )
    return True


def _pi_hold_edit_kick_button() -> None:
    """임시저장 수정이 메일 작성 칸을 다시 그리게 한다."""
    st.markdown(
        """
        <style>
        div[class*="st-key-_pi_hold_edit_kick"] {
          display: none !important; height: 0 !important; margin: 0 !important;
          padding: 0 !important; overflow: hidden !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.button("수정열기", key="_pi_hold_edit_kick")


def _pi_click_inner_tab(label: str, nonce: str = "") -> None:
    """메일 안쪽 탭(개별 발송·임시저장)을 연다. parent 문서를 본다."""
    want = str(label or "").replace(" ", "")
    stamp = str(nonce or time.time_ns())
    st.html(
        f"""<script>
        (function(){{
          var want = {want!r};
          var stamp = {stamp!r};
          var d;
          try {{ d = window.parent.document; }} catch (e) {{ d = document; }}
          function clickTab(){{
            var nodes = d.querySelectorAll('[role="tab"]');
            for (var i = 0; i < nodes.length; i++) {{
              var t = (nodes[i].innerText || '').replace(/\\s+/g, '');
              if (!t) continue;
              if (t === want || t.indexOf(want) >= 0) {{
                nodes[i].setAttribute('data-pi-stamp', stamp);
                nodes[i].click();
                return true;
              }}
            }}
            return false;
          }}
          if (!clickTab()) setTimeout(clickTab, 120);
          setTimeout(clickTab, 320);
          setTimeout(clickTab, 700);
        }})();
        </script>""",
        unsafe_allow_javascript=True,
    )


def _pi_focus_single_tab() -> None:
    """수정한 임시저장을 개별 발송 메일 작성에서 연다."""
    nonce = (
        f"{st.session_state.get('pi_hold_editing_id') or ''}:"
        f"{st.session_state.get('pi_hold_edit_seq') or ''}"
    )
    _pi_click_inner_tab("개별발송", nonce=nonce)


def _pi_focus_hold_tab() -> None:
    """저장 직후 임시저장 탭을 연다. 목록은 이미 이 실행에서 그려 둔다."""
    nonce = f"hold-tab:{st.session_state.get('pi_hold_rev') or ''}:{time.time_ns()}"
    _pi_click_inner_tab("임시저장", nonce=nonce)


def _pi_hold_open_subject(hold_id: str) -> None:
    """목록에서 제목을 누르면 그 메일의 첨부 공문을 연다(다시 누르면 닫음)."""
    hid = str(hold_id or "").strip()
    if not hid:
        return
    cur = str(st.session_state.get("pi_hold_opened_id") or "").strip()
    st.session_state["pi_hold_opened_id"] = "" if cur == hid else hid


@st.fragment
def _render_pi_hold_mail(smtp_cfg: dict) -> None:
    """임시저장: 왼쪽 공문(개별발송 인쇄미리보기 크기) · 오른쪽 메일 목록.

    fragment: 제목 클릭·발송 체크는 이 칸만 다시 그려 메일 탭 전체 로딩을 피한다.
    """
    rows = load_hold_mail()
    flash = st.session_state.pop("pi_hold_flash", None)
    if flash:
        st.success(f"임시저장됨 · {flash}")
    drop_flash = st.session_state.pop("pi_hold_drop_flash", None)
    if drop_flash:
        st.warning(str(drop_flash))
    edit_flash = st.session_state.pop("pi_hold_edit_flash", None)
    if edit_flash:
        st.info(f"개별 발송 탭에서 수정 중 · {edit_flash}")
    send_flash = st.session_state.pop("pi_hold_send_flash", None)
    if isinstance(send_flash, list):
        for line in send_flash:
            text = str(line or "").strip()
            if not text:
                continue
            if text.startswith("발송됨"):
                st.success(text)
            else:
                st.error(text)
    if not rows:
        st.info("임시저장된 메일이 없습니다. 개별 발송에서 임시저장을 누르세요.")
        return
    # 제목 버튼을 목록처럼 보이게 해 가독성을 높인다.
    st.markdown(
        """
        <style>
        div[class*="st-key-pi_hold_open_"] button {
          background: transparent !important;
          border: none !important;
          box-shadow: none !important;
          color: #0F172A !important;
          font-weight: 600 !important;
          justify-content: flex-start !important;
          padding-left: 0.15rem !important;
          padding-right: 0.15rem !important;
          text-align: left !important;
        }
        div[class*="st-key-pi_hold_open_"] button:hover {
          color: #B91C1C !important;
          text-decoration: underline !important;
        }
        div[class*="st-key-pi_hold_edit_"] button {
          min-height: 2rem !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    by_id = {str(row.get("id") or ""): row for row in rows}
    opened_id = str(st.session_state.get("pi_hold_opened_id") or "").strip()
    if opened_id and opened_id not in by_id:
        opened_id = ""
        st.session_state.pop("pi_hold_opened_id", None)

    left, right = st.columns([1, 1], gap="medium")
    with left:
        st.markdown("##### 공문 미리보기")
        if opened_id and opened_id in by_id:
            one = by_id[opened_id]
            st.caption(
                f"수신 {hold_recipient_label(one)} · 참조 {one.get('cc') or '—'}"
            )
            preview = hold_letter_preview_fields(one)
            if preview is None:
                st.info(
                    "이 메일은 첨부 공문이 없습니다. 「수정」으로 열면 메일 본문을 확인할 수 있습니다."
                )
            else:
                # compact: BIND JS·큰 여백 생략 → 제목 클릭 로딩 완화
                _render_pi_live_letter_page(
                    client=str(preview.get("client") or ""),
                    title=str(preview.get("title") or ""),
                    doc_no=str(preview.get("doc_no") or ""),
                    send_date=preview.get("send_date") or date.today(),
                    effective_s=str(preview.get("effective_s") or ""),
                    letter_body=str(preview.get("letter_body") or ""),
                    items=list(preview.get("items") or []),
                    compact=True,
                )
        else:
            st.caption("오른쪽에서 메일 제목을 누르면 공문이 열립니다.")

    with right:
        st.caption("제목을 누르면 왼쪽 공문이 열립니다. 발송을 끄면 선택 발송에서 빠집니다.")
        head = st.columns([0.55, 3.1, 2.3, 1.4, 0.7])
        for col, title in zip(head, ("발송", "메일 제목", "수신자", "저장시각", "")):
            col.markdown(f"**{title}**" if title else "&nbsp;", unsafe_allow_html=True)
        chosen_ids: list[str] = []
        for row in rows:
            hold_id = str(row.get("id") or "")
            send_key = f"pi_hold_chk_{hold_id}"
            if send_key not in st.session_state:
                st.session_state[send_key] = bool(row.get("send", True))
            c1, c2, c3, c4, c5 = st.columns([0.55, 3.1, 2.3, 1.4, 0.7])
            with c1:
                checked = st.checkbox(
                    "발송",
                    key=send_key,
                    label_visibility="collapsed",
                    help="켜면 선택 발송에 포함",
                )
            with c2:
                subj = str(row.get("subject") or "(제목 없음)")
                if hold_id == opened_id:
                    subj = f"▸ {subj}"
                st.button(
                    subj,
                    key=f"pi_hold_open_{hold_id}",
                    use_container_width=True,
                    type="secondary",
                    help="왼쪽 공문 미리보기",
                    on_click=_pi_hold_open_subject,
                    args=(hold_id,),
                )
            with c3:
                st.markdown(hold_recipient_label(row))
            with c4:
                st.markdown(str(row.get("ts") or "")[:16].replace("T", " "))
            with c5:
                if st.button("수정", key=f"pi_hold_edit_{hold_id}", use_container_width=True):
                    st.session_state["pi_hold_edit_pending"] = dict(row)
                    st.session_state["pi_hold_edit_seq"] = (
                        int(st.session_state.get("pi_hold_edit_seq") or 0) + 1
                    )
                    _pi_rerun_mail_fragment()
            if checked and hold_id:
                chosen_ids.append(hold_id)
        send_col, drop_col = st.columns(2)
        with send_col:
            do_send = st.button(
                "선택 발송", type="primary", use_container_width=True, key="pi_hold_send"
            )
        with drop_col:
            do_drop = st.button("연 메일 삭제", use_container_width=True, key="pi_hold_drop")
    opened_id = str(st.session_state.get("pi_hold_opened_id") or "").strip()
    if do_drop:
        if not opened_id:
            st.warning("삭제할 메일을 먼저 제목으로 여세요.")
        else:
            remain = [row for row in rows if str(row.get("id") or "") != opened_id]
            save_hold_mail(remain)
            st.session_state.pop("pi_hold_opened_id", None)
            st.session_state["pi_hold_rev"] = int(st.session_state.get("pi_hold_rev") or 0) + 1
            st.success("연 메일을 임시저장에서 삭제했습니다.")
            _pi_rerun()
    if not do_send:
        return
    if not chosen_ids:
        st.warning("발송할 메일을 선택하세요.")
        return
    if not smtp_cfg.get("ready"):
        st.error("SMTP가 연결되지 않아 발송할 수 없습니다.")
        return
    sent_ids: set[str] = set()
    flashes: list[str] = []
    for hold_id in chosen_ids:
        one = by_id.get(hold_id)
        if not one:
            continue
        to_addr = str(one.get("to") or "").strip()
        subject = str(one.get("subject") or "").strip()
        if not to_addr or not subject or subject == "(제목 없음)":
            st.error(f"수신자 또는 제목이 없어 보내지 않았습니다. {hold_mail_label(one)}")
            continue
        attach_letter = bool(one.get("attach_letter"))
        pdf_bytes = None
        pdf_name = str(one.get("pdf_name") or "공문.pdf")
        letter_kw = (
            _pi_restore_letter_kwargs(one.get("letter_kwargs")) if attach_letter else {}
        )
        if attach_letter and isinstance(letter_kw.get("items"), list):
            letter_kw["items"] = _selected_items(
                _normalize_items_selection(list(letter_kw.get("items") or []))
            )
        try:
            if attach_letter:
                with st.spinner("공문 PDF 준비 중…"):
                    pdf_bytes = _build_letter_pdf_bytes(**letter_kw)
            with st.spinner("메일 발송 중…"):
                ok, msg = send_mail_smtp(
                    to_addr=to_addr,
                    subject=subject,
                    body=str(one.get("body") or ""),
                    attachment_bytes=pdf_bytes,
                    attachment_name=pdf_name if pdf_bytes else "",
                    extra_attachments=load_hold_extra_files(one),
                    cc=cc_for_plain_mail(str(one.get("cc") or ""), attach_letter=attach_letter),
                )
        except Exception as e:
            ok, msg = False, str(e)
        sent_items = list(letter_kw.get("items") or []) if attach_letter else []
        append_sent_log(
            client=str(one.get("client") or ""),
            email=to_addr,
            subject=subject,
            ok=ok,
            mode="hold",
            staff=str(one.get("staff") or ""),
            items=len(sent_items),
            msg=msg,
            body=str(one.get("body") or ""),
            attach_letter=attach_letter,
            letter_kwargs=letter_kw if attach_letter else {},
        )
        if ok:
            sent_ids.add(hold_id)
            flashes.append(f"발송됨 · {hold_mail_label(one)}")
        else:
            flashes.append(f"발송 실패 · {hold_mail_label(one)} · {msg}")
    if sent_ids:
        save_hold_mail([row for row in rows if str(row.get("id") or "") not in sent_ids])
        st.session_state["pi_hold_rev"] = int(st.session_state.get("pi_hold_rev") or 0) + 1
    # 전체 재실행이 실패 문구를 지우지 않게 먼저 남긴다.
    if flashes:
        st.session_state["pi_hold_send_flash"] = flashes
    # fragment만 갱신하면 발송 이력 탭이 옛 목록을 유지한다 → 앱 전체 재실행
    if chosen_ids:
        _pi_rerun(full=True)


def _items_key(client: str) -> str:
    return f"pi_items_{_norm_name(client) or 'none'}"


def _pi_rename_liter_bulk_items(items: list[dict], price_df: pd.DataFrame) -> list[dict]:
    """이미 열린 공문 표에서, 이 거래처 질소 벌크가 리터뿐이면 제품명을 리터로 고친다."""
    if price_df is None or getattr(price_df, "empty", True) or "품목명" not in price_df.columns:
        return list(items or [])
    names = {str(x).strip() for x in price_df["품목명"].tolist()}
    if "N2 (liter, Bulk)" not in names or "N2 (kg, Bulk)" in names:
        return list(items or [])
    out: list[dict] = []
    for it in items or []:
        row = dict(it)
        if str(row.get("품목명") or "").strip() == "N2 (kg, Bulk)":
            row["품목명"] = "N2 (liter, Bulk)"
        out.append(row)
    return out


def _pi_reload_prices_for_client(prev_client: str, client: str, *, restoring: bool) -> bool:
    """다른 거래처를 고르면 매출 단가표를 다시 채운다. 임시저장 복원 중에는 그대로 둔다."""
    return bool(str(client or "").strip()) and not restoring and str(prev_client or "") != str(client or "")


def _init_items_from_prices(client: str, price_df: pd.DataFrame, pct: float = 0.0) -> list[dict]:
    """거래처 선택 시: 거래 품목명 + 마지막 거래 단가. 인상단가는 일단 동일(계산 UI에서 적용)."""
    del pct  # 공문·초기표에 %를 자동 반영하지 않음
    items = []
    for _, row in price_df.iterrows():
        old = float(row.get("기존단가") or 0)
        avg_u = float(row.get("월평균사용량") or 0)
        items.append(
            {
                "선택": True,
                "품목명": str(row.get("품목명") or ""),
                "기존단가": old,
                "월평균사용량": avg_u,
                "인상적용단가": old,
                "비고": "",
                "최근매출일": str(row.get("최근매출일") or ""),
            }
        )
    return items


def _enrich_items_monthly_avg(items: list[dict], price_df: pd.DataFrame) -> list[dict]:
    """매출 기반 월평균사용량을 품목명으로 맞춰 채움(이미 있으면 매출값으로 갱신)."""
    by_name: dict[str, float] = {}
    if price_df is not None and not price_df.empty and "품목명" in price_df.columns:
        for _, row in price_df.iterrows():
            nm = str(row.get("품목명") or "").strip()
            if nm:
                by_name[nm] = float(row.get("월평균사용량") or 0)
    out: list[dict] = []
    for it in items or []:
        row = dict(it)
        nm = str(row.get("품목명") or "").strip()
        if nm in by_name:
            row["월평균사용량"] = by_name[nm]
        elif "월평균사용량" not in row:
            row["월평균사용량"] = 0.0
        out.append(row)
    return out


def _normalize_items_selection(items: list[dict]) -> list[dict]:
    """기존 session 품목에 선택 플래그가 없으면 기본 True."""
    out: list[dict] = []
    for it in items or []:
        row = dict(it)
        row["선택"] = bool(row.get("선택", True))
        try:
            row["월평균사용량"] = float(row.get("월평균사용량") or 0)
        except Exception:
            row["월평균사용량"] = 0.0
        out.append(row)
    return out


def _selected_items(items: list[dict]) -> list[dict]:
    """공문·요율 적용 대상: 선택 체크된 품목만."""
    return [it for it in (items or []) if bool(it.get("선택", True))]


_PI_EDITOR_COLUMNS = [
    "선택",
    "제품명",
    "기존단가",
    "직전6개월 월평균사용량",
    "인상단가",
    "비고",
]


def _pi_include_old_price(explicit: bool | None = None) -> bool:
    """공문 단가표에 기존단가 칸을 넣을지. 편집 표의 숫자는 그대로 둔다."""
    if explicit is not None:
        return bool(explicit)
    try:
        return bool(st.session_state.get("pi_include_old_price", True))
    except Exception:
        return True


def _pi_letter_price_headers(include_old: bool | None = None) -> list[str]:
    del include_old  # 공문 표는 현재 공급가액 대비 인상으로 적는다.
    return ["품명", "단위", "조정 가격", "적용일자", "비고"]


def _pi_price_table_spans(include_old: bool = True) -> dict[str, tuple[int, int]]:
    del include_old
    return {
        "품명": (3, 9),
        "단위": (10, 12),
        "조정 가격": (13, 20),
        "적용일자": (21, 24),
        "비고": (25, 27),
    }


def _pi_letter_unit(name: str) -> str:
    """공문 단가표 단위. 벌크는 kg·liter, 용기는 BT."""
    text = str(name or "").strip()
    low = text.lower()
    if any(tok in text for tok in ("용기검사", "운송", "운반", "장비")):
        return ""
    if "bulk" in low:
        if "liter" in low or "리터" in text:
            return "liter"
        return "kg"
    if re.search(r"\d+(?:\.\d+)?\s*(?:L|kg)\b", text, re.I):
        return "BT"
    if any(tok in text for tok in ("LGC", "일반", "UHP", "Mix", "LPG", "C2H2", "NH3")):
        return "BT"
    if re.search(r"\b(?:N2|O2|AR|Ar|CO2|H2|He|Air)\b", text):
        return "BT"
    return ""


def _pi_adjust_price_text(old: object, new: object) -> str:
    """현재 공급가액 대비 얼마가 올랐는지."""
    try:
        diff = int(round(float(new or 0) - float(old or 0)))
    except (TypeError, ValueError):
        diff = 0
    if diff > 0:
        return f"현재 공급가액 대비 +{diff:,}원 인상"
    if diff < 0:
        return f"현재 공급가액 대비 -{abs(diff):,}원 인하"
    return "현재 공급가액 유지"


def _pi_letter_apply_label(effective: str) -> str:
    """적용일자. 예: 2026년12월1일부."""
    t = str(effective or "").strip()
    m = re.match(r"^(\d{4})[-./](\d{1,2})[-./](\d{1,2})", t)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return f"{y}년{mo:02d}월{d}일부"
    m2 = re.search(r"(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일", t)
    if m2:
        y, mo, d = int(m2.group(1)), int(m2.group(2)), int(m2.group(3))
        return f"{y}년{mo:02d}월{d}일부"
    if t:
        return t if t.endswith("부") else f"{t}부"
    today = date.today()
    return f"{today.year}년{today.month:02d}월{today.day}일부"


def _pi_letter_price_rows(items: list[dict], effective: str) -> list[dict]:
    """공문·미리보기 단가표 한 줄. 절대 단가 대신 인상액과 적용일을 적는다."""
    apply = _pi_letter_apply_label(effective)
    rows = []
    for it in items or []:
        name = str(it.get("품목명") or "").strip()
        if not name:
            continue
        new = it.get("인상적용단가")
        if new is None:
            new = it.get("인상단가")
        rows.append(
            {
                "품명": name,
                "단위": _pi_letter_unit(name),
                "조정 가격": _pi_adjust_price_text(it.get("기존단가"), new),
                "적용일자": apply,
                "비고": str(it.get("비고") or ""),
            }
        )
    return rows


def _items_df_for_editor(items: list[dict]) -> pd.DataFrame:
    """편집용 표: 선택 · 제품명 · 기존단가 · 월평균 · 인상단가 · 비고.

    선택은 제품명 왼쪽. 제품명·기존단가는 고칠 수 있다.
    월평균사용량은 화면 참고용이며 공문(PDF/엑셀)에는 넣지 않는다.
    """
    rows = []
    for it in _normalize_items_selection(items):
        old = float(it.get("기존단가") or 0)
        new = float(it.get("인상적용단가") or 0)
        avg_u = float(it.get("월평균사용량") or 0)
        rows.append(
            {
                "선택": bool(it.get("선택", True)),
                "제품명": str(it.get("품목명") or ""),
                "기존단가": int(round(old)),
                "직전6개월 월평균사용량": avg_u,
                "인상단가": int(round(new)),
                "비고": str(it.get("비고") or ""),
            }
        )
    if not rows:
        return pd.DataFrame(columns=_PI_EDITOR_COLUMNS)
    return pd.DataFrame(rows)[_PI_EDITOR_COLUMNS]


def _items_from_editor_df(df: pd.DataFrame) -> list[dict]:
    if df is None or df.empty:
        return []
    out: list[dict] = []
    for _, row in df.iterrows():
        name = ""
        for k in ("제품명", "기존거래제품명", "품목명"):
            if k in row.index and str(row.get(k) or "").strip():
                name = str(row.get(k) or "").strip()
                break
        if not name:
            continue
        if row.get("삭제") is True:
            continue
        if "기존단가" in row.index:
            old = row.get("기존단가")
        else:
            old = row.get("단가")
        new = row.get("인상단가") if "인상단가" in row.index else row.get("인상적용단가")
        avg_u = 0.0
        for ak in ("직전6개월 월평균사용량", "월평균사용량"):
            if ak in row.index:
                try:
                    avg_u = float(row.get(ak) or 0)
                except Exception:
                    avg_u = 0.0
                break
        selected = True
        if "선택" in row.index:
            selected = bool(row.get("선택"))
        out.append(
            {
                "선택": selected,
                "품목명": name,
                "기존단가": float(old or 0),
                "월평균사용량": avg_u,
                "인상적용단가": float(new or 0),
                "비고": str(row.get("비고") or ""),
                "최근매출일": str(row.get("최근매출일") or ""),
            }
        )
    return out


def _editor_widget_key(editor_key: str) -> str:
    ver = int(st.session_state.get(f"{editor_key}_ver", 0))
    return f"{editor_key}_editor_v{ver}"


def _pi_editor_signature(items: list[dict]) -> list[tuple]:
    """선택·제품명·단가 비교. 최근매출일처럼 표에 없는 값은 빼 둔다."""
    sig: list[tuple] = []
    for it in _normalize_items_selection(items):
        try:
            old = int(round(float(it.get("기존단가") or 0)))
        except Exception:
            old = 0
        try:
            new = int(round(float(it.get("인상적용단가") or 0)))
        except Exception:
            new = 0
        try:
            avg_u = round(float(it.get("월평균사용량") or 0), 4)
        except Exception:
            avg_u = 0.0
        sig.append(
            (
                bool(it.get("선택", True)),
                str(it.get("품목명") or ""),
                old,
                avg_u,
                new,
                str(it.get("비고") or ""),
            )
        )
    return sig


def _pi_merge_editor_items(stored: list[dict], live: list[dict]) -> list[dict]:
    """표에서 고친 값만 반영하고, 표에 없는 최근매출일은 남긴다."""
    prev_by_name: dict[str, dict] = {}
    for it in stored or []:
        name = str(it.get("품목명") or "")
        if name and name not in prev_by_name:
            prev_by_name[name] = dict(it)
    out: list[dict] = []
    for it in _normalize_items_selection(live):
        name = str(it.get("품목명") or "")
        row = dict(prev_by_name.get(name) or {})
        row.update(it)
        prev_day = str((prev_by_name.get(name) or {}).get("최근매출일") or "")
        if prev_day and not str(row.get("최근매출일") or "").strip():
            row["최근매출일"] = prev_day
        out.append(row)
    return out


def _pi_live_editor_items(editor_key: str, fallback: list[dict]) -> list[dict]:
    """편집중인 표. 위젯에 남은 수정만 읽고, 원본 목록은 바꾸지 않는다."""
    live = st.session_state.get(_editor_widget_key(editor_key))
    if isinstance(live, pd.DataFrame):
        return _normalize_items_selection(_items_from_editor_df(live))
    return _normalize_items_selection(list(fallback or []))


def _pi_commit_editor_widget(editor_key: str) -> bool:
    """위젯에만 있는 선택·단가를 원본에 옮기고 표 키를 바꿔, 같은 클릭이 한 번 더 적용되지 않게 한다."""
    stored = _normalize_items_selection(list(st.session_state.get(editor_key) or []))
    widget_key = _editor_widget_key(editor_key)
    if not isinstance(st.session_state.get(widget_key), pd.DataFrame):
        return False
    live = _pi_live_editor_items(editor_key, stored)
    if _pi_editor_signature(live) == _pi_editor_signature(stored):
        return False
    st.session_state[editor_key] = _pi_merge_editor_items(stored, live)
    _bump_editor_widget(editor_key)
    return True


def _bump_editor_widget(editor_key: str) -> None:
    """data_editor 위젯 상태를 강제로 갱신 (일괄적용·삭제·재불러오기)."""
    vk = f"{editor_key}_ver"
    st.session_state[vk] = int(st.session_state.get(vk, 0)) + 1
    # 이전 위젯 키 잔여 상태 제거
    prev = int(st.session_state[vk]) - 1
    st.session_state.pop(f"{editor_key}_editor_v{prev}", None)
    st.session_state.pop(f"{editor_key}_editor", None)


def _apply_pct_to_items(items: list[dict], pct: float, *, only_selected: bool = True) -> list[dict]:
    out = []
    for it in _normalize_items_selection(items):
        row = dict(it)
        if only_selected and not bool(row.get("선택", True)):
            out.append(row)
            continue
        old = float(row.get("기존단가") or 0)
        row["인상적용단가"] = default_increase_price(old, pct)
        out.append(row)
    return out


def _increase_mode_is_pct(mode: str) -> bool:
    """라디오 값 '퍼센테이지(%)'는 '퍼센트'로 시작하지 않는다."""
    t = str(mode or "")
    return "퍼센테이지" in t or "퍼센트(%)" in t


def _apply_amount_to_items(items: list[dict], amount: float, *, only_selected: bool = True) -> list[dict]:
    out = []
    for it in _normalize_items_selection(items):
        row = dict(it)
        if only_selected and not bool(row.get("선택", True)):
            out.append(row)
            continue
        old = float(row.get("기존단가") or 0)
        row["인상적용단가"] = apply_increase_by_amount(old, amount)
        out.append(row)
    return out


def _default_letter_title() -> str:
    return "제품가격 조정의 건"


def _pi_nfc(text: str) -> str:
    return unicodedata.normalize("NFC", str(text or ""))


def _pi_dir_child(parent: str, want: str) -> str:
    if not parent or not os.path.isdir(parent):
        return ""
    want_n = _pi_nfc(want)
    for name in os.listdir(parent):
        if _pi_nfc(name) == want_n:
            return os.path.join(parent, name)
    return ""


def _pi_price_letter_dir() -> str:
    """구글 드라이브 공문 폴더. 제목 파일은 이 경로를 본다."""
    cloud = os.path.expanduser("~/Library/CloudStorage")
    if not os.path.isdir(cloud):
        return ""
    for name in os.listdir(cloud):
        if not name.startswith("GoogleDrive-"):
            continue
        path = os.path.join(cloud, name)
        for part in ("다른 컴퓨터", "내 컴퓨터 (1)", "Desktop", "업무", "공문"):
            path = _pi_dir_child(path, part)
            if not path:
                break
        if path and os.path.isdir(path):
            return path
    return ""


def _pi_letter_book_paths_in(folder: str) -> list[str]:
    """폴더 안의 공문 xlsx. 이름에 가격조정이 없어도 포함한다."""
    if not folder or not os.path.isdir(folder):
        return []
    found: list[str] = []
    for name in os.listdir(folder):
        if name.startswith("~$") or name.startswith("."):
            continue
        if not name.lower().endswith(".xlsx"):
            continue
        path = os.path.join(folder, name)
        if os.path.isfile(path):
            found.append(path)
    found.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return found


def _pi_price_letter_book_paths() -> list[str]:
    """공문 폴더의 xlsx. 새로 저장되거나 파일이 늘면 목록에 포함된다."""
    return _pi_letter_book_paths_in(_pi_price_letter_dir())


def _pi_price_letter_book_path() -> str:
    """가장 최근 가격조정 공문 파일."""
    paths = _pi_price_letter_book_paths()
    return paths[0] if paths else ""


def _pi_letter_book_token(paths: list[str] | None = None) -> str:
    """파일 경로·수정시각·크기. 저장되면 토큰이 바뀐다."""
    if paths is None:
        paths = _pi_price_letter_book_paths()
    bits: list[str] = []
    for path in paths:
        try:
            mtime = f"{os.path.getmtime(path):.3f}"
            size = str(os.path.getsize(path))
        except OSError:
            continue
        bits.append(f"{path}|{mtime}|{size}")
    return "\n".join(bits)


def _pi_letter_title_from_line(text: str) -> str:
    raw = _pi_nfc(text).replace("\xa0", " ").strip()
    if "제" not in raw or "목" not in raw or ":" not in raw:
        return ""
    head = raw.split(":", 1)[0].replace(" ", "")
    if head != "제목":
        return ""
    return raw.split(":", 1)[1].strip()


def _pi_compact_letter_line(text: str) -> str:
    return re.sub(r"\s+", "", _pi_nfc(text).replace("\xa0", " "))


def _pi_is_price_table_break(text: str) -> bool:
    compact = _pi_compact_letter_line(text)
    return compact in {"품명", "단가조정내용", "단가조정내역"}


def _pi_is_below_marker(text: str) -> bool:
    compact = _pi_compact_letter_line(text)
    return compact.startswith("-") and "아래" in compact


def _pi_is_letter_signoff(text: str) -> bool:
    compact = re.sub(r"[\s()（）]", "", _pi_nfc(text).replace("\xa0", " "))
    return compact in {"주신일가스", "신일가스주식회사", "주식회사신일가스"}


def _pi_letter_identity(sheet: str, title: str) -> str:
    """같은 시트·제목은 파일명이 달라도 한 건으로 본다."""
    return f"{_pi_nfc(sheet).strip()}|{_pi_nfc(title).strip()}"


def _pi_letter_choice_label(path: str, sheet: str, title: str, *, multi_sheet: bool) -> str:
    """목록에 보이는 이름. 시트가 여러 개면 시트명을 붙인다."""
    stem = _pi_nfc(os.path.splitext(os.path.basename(path))[0])
    title_n = _pi_nfc(title).strip()
    if multi_sheet:
        return f"{stem} · {_pi_nfc(sheet)} · {title_n}"
    return f"{stem} · {title_n}"


def _pi_read_price_letters(path: str) -> list[dict[str, str]]:
    """시트별 제목과 공문 본문. 단가표 앞까지, 그 아래가 본문이면 본문까지."""
    if not path or not os.path.isfile(path) or load_workbook is None:
        return []
    wb = load_workbook(path, data_only=True, read_only=False)
    out: list[dict[str, str]] = []
    try:
        multi = len(wb.sheetnames) > 1
        for sheet in wb.sheetnames:
            ws = wb[sheet]
            texts: list[str] = []
            last = min(int(ws.max_row or 1), 80)
            for row in range(1, last + 1):
                raw = ws.cell(row, 3).value
                text = _pi_nfc(raw).replace("\xa0", " ").strip()
                if text:
                    texts.append(text)
            title = ""
            title_at = -1
            for i, text in enumerate(texts):
                found = _pi_letter_title_from_line(text)
                if found:
                    title = found
                    title_at = i
                    break
            if title_at < 0:
                continue
            lines: list[str] = []
            rest = texts[title_at + 1 :]
            for i, text in enumerate(rest):
                if _pi_is_price_table_break(text) or _pi_is_letter_signoff(text):
                    break
                if _pi_is_below_marker(text) and any(
                    _pi_is_price_table_break(ahead) for ahead in rest[i + 1 : i + 13]
                ):
                    break
                lines.append(text)
            label = _pi_letter_choice_label(path, sheet, title, multi_sheet=multi)
            out.append(
                {
                    "label": label,
                    "title": title,
                    "body": _pi_flow_letter_body("\n".join(lines)),
                    "key": _pi_letter_identity(sheet, title),
                }
            )
    finally:
        wb.close()
    return out


def _pi_read_price_letter_files(paths: list[str]) -> list[dict[str, str]]:
    """여러 공문 파일의 제목. 시트와 제목이 같으면 더 최근 파일만 남긴다."""
    seen: set[str] = set()
    out: list[dict[str, str]] = []
    for path in paths:
        for row in _pi_read_price_letters(path):
            label = str(row.get("label") or "")
            key = str(row.get("key") or label)
            if not label or key in seen:
                continue
            seen.add(key)
            out.append(row)
    return out


def _pi_take_letter_file_body(
    *,
    picked: str,
    applied: str,
    token: str,
    applied_token: str,
    current: str,
    previous_file_body: str,
    new_body: str,
) -> bool:
    """파일 제목을 본문에 넣을지. 직접 고친 문장은 파일 갱신으로 덮지 않는다."""
    if not picked or not str(new_body or "").strip():
        return False
    if applied != picked:
        return True
    if applied_token == token:
        return False
    return current == previous_file_body


@st.cache_data(show_spinner=False)
def _pi_cached_price_letters(token: str) -> list[dict[str, str]]:
    paths = [bit.rsplit("|", 2)[0] for bit in str(token or "").splitlines() if bit]
    return _pi_read_price_letter_files(paths)


def _pi_keep_letter_body(
    *,
    client: str,
    body_key: str,
    prev_client: str,
    pinned: bool,
    bodies: dict,
) -> str:
    """제목으로 지정한 공문 본문은 거래처를 바꿔도 유지한다."""
    if pinned and str(prev_client or "") != str(client or ""):
        prev_key = f"pi_letter_body_{_norm_name(prev_client)}"
        kept = str(bodies.get(prev_key) or "")
        if kept:
            return kept
    if body_key in bodies:
        return str(bodies.get(body_key) or "")
    return _default_letter_body_text()


def _pi_price_letter_choices() -> list[dict[str, str]]:
    token = _pi_letter_book_token()
    if not token:
        return []
    try:
        return list(_pi_cached_price_letters(token))
    except Exception:
        return []


def _pi_set_single_title(title: str) -> None:
    """공문 제목 session 값. 위젯이 이미 있으면 다음 실행용 pending만 남긴다."""
    want = str(title or "").strip() or _default_letter_title()
    st.session_state["_pi_pending_single_title"] = want
    try:
        st.session_state["pi_single_title"] = want
    except Exception:
        # StreamlitAPIException: 위젯 생성 후 수정 불가 → pending으로 다음 페인트에 반영
        pass


def _pi_consume_pending_single_title() -> None:
    """제목 위젯 생성 전에 pending 제목을 넣는다."""
    pending = st.session_state.pop("_pi_pending_single_title", None)
    if pending is None:
        return
    try:
        st.session_state["pi_single_title"] = str(pending)
    except Exception:
        st.session_state["_pi_pending_single_title"] = pending


def _pi_apply_open_letter_file(body_key: str, letters: list[dict[str, str]], token: str) -> bool:
    """선택한 제목의 파일 본문이 바뀌었고 입력칸을 그대로 두면 본문을 맞춘다."""
    picked = str(st.session_state.get("pi_letter_src") or "")
    chosen = next((row for row in letters if row.get("label") == picked), None)
    if not chosen or not body_key:
        return False
    new_body = str(chosen.get("body") or "")
    if not _pi_take_letter_file_body(
        picked=picked,
        applied=str(st.session_state.get("_pi_letter_src_applied") or ""),
        token=token,
        applied_token=str(st.session_state.get("_pi_letter_src_token") or ""),
        current=str(st.session_state.get(body_key) or ""),
        previous_file_body=str(st.session_state.get("_pi_letter_src_body") or ""),
        new_body=new_body,
    ):
        return False
    _pi_set_single_title(chosen.get("title") or _default_letter_title())
    try:
        st.session_state[body_key] = new_body
    except Exception:
        st.session_state["pi_hold_letter_body_pending"] = new_body
    st.session_state["_pi_letter_src_applied"] = picked
    st.session_state["_pi_letter_src_token"] = token
    st.session_state["_pi_letter_src_body"] = new_body
    return True


def _default_doc_no(client: str = "") -> str:
    return _format_doc_no(client, "")


PI_MAIL_SIGNATURE = """------------------------------------------------
김혁수 과장 | Hyuksoo Kim (Manager)
영업부 영업1팀 | Sales Department, Sales team 1

M +82-10-6517-0779    E 3023526@gmail.com
T +82-31-366-0799     F +82-31-366-5633

경기도 화성시 팔탄면 서해로 1327-17 신일가스(주) 화성공장
Sinilgas Co., LTD. 1327-17, Seohae-ro, Paltan-myeon, Hwaseong-si, Gyeonggi-do, Korea"""


PI_AFFILIATES = (
    ("신일가스(주) 본사·공장", "광주광역시 광산구 하남산단5번로 122 (장덕동)"),
    ("신일가스(주) 화성공장", "경기도 화성시 팔탄면 서해로 1327-17 (율암리)"),
    ("신일가스(주) 목포공장", "전라남도 영암군 삼호읍 대아로 24 (대불공단)"),
    ("신일가스(주) 완도영업소", "전라남도 완도군 완도읍 청해진로 1590 (죽청리)"),
    ("광양종합가스(주)", "전라남도 광양시 산업로 25 (태인동)"),
    ("나주신일가스(주)", "전라남도 나주시 동수농공단지길 124 (운곡동)"),
    ("(주)신비오켐", "전라남도 여수시 여수산단로 734 (중흥동)"),
    ("가스코아산(주)", "충청남도 아산시 둔포면 윤보선로 521"),
    ("에스앤디(주)", "울산광역시 남구 장생포고래로 317 (매암동)"),
    ("신비오케미컬(주)", "충청남도 서산시 대산읍 대죽산업로 56 (대죽리)"),
)


def _with_mail_signature(body: str) -> str:
    """본문 끝에 텍스트 서명을 붙임. 이미 있으면 중복하지 않음."""
    text = _strip_mail_signature(str(body or ""))
    return f"{text.rstrip()}\n\n{PI_MAIL_SIGNATURE}".rstrip()


def _strip_mail_signature(body: str) -> str:
    """붙인 서명 블록만 뺀다. 본문 안의 '김혁수 과장'은 최종본이므로 자르지 않는다."""
    text = str(body or "").replace("\r\n", "\n").rstrip()
    sig = PI_MAIL_SIGNATURE.strip()
    if sig and text.endswith(sig):
        return text[: -len(sig)].rstrip()
    marker = "\n------------------------------------------------\n"
    idx = text.rfind(marker)
    if idx >= 0 and "Hyuksoo Kim" in text[idx:]:
        return text[:idx].rstrip()
    if text.startswith("------------------------------------------------") and "Hyuksoo Kim" in text:
        return ""
    return text


def _pi_compose_body_keep(current: str, saved: str) -> str:
    """작성 칸의 최종본을 유지한다. 칸이 비었을 때만 저장된 본문을 되돌린다."""
    cur = _strip_mail_signature(current)
    if cur.strip():
        return cur
    return _strip_mail_signature(saved)


def _pi_hold_edit_body(
    hold_body: str,
    *,
    hold_id: str,
    subject: str,
    client: str,
    live: dict | None = None,
) -> str:
    """수정으로 열 때 임시저장 본문과 그 뒤 쓴 최종본 중 긴 쪽을 남긴다."""
    saved = _strip_mail_signature(hold_body)
    row = live if isinstance(live, dict) else load_compose_live()
    later = _strip_mail_signature(str(row.get("body") or ""))
    if not later.strip():
        return saved
    same_hold = bool(str(hold_id or "").strip()) and str(row.get("hold_id") or "") == str(hold_id)
    same_mail = (
        str(row.get("subject") or "").strip() == str(subject or "").strip()
        and str(row.get("client") or "").strip() == str(client or "").strip()
        and bool(str(subject or "").strip() or str(client or "").strip())
    )
    if (same_hold or same_mail) and len(later.strip()) > len(saved.strip()):
        return later
    return saved


def _signature_html() -> str:
    """이름·연락처만. 주소는 계열사 하단에 맞춤."""
    return """
            <div style="font-size:13px;font-weight:700;color:#0f172a;line-height:1.45;">김혁수 과장 | Hyuksoo Kim (Manager)</div>
            <div style="font-size:12px;color:#475569;line-height:1.45;">영업부 영업1팀 | Sales Department, Sales team 1</div>
            <div style="font-size:12px;color:#1e293b;line-height:1.5;padding-top:8px;">M +82-10-6517-0779 &nbsp;&nbsp; E 3023526@gmail.com</div>
            <div style="font-size:12px;color:#1e293b;line-height:1.5;">T +82-31-366-0799 &nbsp;&nbsp; F +82-31-366-5633</div>"""


def _address_html() -> str:
    return """
            <div style="font-size:12px;color:#334155;line-height:1.45;">경기도 화성시 팔탄면 서해로 1327-17 신일가스(주) 화성공장</div>
            <div style="font-size:11px;color:#94a3b8;line-height:1.4;">Sinilgas Co., LTD. 1327-17, Seohae-ro, Paltan-myeon, Hwaseong-si, Gyeonggi-do, Korea</div>"""


def _affiliates_html() -> str:
    """계열사 2열. 오른쪽 칸 가로를 채움."""
    mid = (len(PI_AFFILIATES) + 1) // 2
    left, right = PI_AFFILIATES[:mid], PI_AFFILIATES[mid:]

    def _cell(item: Optional[tuple[str, str]]) -> str:
        if not item:
            return '<td valign="top" width="50%" style="width:50%;padding:0 8px 8px 0;"></td>'
        name, addr = item
        return (
            f'<td valign="top" width="50%" style="width:50%;padding:0 8px 8px 0;'
            f"font-family:'Malgun Gothic','Apple SD Gothic Neo',sans-serif;\">"
            f'<div style="font-size:11px;font-weight:700;color:#0f172a;line-height:1.35;">'
            f"{html_lib.escape(name)}</div>"
            f'<div style="font-size:10px;color:#64748b;line-height:1.35;">'
            f"{html_lib.escape(addr)}</div></td>"
        )

    rows = []
    for i in range(mid):
        l = left[i] if i < len(left) else None
        r = right[i] if i < len(right) else None
        rows.append(f"<tr>{_cell(l)}{_cell(r)}</tr>")
    return (
        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" '
        f'style="width:100%;border-collapse:collapse;">{"".join(rows)}</table>'
    )


def _mail_sig_html() -> str:
    """왼쪽 위 서명, 왼쪽 아래 주소(계열사 하단과 맞춤), 오른쪽 계열사."""
    return f"""
  <tr>
    <td style="padding:18px 0 0;">
      <table role="presentation" width="100%" cellpadding="0" cellspacing="0"
             bgcolor="#f8fafc"
             style="width:100%;border-collapse:collapse;background:#f8fafc;">
        <tr>
          <td colspan="2" style="height:3px;line-height:3px;font-size:0;background:#2563eb;">&nbsp;</td>
        </tr>
        <tr>
          <td valign="top" width="38%" style="width:38%;padding:12px 16px 4px 10px;
              font-family:'Malgun Gothic','Apple SD Gothic Neo',sans-serif;">
            {_signature_html()}
          </td>
          <td valign="top" width="62%" rowspan="2" style="width:62%;padding:12px 10px 12px 8px;">
            {_affiliates_html()}
          </td>
        </tr>
        <tr>
          <td valign="bottom" width="38%" style="width:38%;padding:8px 16px 12px 10px;
              font-family:'Malgun Gothic','Apple SD Gothic Neo',sans-serif;">
            {_address_html()}
          </td>
        </tr>
      </table>
    </td>
  </tr>"""


def _mail_body_html(body: str) -> str:
    main = html_lib.escape(_strip_mail_signature(body)).replace("\n", "<br>\n")
    return f"""<!DOCTYPE html>
<html><body style="margin:0;padding:0;background:#ffffff;">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0"
       style="width:100%;max-width:100%;border-collapse:collapse;font-family:'Malgun Gothic','Apple SD Gothic Neo',sans-serif;font-size:14px;line-height:1.7;color:#1e293b;">
  <tr><td style="padding:2px 2px 8px;">{main}</td></tr>
  {_mail_sig_html()}
</table>
</body></html>"""


def _render_mail_signature_preview() -> None:
    """작성 화면: 서명 위, 주소는 계열사 하단에 맞춤."""
    mid = (len(PI_AFFILIATES) + 1) // 2

    def _col(items: tuple) -> str:
        return "".join(
            f"<div style='margin:0 0 8px;'><b style='font-size:12px;color:#0f172a;'>{html_lib.escape(n)}</b>"
            f"<div style='font-size:11px;color:#64748b;'>{html_lib.escape(a)}</div></div>"
            for n, a in items
        )

    st.markdown(
        "<style>"
        ".pi-mail-sig-preview{overflow:auto;-webkit-overflow-scrolling:touch;max-width:100%;}"
        "@media (max-width:1180px) and (orientation:portrait){"
        ".pi-mail-sig-preview table,.pi-mail-sig-preview tr,"
        ".pi-mail-sig-preview td{display:block!important;width:100%!important;}"
        ".pi-mail-sig-preview .pi-aff-row{display:block!important;}"
        ".pi-mail-sig-preview .pi-aff-row>div{margin-bottom:8px;}"
        "}"
        "@media (min-width:851px) and (max-width:1180px) and (orientation:landscape){"
        ".pi-mail-sig-preview table,.pi-mail-sig-preview tr,"
        ".pi-mail-sig-preview td{display:table!important;}"
        ".pi-mail-sig-preview tr{display:table-row!important;}"
        ".pi-mail-sig-preview td{display:table-cell!important;width:auto!important;}"
        ".pi-mail-sig-preview .pi-aff-row{display:flex!important;}"
        "}"
        "</style>"
        "<div class='pi-mail-sig-preview' style='background:#f8fafc;border-top:3px solid #2563eb;padding:12px 8px;'>"
        "<table style='width:100%;border-collapse:collapse;'>"
        "<tr>"
        "<td style='width:38%;vertical-align:top;padding:0 16px 4px 0;'>"
        "<div style='font-size:13px;font-weight:700;'>김혁수 과장 | Hyuksoo Kim (Manager)</div>"
        "<div style='font-size:12px;color:#475569;'>영업부 영업1팀 | Sales Department, Sales team 1</div>"
        "<div style='font-size:12px;padding-top:8px;'>M +82-10-6517-0779 &nbsp; E 3023526@gmail.com</div>"
        "<div style='font-size:12px;'>T +82-31-366-0799 &nbsp; F +82-31-366-5633</div>"
        "</td>"
        "<td rowspan='2' style='width:62%;vertical-align:top;padding:0 0 0 8px;'>"
        "<div class='pi-aff-row' style='display:flex;gap:16px;'>"
        f"<div style='flex:1;'>{_col(PI_AFFILIATES[:mid])}</div>"
        f"<div style='flex:1;'>{_col(PI_AFFILIATES[mid:])}</div>"
        "</div></td></tr>"
        "<tr><td style='width:38%;vertical-align:bottom;padding:8px 16px 0 0;'>"
        "<div style='font-size:12px;color:#334155;'>경기도 화성시 팔탄면 서해로 1327-17 신일가스(주) 화성공장</div>"
        "<div style='font-size:11px;color:#94a3b8;'>Sinilgas Co., LTD. 1327-17, Seohae-ro, Paltan-myeon, Hwaseong-si, Gyeonggi-do, Korea</div>"
        "</td></tr></table></div>",
        unsafe_allow_html=True,
    )


def _pi_attach_letter_pdf(include_body: bool | None = None) -> bool:
    """공문 PDF를 첨부할지. 공문내용 첨부를 끄면 일반 메일."""
    if include_body is None:
        include_body = bool(st.session_state.get("pi_include_letter_body", True))
    return bool(include_body)


def _plain_mail_intro(client: str = "") -> str:
    """일반 메일 기본 본문(공문 안내문 없음)."""
    name = str(client or "").strip()
    if name:
        return f"{name} 귀중\n\n"
    return ""


def cc_for_plain_mail(cc: str, *, attach_letter: bool) -> str:
    """참조(Cc)는 공문내용 첨부를 끈 일반 메일에만 붙인다."""
    if attach_letter:
        return ""
    return str(cc or "").strip()


def keep_existing_mail_compose(
    *,
    title: str,
    body: str,
    existing_subject: str | None,
    existing_body: str | None,
    keep: bool,
) -> tuple[str, str]:
    """메일 작성 중 공문 첨부를 다시 켜도 제목·본문은 덮지 않는다."""
    if not keep:
        return str(title or ""), str(body or "")
    subj = str(title or "") if existing_subject is None else str(existing_subject)
    bod = str(body or "") if existing_body is None else str(existing_body)
    return subj, bod


def _compose_live_payload(draft: dict) -> dict:
    """새로고침 후에도 남길 메일 제목·본문."""
    return {
        "subject": str(draft.get("subject") or ""),
        "body": _strip_mail_signature(str(draft.get("body") or "")),
        "to": str(draft.get("to") or ""),
        "cc": str(draft.get("cc") or ""),
        "client": str(draft.get("client") or ""),
        "hold_id": str(draft.get("hold_id") or st.session_state.get("pi_hold_editing_id") or ""),
    }


def save_compose_live(draft: dict | None, path: str | None = None) -> None:
    """마지막 메일 작성을 파일에 남긴다."""
    if not isinstance(draft, dict):
        return
    target = path or PI_COMPOSE_LIVE
    payload = _compose_live_payload(draft)
    try:
        _ensure_dirs()
        folder = os.path.dirname(target)
        if folder:
            os.makedirs(folder, exist_ok=True)
        with open(target, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
            f.write("\n")
    except OSError:
        return


def load_compose_live(path: str | None = None) -> dict:
    """저장된 마지막 메일 작성. 없으면 빈 dict."""
    target = path or PI_COMPOSE_LIVE
    if not os.path.isfile(target):
        return {}
    try:
        with open(target, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, json.JSONDecodeError):
        return {}
    return data if isinstance(data, dict) else {}


def clear_compose_live(path: str | None = None) -> None:
    target = path or PI_COMPOSE_LIVE
    try:
        if os.path.isfile(target):
            os.remove(target)
    except OSError:
        return


def bulk_custom_mail_payload(
    *,
    subject: str,
    body: str,
    cc: str = "",
    attach_letter: bool = False,
    letter_title: str = "",
    letter_body: str = "",
    effective: str = "",
    source_client: str = "",
    extra_files: list | None = None,
) -> dict:
    """개별 발송에서 쓴 메일을 일괄 발송이 읽을 공통 내용으로 만든다."""
    subj = str(subject or "").strip()
    text = _strip_mail_signature(str(body or "")).strip()
    if not subj and not text:
        return {}
    files: list[dict] = []
    for one in extra_files or []:
        if isinstance(one, dict):
            name = str(one.get("name") or "").strip()
            data = one.get("data")
        elif isinstance(one, (tuple, list)) and len(one) == 2:
            name = str(one[0] or "").strip()
            data = one[1]
        else:
            continue
        if name and isinstance(data, (bytes, bytearray)) and data:
            files.append({"name": name, "data": bytes(data)})
    return {
        "subject": subj,
        "body": text,
        "cc": str(cc or "").strip(),
        "attach_letter": bool(attach_letter),
        "letter_title": str(letter_title or "").strip(),
        "letter_body": str(letter_body or ""),
        "effective": str(effective or "").strip(),
        "source_client": str(source_client or "").strip(),
        "extra_files": files,
    }


def bulk_custom_extra_attachments(payload: dict | None) -> list[tuple[str, bytes]]:
    """일괄 발송에 넘긴 추가 첨부."""
    out: list[tuple[str, bytes]] = []
    for one in (payload or {}).get("extra_files") or []:
        if not isinstance(one, dict):
            continue
        name = str(one.get("name") or "").strip()
        data = one.get("data")
        if name and isinstance(data, (bytes, bytearray)) and data:
            out.append((name, bytes(data)))
    return out


def bulk_letter_choice_payload(
    picked: str,
    letters: list[dict] | None,
    *,
    fallback_title: str = "",
    fallback_body: str = "",
) -> dict:
    """일괄 발송에서 지정한 공문 제목·본문. 목록에 없으면 직접 적은 제목을 쓴다."""
    label = str(picked or "").strip()
    for row in letters or []:
        if str(row.get("label") or "") == label:
            return {
                "letter_title": str(row.get("title") or label).strip(),
                "letter_body": str(row.get("body") or fallback_body or ""),
                "letter_label": label,
            }
    if label:
        return {
            "letter_title": label,
            "letter_body": str(fallback_body or ""),
            "letter_label": label,
        }
    return {
        "letter_title": str(fallback_title or "").strip(),
        "letter_body": str(fallback_body or ""),
        "letter_label": "",
    }


def bulk_letter_pdf_ready(
    *,
    attach_letter: bool,
    letter_label: str = "",
    letter_title: str = "",
    uploaded_bytes: bytes | None = None,
) -> bool:
    """공문 PDF를 붙이려면 공문을 지정했거나 PDF 파일을 올려야 한다."""
    if not attach_letter:
        return True
    if isinstance(uploaded_bytes, (bytes, bytearray)) and uploaded_bytes:
        return True
    return bool(str(letter_label or letter_title or "").strip())


def bulk_typed_client_email(value: object) -> str:
    """일괄 발송 표에 적은 메일. 미등록 표시는 빈 값으로 본다."""
    text = str(value or "").strip()
    if not text or text in ("(미등록)", "미등록"):
        return ""
    hit = _EMAIL_RE.search(text)
    return hit.group(0) if hit else ""


def save_bulk_unregistered_emails(
    rows: pd.DataFrame | list[dict] | None,
    mail_df: pd.DataFrame | None,
) -> tuple[pd.DataFrame, list[str]]:
    """일괄 발송에서 미등록 거래처에 적은 메일을 연락처로 저장한다."""
    base = (
        mail_df.copy()
        if isinstance(mail_df, pd.DataFrame)
        else pd.DataFrame(columns=["거래처", "이메일", "비고"])
    )
    if isinstance(rows, pd.DataFrame):
        records = rows.to_dict("records")
    elif isinstance(rows, list):
        records = [row for row in rows if isinstance(row, dict)]
    else:
        records = []
    saved: list[str] = []
    for row in records:
        client = str(row.get("거래처") or "").strip()
        typed = bulk_typed_client_email(row.get("이메일"))
        if not client or not typed:
            continue
        current = lookup_email(client, base)
        if current:
            continue
        try:
            base = upsert_mail_contact(
                base,
                client=client,
                email=typed,
                note="일괄발송 입력",
            )
        except ValueError:
            continue
        saved.append(client)
    return base, saved


def _pi_commit_bulk_email_on_leave() -> None:
    """일괄 발송 표에서 메일 칸을 벗어나면 입력값을 먼저 확정한다."""
    st.components.v1.html(
        """<script>
        (function(){
          try {
            var doc = window.parent.document;
            if (doc._piBulkEmailCommit) return;
            doc._piBulkEmailCommit = true;
            doc.addEventListener('pointerdown', function(ev) {
              var ta = doc.querySelector('textarea.gdg-input');
              if (!ta) return;
              if (ev.target === ta || ta.contains(ev.target)) return;
              ta.dispatchEvent(new KeyboardEvent('keydown', {
                key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true
              }));
            }, true);
          } catch (e) {}
        })();
        </script>""",
        height=0,
    )


def _pi_bulk_source_mail() -> dict:
    """일괄 발송이 보낼 개별 발송 내용. 작성 칸이 있으면 그 값을 쓴다."""
    draft = st.session_state.get("pi_mail_draft")
    draft = dict(draft) if isinstance(draft, dict) else {}
    subject = str(st.session_state.get("pi_mail_compose_subject") or draft.get("subject") or "").strip()
    body = _strip_mail_signature(
        str(st.session_state.get("pi_mail_compose_body") or draft.get("body") or "")
    )
    pack = st.session_state.get("_pi_left_pack")
    pack = dict(pack) if isinstance(pack, dict) else {}
    attach = st.session_state.get("pi_mail_attach_letter")
    if attach is None:
        attach = st.session_state.get("pi_include_letter_body", True)
    extra = _pi_compose_extra_attachments()
    return {
        "subject": subject,
        "body": body,
        "cc": str(st.session_state.get("pi_single_cc") or draft.get("cc") or "").strip(),
        "attach_letter": bool(attach),
        "letter_title": str(pack.get("title") or "").strip(),
        "letter_body": str(pack.get("letter_body") or ""),
        "effective": str(pack.get("effective_s") or "").strip(),
        "extra_files": [{"name": name, "data": data} for name, data in extra],
    }


def _render_bulk_single_mail_preview() -> dict:
    """일괄 발송 위쪽에 개별 발송 제목·본문을 보여 준다."""
    mail = _pi_bulk_source_mail()
    st.markdown("##### 개별 발송 내용")
    if not mail["subject"] and not str(mail["body"] or "").strip():
        st.info("개별 발송에서 메일 제목과 본문을 작성하면 여기에 보입니다.")
        return mail
    st.caption("메일 제목")
    st.text(mail["subject"] or "(제목 없음)")
    st.caption("메일 본문")
    st.text(mail["body"] or "(본문 없음)")
    cc = str(mail.get("cc") or "").strip()
    if cc and not mail.get("attach_letter"):
        st.caption(f"참조: {cc}")
    extras = bulk_custom_extra_attachments(mail)
    if extras:
        names = ", ".join(name for name, _ in extras)
        st.caption(f"추가 첨부 {len(extras)}개 — {names}")
    return mail


def _render_bulk_letter_attach(mail: dict) -> dict:
    """일괄 발송에서 첨부할 공문 PDF를 지정한다."""
    st.markdown("##### 공문 PDF")
    if "pi_bulk_attach_letter" not in st.session_state:
        st.session_state["pi_bulk_attach_letter"] = bool(mail.get("attach_letter"))
    attach = bool(st.checkbox("공문 PDF 첨부", key="pi_bulk_attach_letter"))
    picked_payload = {
        "attach_letter": attach,
        "letter_title": str(mail.get("letter_title") or "").strip(),
        "letter_body": str(mail.get("letter_body") or ""),
        "letter_label": "",
        "effective": str(mail.get("effective") or "").strip(),
        "letter_pdf_name": "",
        "letter_pdf_bytes": None,
        "ready": True,
    }
    if not attach:
        st.caption("공문 PDF는 첨부하지 않습니다.")
        return picked_payload

    letters = _pi_price_letter_choices()
    by_label = {str(row.get("label") or ""): row for row in letters if row.get("label")}
    if by_label:
        picked = st.selectbox(
            "공문 제목",
            list(by_label),
            key="pi_bulk_letter_src",
            index=None,
            placeholder="첨부할 공문을 지정하세요",
            accept_new_options=True,
        )
        chosen = bulk_letter_choice_payload(
            str(picked or ""),
            letters,
            fallback_title="",
            fallback_body=picked_payload["letter_body"],
        )
        if str(picked or "").strip():
            picked_payload.update(chosen)
    else:
        if "pi_bulk_letter_title" not in st.session_state:
            st.session_state["pi_bulk_letter_title"] = picked_payload["letter_title"]
        typed = st.text_input(
            "공문 제목",
            key="pi_bulk_letter_title",
            placeholder="첨부할 공문 제목을 지정하세요",
        )
        chosen = bulk_letter_choice_payload(
            str(typed or ""),
            [],
            fallback_title="",
            fallback_body=picked_payload["letter_body"],
        )
        if str(typed or "").strip():
            picked_payload.update(chosen)

    uploaded = st.file_uploader(
        "공문 PDF 파일",
        type=["pdf"],
        key="pi_bulk_letter_pdf",
        help="파일을 지정하면 그 PDF를 첨부합니다. 비워 두면 지정한 공문을 거래처별 PDF로 만듭니다.",
    )
    files = _uploaded_mail_attachments(uploaded)
    if files:
        picked_payload["letter_pdf_name"] = files[0][0]
        picked_payload["letter_pdf_bytes"] = files[0][1]
        st.caption(f"지정 공문 PDF: `{files[0][0]}`")
    elif picked_payload["letter_label"]:
        title_show = picked_payload["letter_title"] or picked_payload["letter_label"]
        st.caption(f"지정 공문 「{title_show}」을 거래처별 PDF로 만들어 첨부합니다.")
    else:
        st.caption("첨부할 공문을 지정하거나 공문 PDF 파일을 올리세요.")

    picked_payload["ready"] = bulk_letter_pdf_ready(
        attach_letter=True,
        letter_label=str(picked_payload.get("letter_label") or ""),
        uploaded_bytes=picked_payload.get("letter_pdf_bytes"),
    )
    return picked_payload


def _remember_mail_compose_text() -> None:
    """지금 칸의 제목·본문을 초안과 파일에 남긴다. 새로고침해도 돌아온다."""
    subj_key = "pi_mail_compose_subject"
    body_key = "pi_mail_compose_body"
    if subj_key not in st.session_state and body_key not in st.session_state:
        return
    draft = st.session_state.get("pi_mail_draft")
    draft = dict(draft) if isinstance(draft, dict) else {}
    if subj_key in st.session_state:
        draft["subject"] = str(st.session_state.get(subj_key) or "")
    if body_key in st.session_state:
        draft["body"] = _strip_mail_signature(str(st.session_state.get(body_key) or ""))
    st.session_state["pi_mail_draft"] = draft
    st.session_state["pi_mail_text_edited"] = True
    save_compose_live(draft)


def _rehydrate_compose_text() -> None:
    """탭을 옮기거나 다시 열어도 마지막 메일 제목·본문을 칸에 되돌린다."""
    subj_key = "pi_mail_compose_subject"
    body_key = "pi_mail_compose_body"
    if subj_key in st.session_state or body_key in st.session_state:
        _remember_mail_compose_text()
        return
    saved = load_compose_live()
    subject = str(saved.get("subject") or "")
    body = _strip_mail_signature(str(saved.get("body") or ""))
    draft = st.session_state.get("pi_mail_draft")
    draft = dict(draft) if isinstance(draft, dict) else {}
    if not subject.strip() and not body.strip():
        subject = str(draft.get("subject") or "")
        body = _strip_mail_signature(str(draft.get("body") or ""))
    if not subject.strip() and not body.strip():
        return
    st.session_state[subj_key] = subject
    st.session_state[body_key] = body
    draft["subject"] = subject
    draft["body"] = body
    if "to" not in draft:
        draft["to"] = str(saved.get("to") or "")
    if "cc" not in draft:
        draft["cc"] = str(saved.get("cc") or "")
    st.session_state["pi_mail_draft"] = draft
    st.session_state["pi_mail_text_edited"] = True
    st.session_state["pi_left_mode"] = "mail"


def _restore_compose_live() -> None:
    """세션이 비면 파일의 마지막 제목·본문을 메일 작성에 넣는다."""
    if st.session_state.get("pi_mail_draft") or st.session_state.get("_pi_compose_live_restored"):
        return
    st.session_state["_pi_compose_live_restored"] = True
    saved = load_compose_live()
    subject = str(saved.get("subject") or "")
    body = _strip_mail_signature(str(saved.get("body") or ""))
    if not subject.strip() and not body.strip():
        return
    draft = {
        "to": str(saved.get("to") or ""),
        "cc": str(saved.get("cc") or ""),
        "subject": subject,
        "body": body,
        "pdf_name": "",
        "client": str(saved.get("client") or ""),
        "staff": "",
        "items": 0,
        "plain": True,
    }
    st.session_state["pi_mail_draft"] = draft
    if "pi_mail_compose_subject" not in st.session_state:
        st.session_state["pi_mail_compose_subject"] = subject
    if "pi_mail_compose_body" not in st.session_state:
        st.session_state["pi_mail_compose_body"] = body
    st.session_state["pi_mail_text_edited"] = True
    st.session_state["pi_left_mode"] = "mail"


def _mail_compose_in_progress() -> bool:
    """왼쪽 메일 작성 초안이 있으면 True(미리보기·다른 탭을 다녀와도 유지)."""
    if st.session_state.get("pi_hold_editing_id"):
        return True
    draft = st.session_state.get("pi_mail_draft")
    if isinstance(draft, dict):
        if str(draft.get("subject") or "").strip() or _strip_mail_signature(str(draft.get("body") or "")).strip():
            return True
    if st.session_state.get("pi_mail_text_edited"):
        return True
    if "pi_mail_compose_subject" in st.session_state or "pi_mail_compose_body" in st.session_state:
        return True
    saved = load_compose_live()
    return bool(
        str(saved.get("subject") or "").strip()
        or _strip_mail_signature(str(saved.get("body") or "")).strip()
    )


def _pi_seed_compose_widgets_from_draft(draft: dict | None = None) -> None:
    """미리보기 등으로 칸이 비었으면 초안 제목·본문을 다시 넣는다."""
    draft = dict(draft or st.session_state.get("pi_mail_draft") or {})
    subj = str(draft.get("subject") or "")
    body = _strip_mail_signature(str(draft.get("body") or ""))
    live_subj = str(st.session_state.get("pi_mail_compose_subject") or "")
    live_body = _strip_mail_signature(str(st.session_state.get("pi_mail_compose_body") or ""))
    if subj.strip() and not live_subj.strip():
        st.session_state["pi_mail_compose_subject"] = subj
    if body.strip() and not live_body.strip():
        st.session_state["pi_mail_compose_body"] = body


def _mail_letter_sync_token(letter_kwargs: dict, *, attach_letter: bool) -> tuple:
    paras = (letter_kwargs or {}).get("letter_paras") or {}
    body_bits = tuple(str(paras.get(c) or "") for c in _BODY_CELL_ORDER)
    item_bits = tuple(
        (
            str(it.get("품목명") or ""),
            str(it.get("인상단가") or it.get("단가") or ""),
        )
        for it in ((letter_kwargs or {}).get("items") or [])
    )
    return (
        bool(attach_letter),
        str((letter_kwargs or {}).get("client") or ""),
        str((letter_kwargs or {}).get("title") or ""),
        str((letter_kwargs or {}).get("doc_no") or ""),
        str((letter_kwargs or {}).get("effective") or ""),
        body_bits,
        item_bits,
    )


def _sync_mail_letter_attachment(
    *,
    letter_kwargs: dict,
    pdf_name: str,
    attach_letter: bool,
    force: bool = False,
    need_xlsx: bool = True,
) -> bool:
    """메일 초안은 두고 공문 PDF·엑셀 첨부만 맞춘다."""
    token = _mail_letter_sync_token(letter_kwargs, attach_letter=attach_letter)
    have_pdf = bool(st.session_state.get("pi_pdf_bytes"))
    if (
        not force
        and st.session_state.get("pi_mail_letter_token") == token
        and (not attach_letter or have_pdf)
    ):
        st.session_state["pi_mail_attach_letter"] = bool(attach_letter)
        return True
    st.session_state["pi_mail_attach_letter"] = bool(attach_letter)
    draft = dict(st.session_state.get("pi_mail_draft") or {})
    if attach_letter:
        try:
            pdf_bytes = _build_letter_pdf_bytes(**letter_kwargs)
            st.session_state["pi_pdf_bytes"] = pdf_bytes
            st.session_state["pi_pdf_name"] = pdf_name
            st.session_state.pop("pi_pdf_error", None)
        except Exception as e:
            st.session_state.pop("pi_pdf_bytes", None)
            st.session_state["pi_pdf_error"] = str(e)
            return False
        if need_xlsx:
            try:
                xlsx = _build_letter_bytes(**letter_kwargs)
                st.session_state["pi_dl_bytes"] = xlsx
                st.session_state["pi_dl_name"] = str(pdf_name or "공문.pdf").replace(
                    ".pdf", ".xlsx"
                )
            except Exception:
                pass
        if draft:
            draft["pdf_name"] = pdf_name
            draft["plain"] = False
            st.session_state["pi_mail_draft"] = draft
    else:
        st.session_state.pop("pi_pdf_bytes", None)
        st.session_state.pop("pi_pdf_error", None)
        st.session_state["pi_pdf_name"] = ""
        if draft:
            draft["pdf_name"] = ""
            draft["plain"] = True
            st.session_state["pi_mail_draft"] = draft
    st.session_state["pi_mail_letter_token"] = token
    return True


def _ensure_compose_letter_pdf(letter_kwargs: dict, pdf_name: str) -> bool:
    """메일 작성은 이미 열린 뒤, 발송 직전에만 PDF를 만든다."""
    if not _pi_attach_letter_pdf():
        return True
    if st.session_state.get("pi_pdf_bytes"):
        return True
    return _sync_mail_letter_attachment(
        letter_kwargs=letter_kwargs,
        pdf_name=pdf_name,
        attach_letter=True,
        force=True,
        need_xlsx=False,
    )


def _default_mail_body(client: str, effective: str, items: list[dict]) -> str:
    lines = [
        f"{client} 귀중",
        "",
        "항상 저희 신일가스를 이용해 주셔서 감사드립니다.",
        "첨부와 같이 공급 단가 조정을 안내드립니다.",
        "",
        f"시행일: {_format_korean_effective(effective)}",
        "",
    ]
    for it in items:
        name = str(it.get("품목명") or "")
        old = float(it.get("기존단가") or 0)
        new = float(it.get("인상적용단가") or 0)
        lines.append(f"· {name}: {old:,.0f}원 ➠ {new:,.0f}원")
    lines.extend(["", "신일가스(주) 화성공장", "문의: 031-366-0799"])
    return "\n".join(lines)


def _build_letter_bytes(
    *,
    client: str,
    email: str,
    title: str,
    body: str,
    effective: str,
    contact: str,
    items: list[dict],
    doc_no: str = "",
    send_date: Optional[date] = None,
    letter_paras: Optional[dict[str, str]] = None,
    c37_override: str = "",
    c38_override: str = "",
    include_old_price: bool | None = None,
) -> bytes:
    tpl = resolve_letter_template()
    return fill_letter_workbook(
        tpl,
        client=client,
        email=email,
        title=title,
        body=body,
        effective=effective,
        contact=contact,
        items=items,
        doc_no=doc_no,
        send_date=send_date,
        letter_paras=letter_paras,
        c37_override=c37_override,
        c38_override=c38_override,
        include_old_price=include_old_price,
    )


def _ensure_kr_font_ttf() -> str:
    """한글 TTF 경로. TTC면 첫 폰트를 캐시 폴더에 풀어 씀."""
    _ensure_dirs()
    os.makedirs(PI_FONTS_DIR, exist_ok=True)
    for path in _KR_FONT_CANDIDATES:
        if not path or not os.path.isfile(path):
            continue
        low = path.lower()
        if low.endswith(".ttf") or low.endswith(".otf"):
            return path
        if low.endswith(".ttc"):
            out = os.path.join(PI_FONTS_DIR, "kr-from-ttc.ttf")
            if os.path.isfile(out) and os.path.getsize(out) > 1000:
                return out
            try:
                from fontTools.ttLib import TTCollection

                ttc = TTCollection(path)
                ttc.fonts[0].save(out)
                if os.path.isfile(out) and os.path.getsize(out) > 1000:
                    return out
            except Exception:
                continue
    # 시스템/캐시 없을 때 NanumGothic 자동 다운로드
    dl = os.path.join(PI_FONTS_DIR, "NanumGothic.ttf")
    if os.path.isfile(dl) and os.path.getsize(dl) > 100_000:
        return dl
    urls = (
        "https://cdn.jsdelivr.net/gh/google/fonts@main/ofl/nanumgothic/NanumGothic-Regular.ttf",
        "https://cdn.jsdelivr.net/npm/@fontsource/nanum-gothic@5.0.0/files/nanum-gothic-korean-400-normal.woff",
        "https://github.com/google/fonts/raw/main/ofl/nanumgothic/NanumGothic-Regular.ttf",
    )
    try:
        import urllib.request

        for url in urls:
            # woff는 fpdf2 미지원 — ttf/otf만
            if url.lower().endswith(".woff") or url.lower().endswith(".woff2"):
                continue
            tmp = dl + ".part"
            try:
                req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
                with urllib.request.urlopen(req, timeout=60) as resp:
                    data = resp.read()
                if not data or len(data) < 100_000:
                    continue
                with open(tmp, "wb") as f:
                    f.write(data)
                os.replace(tmp, dl)
                if os.path.isfile(dl) and os.path.getsize(dl) > 100_000:
                    return dl
            except Exception:
                try:
                    if os.path.isfile(tmp):
                        os.remove(tmp)
                except Exception:
                    pass
                continue
    except Exception:
        pass
    raise RuntimeError(
        "한글 PDF 폰트를 찾을 수 없습니다. "
        f"`{PI_FONTS_DIR}`에 NotoSansKR-Regular.ttf 또는 NanumGothic.ttf 를 두세요. "
        "또는 `python3 -m pip install -r requirements.txt` 후 앱을 재시작하세요."
    )


def _extract_template_images(template_path: str) -> dict[str, str]:
    """양식 xlsx 이미지 → PNG 캐시. header / footer / stamp."""
    out: dict[str, str] = {}
    os.makedirs(PI_FONTS_DIR, exist_ok=True)
    cached = {
        "header": os.path.join(PI_FONTS_DIR, "logo_header.png"),
        "footer": os.path.join(PI_FONTS_DIR, "logo_footer.png"),
        "stamp": os.path.join(PI_FONTS_DIR, "stamp.png"),
    }
    if all(os.path.isfile(p) for p in cached.values()):
        return cached
    if load_workbook is None or not os.path.isfile(template_path):
        return {k: v for k, v in cached.items() if os.path.isfile(v)}
    try:
        from PIL import Image as PILImage

        wb = load_workbook(template_path)
        ws = wb.active
        blobs: list[bytes] = []
        for img in getattr(ws, "_images", []) or []:
            try:
                blobs.append(img._data())
            except Exception:
                continue
        wb.close()
        # 크기 기준으로 분류: 가로 긴 로고 2개 + 정사각 도장
        decoded: list[tuple[int, int, bytes, str]] = []
        for raw in blobs:
            ext = "png"
            if raw[:6] in (b"GIF87a", b"GIF89a"):
                ext = "gif"
            elif raw[:2] == b"\xff\xd8":
                ext = "jpg"
            elif raw[:8] == b"\x89PNG\r\n\x1a\n":
                ext = "png"
            else:
                continue
            tmp = os.path.join(PI_FONTS_DIR, f"_tmp_img.{ext}")
            with open(tmp, "wb") as f:
                f.write(raw)
            im = PILImage.open(tmp).convert("RGBA")
            decoded.append((im.width, im.height, raw, ext))
            im.close()
            try:
                os.remove(tmp)
            except OSError:
                pass
        logos = sorted(
            [d for d in decoded if d[0] >= d[1] * 1.5],
            key=lambda x: -(x[0] * x[1]),
        )
        stamps = sorted(
            [d for d in decoded if d[0] < d[1] * 1.5],
            key=lambda x: -(x[0] * x[1]),
        )
        mapping = []
        if logos:
            mapping.append(("header", logos[0]))
        if len(logos) > 1:
            mapping.append(("footer", logos[1]))
        elif logos:
            mapping.append(("footer", logos[0]))
        if stamps:
            mapping.append(("stamp", stamps[0]))
        for key, (w, h, raw, ext) in mapping:
            path = cached[key]
            if ext == "png":
                with open(path, "wb") as f:
                    f.write(raw)
            else:
                tmp = os.path.join(PI_FONTS_DIR, f"_conv.{ext}")
                with open(tmp, "wb") as f:
                    f.write(raw)
                PILImage.open(tmp).convert("RGBA").save(path)
                try:
                    os.remove(tmp)
                except OSError:
                    pass
            out[key] = path
            del w, h
    except Exception:
        pass
    for k, v in cached.items():
        if k not in out and os.path.isfile(v):
            out[k] = v
    return out


def _pdf_wrap_lines(pdf, text: str, max_w: float) -> list[str]:
    """폭에 맞춰 줄바꿈 (공백·한글 혼합)."""
    t = str(text or "").replace("\t", " ")
    if not t.strip():
        return [""]
    out: list[str] = []
    for para in t.split("\n"):
        if not para:
            out.append("")
            continue
        line = ""
        for ch in para:
            trial = line + ch
            if pdf.get_string_width(trial) <= max_w:
                line = trial
            else:
                if line:
                    out.append(line)
                line = ch
        out.append(line)
    return out if out else [""]


def build_letter_pdf(
    *,
    client: str,
    title: str,
    effective: str,
    items: list[dict],
    doc_no: str = "",
    send_date: Optional[date] = None,
    letter_paras: Optional[dict[str, str]] = None,
    contact: str = "031-366-0799",
    email: str = "",
    body: str = "",
    **_extra: Any,
) -> bytes:
    """업체 전송용 공문 PDF (A4). 인상율/% 문구는 넣지 않음.

    단가표가 1장에 안 들어가면 본문에 「후면첨부」를 적고,
    2장에 동일 양식(헤더·하단 로고/대표자/도장/회사명)으로 단가표를 표시한다.
    """
    del email, body  # 메일본문·주소는 PDF 헤더에 불필요
    try:
        from fpdf import FPDF
    except Exception as e:  # pragma: no cover
        raise RuntimeError("fpdf2 패키지가 필요합니다. pip install fpdf2") from e

    font_path = _ensure_kr_font_ttf()
    tpl = resolve_letter_template()
    imgs = _extract_template_images(tpl)
    send_date = send_date or date.today()
    doc_no = _format_doc_no(client, doc_no)
    paras = letter_paras if letter_paras is not None else dict(_DEFAULT_LETTER_PARAS)
    send_s = send_date.strftime("%Y.%m.%d") if hasattr(send_date, "strftime") else str(send_date)
    clean = [it for it in items if str(it.get("품목명") or "").strip()]

    class LetterPDF(FPDF):
        def footer(self) -> None:  # noqa: N802
            pass

    pdf = LetterPDF(orientation="P", unit="mm", format="A4")
    # 페이지 넘김은 직접 제어 (푸터·양식 유지)
    pdf.set_auto_page_break(auto=False)
    pdf.add_page()
    pdf.add_font("kr", "", font_path)
    bold_path = font_path
    for cand in (
        font_path.replace("Regular", "Bold"),
        os.path.join(PI_FONTS_DIR, "NotoSansKR-Bold.ttf"),
        os.path.join(PI_FONTS_DIR, "NanumGothicBold.ttf"),
    ):
        if cand != font_path and os.path.isfile(cand):
            bold_path = cand
            break
    try:
        pdf.add_font("kr", "B", bold_path)
    except Exception:
        pdf.add_font("kr", "B", font_path)

    left = 18.0
    usable = 210.0 - left - 18.0
    footer_top = 248.0  # 하단 로고·대표자 시작 Y (양면 공통)
    content_max = footer_top - 6.0

    def _rule_bar(y0: float, *, height: float = 1.6, gray: int = 200) -> float:
        pdf.set_fill_color(gray, gray, gray)
        pdf.rect(left, y0, usable, height, style="F")
        return y0 + height

    def _draw_letterhead(*, include_meta: bool = True) -> float:
        """상단 양식(로고·주소·문서정보). 1·2장 공통."""
        y = 8.0
        header = imgs.get("header")
        if header and os.path.isfile(header):
            try:
                logo_w = 72.0
                pdf.image(header, x=left + (usable - logo_w) / 2.0, y=y, w=logo_w)
                y += 26.0
            except Exception:
                y += 6.0
        else:
            y += 6.0

        y = _rule_bar(y, height=1.4, gray=205)
        pdf.set_xy(left, y + 1.2)
        pdf.set_font("kr", "", 8)
        pdf.set_text_color(30, 30, 30)
        addr = (
            "우 18524 경기도 화성시 팔탄면 서해로 1327-17"
            f"    /    전화 {contact or '031-366-0799'}    /    FAX 031-366-5633"
        )
        pdf.multi_cell(usable, 4.0, addr, align="C")
        y = pdf.get_y() + 1.2
        y = _rule_bar(y, height=1.4, gray=205)
        y += 3.5

        if include_meta:
            pdf.set_xy(left, y)
            pdf.set_font("kr", "", 12)
            for line in (
                f"문서번호 : {doc_no}",
                f"발송일자 : {send_s}",
                f"수    신 : {client}",
                f"제    목 : {title}",
            ):
                pdf.set_x(left)
                pdf.cell(usable, 7.0, line, new_x="LMARGIN", new_y="NEXT")
            y = pdf.get_y() + 2.0
            y = _rule_bar(y, height=2.0, gray=190)
            y += 4.0
        pdf.set_y(y)
        return y

    def _draw_page_footer() -> None:
        """하단 큰 로고·대표자+도장·회사명 — 매 페이지."""
        footer_y = footer_top
        footer_logo = imgs.get("footer") or imgs.get("header")
        stamp = imgs.get("stamp")
        if footer_logo and os.path.isfile(footer_logo):
            try:
                pdf.image(footer_logo, x=left, y=footer_y, w=78.0)
            except Exception:
                pass

        rep = "대표자 : 유 봉 래"
        pdf.set_font("kr", "B", 12)
        pdf.set_text_color(30, 30, 30)
        rep_w = pdf.get_string_width(rep)
        rep_x = left + usable - max(rep_w + 4, 42)
        rep_y = footer_y + 8.0
        pdf.set_xy(rep_x, rep_y)
        pdf.cell(rep_w + 2, 7, rep, align="L")
        if stamp and os.path.isfile(stamp):
            try:
                stamp_x = rep_x + max(rep_w - 18, 22)
                pdf.image(stamp, x=stamp_x, y=rep_y - 6.0, w=22.0)
            except Exception:
                pass

        line_y = footer_y + 26.0
        pdf.set_draw_color(180, 180, 180)
        pdf.set_line_width(0.45)
        pdf.line(left, line_y, left + usable, line_y)
        pdf.set_xy(left, line_y + 3.0)
        pdf.set_font("kr", "B", 12)
        pdf.cell(usable, 7, "(주) 신 일 가 스", align="C")

    show_old_price = _pi_include_old_price(
        None if "include_old_price" not in _extra else bool(_extra.get("include_old_price"))
    )

    def _draw_price_table(start_y: Optional[float] = None) -> float:
        """단가 조정 표 + 시행일. 반환: 끝난 Y."""
        if start_y is not None:
            pdf.set_y(start_y)
        headers = _pi_letter_price_headers(show_old_price)
        col_w = [usable * 0.24, usable * 0.10, usable * 0.36, usable * 0.18, usable * 0.12]
        row_h = 7.0
        letter_rows = _pi_letter_price_rows(clean, effective)

        pdf.set_font("kr", "B", 11)
        pdf.set_text_color(15, 23, 42)
        pdf.set_x(left)
        pdf.cell(usable, 7, "단가 조정 내용", align="C", new_x="LMARGIN", new_y="NEXT")
        pdf.ln(1.5)

        pdf.set_font("kr", "B", 9)
        pdf.set_fill_color(15, 118, 110)
        pdf.set_text_color(255, 255, 255)
        pdf.set_x(left)
        for i, h in enumerate(headers):
            pdf.cell(col_w[i], row_h, h, border=1, fill=True, align="C")
        pdf.ln(row_h)
        pdf.set_text_color(15, 23, 42)
        pdf.set_font("kr", "", 9)

        for row in letter_rows:
            # 2장에서도 푸터를 침범하지 않도록 페이지 넘김(양식 유지)
            if pdf.get_y() + row_h > content_max:
                _draw_page_footer()
                pdf.add_page()
                _draw_letterhead(include_meta=True)
                pdf.set_font("kr", "B", 11)
                pdf.set_x(left)
                pdf.cell(usable, 7, "단가 조정 내용 (계속)", align="C", new_x="LMARGIN", new_y="NEXT")
                pdf.ln(1.0)
                pdf.set_font("kr", "B", 9)
                pdf.set_fill_color(15, 118, 110)
                pdf.set_text_color(255, 255, 255)
                pdf.set_x(left)
                for i, h in enumerate(headers):
                    pdf.cell(col_w[i], row_h, h, border=1, fill=True, align="C")
                pdf.ln(row_h)
                pdf.set_text_color(15, 23, 42)
                pdf.set_font("kr", "", 9)

            vals = [row[h] for h in headers]
            aligns = ["C", "C", "C", "C", "L"]
            pdf.set_x(left)
            for i, v in enumerate(vals):
                size = 9
                pdf.set_font("kr", "", size)
                while v and size > 6 and pdf.get_string_width(v) > col_w[i] - 2:
                    size -= 0.5
                    pdf.set_font("kr", "", size)
                while v and pdf.get_string_width(v) > col_w[i] - 2:
                    v = v[:-1]
                pdf.cell(col_w[i], row_h, v, border=1, align=aligns[i])
            pdf.set_font("kr", "", 9)
            pdf.ln(row_h)

        pdf.ln(2)
        pdf.set_font("kr", "", 10)
        pdf.set_x(left)
        pdf.cell(
            usable,
            6,
            "(단위: 원, VAT 별도)",
            align="R",
            new_x="LMARGIN",
            new_y="NEXT",
        )
        return float(pdf.get_y())

    def _price_block_height() -> float:
        """단가표 블록 예상 높이(mm)."""
        n = max(len(clean), 1)
        return 7.0 + 1.5 + 7.0 + 7.0 * n + 2.0 + 6.0 + 2.0

    # ── 1장: 헤더 + 본문. 빈 줄은 붙이고, 넘치면 기존처럼 2페이지 ──
    _draw_letterhead(include_meta=True)
    pdf.set_font("kr", "", 10)
    pdf.set_text_color(15, 23, 42)
    flowed = _pi_flow_letter_body(
        "\n".join(str(paras.get(coord) or "") for coord in _BODY_CELL_ORDER)
    )
    paragraphs = [p for p in flowed.splitlines() if p.strip()]
    wrapped = [
        [ln for ln in _pdf_wrap_lines(pdf, para, usable) if ln.strip()]
        for para in paragraphs
    ]
    wrapped = [lines for lines in wrapped if lines]
    n_lines = sum(len(lines) for lines in wrapped)

    def _numbered_block(text: str) -> bool:
        return bool(re.match(r"^\d+\.", str(text or "").strip()))

    n_section_gaps = sum(
        1
        for i in range(1, len(wrapped))
        if _numbered_block(wrapped[i][0])
    )
    n_tight_gaps = max(len(wrapped) - 1 - n_section_gaps, 0)
    table_h = _price_block_height() if clean else 0.0
    room = max(0.0, content_max - pdf.get_y() - 2.0)
    line_h, para_gap, table_gap, fits_one = _pi_letter_block_spacing(
        n_lines=n_lines,
        n_section_gaps=n_section_gaps,
        n_tight_gaps=n_tight_gaps,
        table_h=table_h,
        room=room,
        has_table=bool(clean),
    )

    def _continue_page() -> None:
        _draw_page_footer()
        pdf.add_page()
        _draw_letterhead(include_meta=True)
        pdf.set_font("kr", "", 10)
        pdf.set_text_color(15, 23, 42)

    def _draw_fit_line(text: str) -> None:
        if not fits_one and pdf.get_y() + line_h > content_max:
            _continue_page()
        pdf.set_x(left)
        pdf.cell(usable, line_h, text, new_x="LMARGIN", new_y="NEXT")

    for pi, lines in enumerate(wrapped):
        for ln in lines:
            _draw_fit_line(ln)
        if pi < len(wrapped) - 1:
            gap = para_gap if _numbered_block(wrapped[pi + 1][0]) else _PI_TIGHT_GAP
            if fits_one or pdf.get_y() + gap <= content_max:
                pdf.ln(gap)

    attach_to_back = False
    if clean:
        pdf.ln(table_gap if fits_one else 3.0)
        need = _price_block_height()
        # 본문이 이미 2페이지로 넘어갔으면 그 장에 표를 두고, 1장에 안 들어가면 후면첨부
        if pdf.page_no() == 1 and pdf.get_y() + need > content_max:
            if pdf.get_y() + 16 > content_max:
                _continue_page()
                _draw_price_table()
            else:
                attach_to_back = True
            if attach_to_back:
                pdf.set_font("kr", "B", 12)
                pdf.set_x(left)
                pdf.cell(usable, 8, "※ 단가 조정 내용 : 후면첨부", align="C", new_x="LMARGIN", new_y="NEXT")
                pdf.ln(1)
                pdf.set_font("kr", "", 10)
                pdf.set_x(left)
                pdf.cell(
                    usable,
                    6,
                    f"                           • 시행 일자 : {_format_korean_effective(effective)}",
                    new_x="LMARGIN",
                    new_y="NEXT",
                )
        else:
            _draw_price_table()

    _draw_page_footer()

    # ── 2장(+): 동일 양식 + 단가표 ──
    if attach_to_back and clean:
        pdf.add_page()
        _draw_letterhead(include_meta=True)
        pdf.set_font("kr", "", 10)
        pdf.set_x(left)
        pdf.cell(usable, 6, "【후면첨부】 단가 조정 내용", align="C", new_x="LMARGIN", new_y="NEXT")
        pdf.ln(2)
        _draw_price_table()
        _draw_page_footer()

    bio = io.BytesIO()
    pdf.output(bio)
    return bio.getvalue()


def _build_letter_pdf_bytes(**kwargs: Any) -> bytes:
    """session kwargs → 업체 전송용 PDF."""
    return build_letter_pdf(**kwargs)


def _show_pdf_preview(pdf_bytes: bytes, *, height: int = 640, key: str = "pi_pdf_view") -> None:
    """st.pdf 우선, 실패 시 HTML 양식 + 다운로드로 폴백."""
    if not pdf_bytes:
        st.warning("PDF가 비어 있습니다.")
        return
    try:
        st.pdf(pdf_bytes, height=height, key=key)
        return
    except Exception as e:
        st.caption(f"PDF 뷰어 표시 실패 → 아래 양식·다운로드로 확인 ({e})")


@st.dialog("단가인상공문 미리보기 (업체 전송 양식)", width="large")
def _pi_letter_preview_dialog() -> None:
    """업무일지처럼 큰 팝업으로 업체 전송용 PDF를 보여 줌."""
    pdf_bytes = st.session_state.get("pi_pdf_bytes")
    pdf_name = st.session_state.get("pi_pdf_name") or "단가인상공문.pdf"
    xlsx = st.session_state.get("pi_dl_bytes")
    xlsx_name = st.session_state.get("pi_dl_name") or "단가인상공문.xlsx"
    meta = st.session_state.get("pi_preview_meta") or {}

    pdf_error = str(st.session_state.get("pi_pdf_error") or "")
    if pdf_bytes:
        _show_pdf_preview(pdf_bytes, height=720, key="pi_dialog_pdf")
    else:
        if pdf_error:
            st.error(pdf_error)
        else:
            st.error("PDF를 만들 수 없습니다. 품목·공문 입력을 확인하세요.")

    # PDF 뷰어가 막히는 환경 대비 — 동일 내용 HTML 양식
    if meta:
        with st.expander("화면 양식(보조)", expanded=not bool(pdf_bytes)):
            _render_letter_form_preview(
                client=str(meta.get("client") or ""),
                title=str(meta.get("title") or ""),
                doc_no=str(meta.get("doc_no") or ""),
                send_date=meta.get("send_date") or date.today(),
                effective_s=str(meta.get("effective") or ""),
                letter_body=str(meta.get("letter_body") or ""),
                items=list(meta.get("items") or []),
            )

    d1, d2 = st.columns(2)
    with d1:
        if pdf_bytes:
            st.download_button(
                "📥 공문 PDF 다운로드",
                data=pdf_bytes,
                file_name=pdf_name,
                mime="application/pdf",
                use_container_width=True,
                key="pi_dialog_dl_pdf",
            )
    with d2:
        if xlsx:
            st.download_button(
                "📥 엑셀(참고) 다운로드",
                data=xlsx,
                file_name=xlsx_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="pi_dialog_dl_xlsx",
            )


def _prepare_letter_preview(
    *,
    letter_kwargs: dict,
    letter_body: str,
    pdf_name: str,
    xlsx_name: str,
) -> None:
    """PDF·엑셀 생성 후 인라인 미리보기용 session 상태만 채움 (팝업 없음)."""
    st.session_state.pop("pi_pdf_error", None)
    try:
        pdf_bytes = _build_letter_pdf_bytes(**letter_kwargs)
        st.session_state["pi_pdf_bytes"] = pdf_bytes
        st.session_state["pi_pdf_name"] = pdf_name
    except Exception as e:
        st.session_state.pop("pi_pdf_bytes", None)
        st.session_state["pi_pdf_error"] = (
            "PDF 생성 라이브러리(fpdf2)가 현재 서버에 없어 PDF를 만들지 못했습니다. "
            "requirements 반영 후 재배포하거나, 로컬에서 `pip install -r requirements.txt`를 실행하세요. "
            f"(원인: {e})"
        )
    try:
        xlsx = _build_letter_bytes(**letter_kwargs)
        st.session_state["pi_dl_bytes"] = xlsx
        st.session_state["pi_dl_name"] = xlsx_name
    except Exception:
        st.session_state.pop("pi_dl_bytes", None)
    st.session_state["pi_show_dl"] = True
    st.session_state["pi_left_mode"] = "pdf"
    st.session_state["pi_mail_letter_token"] = _mail_letter_sync_token(
        letter_kwargs, attach_letter=True
    )
    st.session_state["pi_preview_meta"] = {
        "client": letter_kwargs.get("client") or "",
        "title": letter_kwargs.get("title") or "",
        "doc_no": letter_kwargs.get("doc_no") or "",
        "send_date": letter_kwargs.get("send_date") or date.today(),
        "effective": letter_kwargs.get("effective") or "",
        "letter_body": letter_body,
        "items": list(letter_kwargs.get("items") or []),
    }
    st.session_state.pop("pi_preview_force", None)


def _open_letter_preview_dialog(
    *,
    letter_kwargs: dict,
    letter_body: str,
    pdf_name: str,
    xlsx_name: str,
) -> None:
    """PDF·엑셀 생성 후 dialog 팝업 오픈 (크게 보기용)."""
    _prepare_letter_preview(
        letter_kwargs=letter_kwargs,
        letter_body=letter_body,
        pdf_name=pdf_name,
        xlsx_name=xlsx_name,
    )
    _pi_letter_preview_dialog()


def _pi_kept_extra_files() -> list[tuple[str, bytes]]:
    """수정으로 다시 연 임시저장에 남아 있는 추가 첨부."""
    kept = st.session_state.get("pi_hold_extra_kept")
    if not isinstance(kept, list):
        return []
    out: list[tuple[str, bytes]] = []
    for one in kept:
        if not isinstance(one, dict):
            continue
        name = _safe_hold_attach_name(str(one.get("name") or ""))
        data = one.get("data")
        if isinstance(data, (bytes, bytearray)) and data:
            out.append((name, bytes(data)))
    return out


def _pi_compose_extra_attachments() -> list[tuple[str, bytes]]:
    """지금 작성 화면의 추가 첨부. 다시 연 파일과 새로 고른 파일을 합친다."""
    kept = _pi_kept_extra_files()
    uploaded = _uploaded_mail_attachments(st.session_state.get("pi_mail_extra_files"))
    seen = {name for name, _ in uploaded}
    merged = [(name, data) for name, data in kept if name not in seen]
    merged.extend(uploaded)
    return merged


def _render_mail_attachments(*, pdf_name: str, pdf_bytes: Any) -> list[tuple[str, bytes]]:
    """공문 PDF + 사용자가 고른 추가 첨부. 발송용 (이름, bytes) 목록을 반환."""
    if pdf_bytes:
        st.caption(f"첨부 PDF: `{pdf_name}` · 준비됨 ({len(pdf_bytes):,} bytes)")
    kept = list(st.session_state.get("pi_hold_extra_kept") or [])
    if kept:
        st.caption("임시저장에 남아 있는 첨부")
        drop_at = None
        for idx, one in enumerate(kept):
            if not isinstance(one, dict):
                continue
            name = str(one.get("name") or "attachment.bin")
            data = one.get("data") or b""
            c1, c2 = st.columns([4, 1])
            with c1:
                st.caption(f"`{name}` · {len(data):,} bytes")
            with c2:
                if st.button("빼기", key=f"pi_hold_extra_drop_{idx}", use_container_width=True):
                    drop_at = idx
        if drop_at is not None and 0 <= drop_at < len(kept):
            kept.pop(drop_at)
            st.session_state["pi_hold_extra_kept"] = kept
    uploaded = st.file_uploader(
        "추가 첨부파일",
        accept_multiple_files=True,
        key="pi_mail_extra_files",
    )
    extra = _pi_compose_extra_attachments()
    if extra:
        extra_size = sum(len(b) for _, b in extra)
        names = ", ".join(f"`{n}`" for n, _ in extra)
        st.caption(f"추가 첨부 {len(extra)}개 · {extra_size:,} bytes — {names}")
        if extra_size + (len(pdf_bytes) if pdf_bytes else 0) > 15 * 1024 * 1024:
            st.warning("첨부 합계가 15MB를 넘습니다. 다음메일에서 발송이 거절될 수 있습니다.")
    return extra


@st.dialog("메일 작성 · 최종 발송", width="large")
def _pi_mail_compose_dialog() -> None:
    """메일본문 확인·수정 후 최종 발송. 바로 보내지 않음."""
    draft, to_addr = _sync_mail_draft_to_addr(st.session_state.get("pi_mail_draft") or {})
    pdf_name = str(draft.get("pdf_name") or "공문.pdf")
    pdf_bytes = st.session_state.get("pi_pdf_bytes")
    client = str(draft.get("client") or "")
    staff = str(draft.get("staff") or "")
    items_n = int(draft.get("items") or 0)

    attach_letter = bool(st.session_state.get("pi_mail_attach_letter", True))
    cc_addr = join_recipient_emails(
        [str(st.session_state.get("pi_single_cc") or draft.get("cc") or "")]
    )
    _render_compose_addr_lines(to_addr=to_addr, cc_addr=cc_addr)
    if "pi_mail_compose_subject" not in st.session_state:
        st.session_state["pi_mail_compose_subject"] = str(draft.get("subject") or "")
    kept = _pi_compose_body_keep(
        str(st.session_state.get("pi_mail_compose_body") or ""),
        str(draft.get("body") or ""),
    )
    if "pi_mail_compose_body" not in st.session_state or (
        not str(st.session_state.get("pi_mail_compose_body") or "").strip() and kept.strip()
    ):
        st.session_state["pi_mail_compose_body"] = kept
    st.text_input(
        "메일 제목",
        key="pi_mail_compose_subject",
        on_change=_remember_mail_compose_text,
    )
    st.text_area(
        "메일 본문",
        height=260,
        key="pi_mail_compose_body",
        on_change=_remember_mail_compose_text,
    )
    _remember_mail_compose_text()
    _render_mail_signature_preview()
    extra_files = _render_mail_attachments(pdf_name=pdf_name, pdf_bytes=pdf_bytes)

    c1, c2 = st.columns(2)
    with c1:
        if st.button("닫기", use_container_width=True, key="pi_mail_compose_close"):
            st.session_state.pop("pi_mail_draft", None)
            st.session_state.pop("pi_mail_extra_files", None)
            _pi_rerun(full=True)
    with c2:
        do_final = st.button(
            "최종 발송",
            type="primary",
            use_container_width=True,
            key="pi_mail_compose_send",
            disabled=not bool(to_addr),
        )
    if do_final:
        subject = str(st.session_state.get("pi_mail_compose_subject") or "").strip()
        body = _with_mail_signature(str(st.session_state.get("pi_mail_compose_body") or ""))
        if not subject:
            st.error("메일 제목을 입력하세요.")
            return
        try:
            with st.spinner("메일 발송 중…"):
                ok, msg = send_mail_smtp(
                    to_addr=to_addr,
                    subject=subject,
                    body=body,
                    attachment_bytes=pdf_bytes,
                    attachment_name=pdf_name,
                    extra_attachments=extra_files,
                    cc=cc_for_plain_mail(
                        str(st.session_state.get("pi_single_cc") or draft.get("cc") or ""),
                        attach_letter=attach_letter,
                    ),
                )
            pack = st.session_state.get("_pi_left_pack") or {}
            letter_kw = dict(pack.get("letter_kwargs") or draft.get("letter_kwargs") or {})
            append_sent_log(
                client=client,
                email=to_addr,
                subject=subject,
                ok=ok,
                mode="single",
                staff=staff,
                items=items_n,
                msg=msg,
                body=body,
                attach_letter=attach_letter,
                letter_kwargs=letter_kw if attach_letter else {},
            )
            _finish_pi_mail_send(
                ok=ok,
                msg=msg or ("발송 완료" if ok else "발송 실패"),
                to_addr=to_addr,
            )
        except Exception as e:
            em = str(e)
            if "fpdf2" in em.lower():
                _set_pi_send_flash(
                    ok=False,
                    msg="발송 실패: PDF 생성 라이브러리(fpdf2)가 없습니다.",
                    to_addr=to_addr,
                )
            else:
                _set_pi_send_flash(ok=False, msg=f"발송 실패: {e}", to_addr=to_addr)
    _render_pi_send_flash()


def _open_mail_compose_dialog(
    *,
    client: str,
    email: str,
    title: str,
    body: str,
    pdf_name: str,
    letter_kwargs: dict,
    staff: str = "",
    items_n: int = 0,
    attach_letter: bool = True,
    cc: str = "",
    keep_compose: bool = False,
) -> None:
    """메일 작성 상태로 전환 (인라인 작성 · 즉시 발송 안 함).

    PDF는 여기서 만들지 않는다. 엑셀 미리보기 분이 있으면 재사용하고,
    없으면 최종 발송 때 만든다(미리보기·요약에서 메일보내기 로딩 방지).
    """
    keep = bool(keep_compose)
    st.session_state["pi_mail_attach_letter"] = bool(attach_letter)
    if attach_letter:
        token = _mail_letter_sync_token(letter_kwargs, attach_letter=True)
        stored = st.session_state.get("pi_mail_letter_token")
        if stored is not None and stored != token:
            st.session_state.pop("pi_pdf_bytes", None)
            st.session_state.pop("pi_pdf_error", None)
        st.session_state["pi_mail_letter_token"] = token
        if st.session_state.get("pi_pdf_bytes"):
            st.session_state["pi_pdf_name"] = pdf_name
            st.session_state.pop("pi_pdf_error", None)
    else:
        st.session_state.pop("pi_pdf_bytes", None)
        st.session_state.pop("pi_pdf_error", None)
        st.session_state["pi_pdf_name"] = ""
    prev_draft = dict(st.session_state.get("pi_mail_draft") or {})
    saved_live = load_compose_live()
    live_subj = st.session_state.get("pi_mail_compose_subject")
    live_body = st.session_state.get("pi_mail_compose_body")
    saved_subj = str(saved_live.get("subject") or prev_draft.get("subject") or "")
    saved_body = _strip_mail_signature(str(saved_live.get("body") or prev_draft.get("body") or ""))
    editing_hold = str(st.session_state.get("pi_hold_editing_id") or "").strip()
    if editing_hold:
        keep = True
    if not keep and (saved_subj.strip() or saved_body.strip() or st.session_state.get("pi_mail_text_edited")):
        keep = True
    if keep and (live_subj is None or not str(live_subj).strip()):
        live_subj = saved_subj
    if keep and (live_body is None or not str(live_body).strip()):
        live_body = saved_body
    title, body = keep_existing_mail_compose(
        title=title,
        body=body,
        existing_subject=None if live_subj is None else str(live_subj),
        existing_body=None if live_body is None else str(live_body),
        keep=keep,
    )
    to_addr, cc_addr = compose_addrs_from_fields(email, cc)
    hold_id = editing_hold if keep else ""
    if not keep:
        st.session_state.pop("pi_hold_editing_id", None)
    draft_now = {
        "to": to_addr,
        "cc": cc_addr,
        "subject": title,
        "body": body,
        "pdf_name": pdf_name if attach_letter else "",
        "client": client,
        "staff": staff,
        "items": items_n,
        "plain": not attach_letter,
        "letter_kwargs": _pi_json_ready(dict(letter_kwargs or {})) if attach_letter else {},
    }
    if hold_id:
        draft_now["hold_id"] = hold_id
    st.session_state["pi_mail_draft"] = draft_now
    # 미리보기에서 돌아오면 위젯 키가 빈 문자열로 남아 본문이 안 보이는 경우가 있다.
    st.session_state["pi_mail_compose_subject"] = str(title or "")
    st.session_state["pi_mail_compose_body"] = _strip_mail_signature(body)
    if not keep:
        st.session_state.pop("pi_mail_extra_files", None)
        st.session_state.pop("pi_hold_extra_kept", None)
    st.session_state.pop("pi_mail_compose_cc", None)
    st.session_state["pi_left_mode"] = "mail"
    save_compose_live(st.session_state.get("pi_mail_draft"))


def compose_addrs_from_fields(live_to: str, live_cc: str) -> tuple[str, str]:
    """수신·참조칸 값이 메일 작성 수신·참조의 정본."""
    return join_recipient_emails([live_to]), join_recipient_emails([live_cc])


def _pi_apply_fields_to_compose() -> tuple[str, str]:
    """수신·참조칸을 메일 작성에 넣는다. 칸이 비어도 초안에 남은 주소는 지우지 않는다."""
    to_live, cc_live = compose_addrs_from_fields(
        str(st.session_state.get("pi_single_email") or ""),
        str(st.session_state.get("pi_single_cc") or ""),
    )
    draft = dict(st.session_state.get("pi_mail_draft") or {})
    to_addr = to_live or join_recipient_emails([str(draft.get("to") or "")])
    cc_addr = cc_live or join_recipient_emails([str(draft.get("cc") or "")])
    if to_live:
        draft["to"] = to_live
    elif to_addr and not str(st.session_state.get("pi_single_email") or "").strip():
        st.session_state["pi_single_email"] = to_addr
        draft["to"] = to_addr
    if cc_live:
        draft["cc"] = cc_live
    elif cc_addr and not str(st.session_state.get("pi_single_cc") or "").strip():
        st.session_state["pi_single_cc"] = cc_addr
        draft["cc"] = cc_addr
    st.session_state["pi_mail_draft"] = draft
    return to_addr, cc_addr


def _sync_mail_draft_to_addr(draft: dict) -> tuple[dict, str]:
    """수신·참조칸을 메일 작성 수신·참조에 바로 맞춘다."""
    to_addr, _cc = _pi_apply_fields_to_compose()
    return dict(st.session_state.get("pi_mail_draft") or draft or {}), to_addr


def _render_compose_addr_lines(*, to_addr: str, cc_addr: str) -> None:
    """수신·참조 각 한 줄. 메일은 링크로 바꾸지 않는다."""
    st.markdown("**수신**")
    st.text(to_addr or "—")
    st.markdown("**참조**")
    st.text(cc_addr or "—")


def _set_pi_send_flash(*, ok: bool, msg: str, to_addr: str = "") -> None:
    """발송 결과를 본화면에 남긴다. 전체 앱 재로딩 없이 보여 준다."""
    text = str(msg or ("발송 완료" if ok else "발송 실패")).strip()
    st.session_state["pi_send_flash"] = {
        "ok": bool(ok),
        "msg": text,
        "to": str(to_addr or "").strip(),
    }


def _render_pi_send_flash() -> None:
    """본화면 발송 결과. 다음 작성/미리보기 전까지 유지."""
    flash = st.session_state.get("pi_send_flash")
    if not isinstance(flash, dict):
        return
    text = str(flash.get("msg") or "").strip()
    if not text:
        return
    to_addr = str(flash.get("to") or "").strip()
    if to_addr and to_addr not in text:
        text = f"{text} · 수신 {to_addr}"
    if flash.get("ok"):
        st.success(text)
    else:
        st.error(text)


def _clear_pi_mail_compose_state() -> None:
    st.session_state.pop("pi_mail_draft", None)
    st.session_state.pop("pi_mail_extra_files", None)
    st.session_state.pop("pi_hold_extra_kept", None)
    st.session_state.pop("pi_mail_compose_cc", None)
    st.session_state.pop("pi_mail_compose_subject", None)
    st.session_state.pop("pi_mail_compose_body", None)
    st.session_state.pop("pi_mail_text_edited", None)
    st.session_state.pop("pi_hold_editing_id", None)
    st.session_state.pop("_pi_compose_live_restored", None)
    clear_compose_live()


def _finish_pi_mail_send(*, ok: bool, msg: str, to_addr: str) -> None:
    """발송 결과만 남긴다. 요약으로 바꾸지 않는다."""
    _set_pi_send_flash(ok=ok, msg=msg, to_addr=to_addr)
    st.session_state.pop("pi_hold_editing_id", None)
    draft_now = dict(st.session_state.get("pi_mail_draft") or {})
    draft_now.pop("hold_id", None)
    if draft_now:
        st.session_state["pi_mail_draft"] = draft_now
    st.session_state["pi_left_mode"] = "mail"
    st.session_state["pi_keep_mail_after_send"] = True
    st.session_state["pi_block_left_nav"] = True
    st.session_state["pi_send_lock"] = True
    # 왼쪽 메일 fragment만 돌면 발송 이력 탭이 옛 로그를 유지한다.
    # 앱 전체는 다시 열지 않고 메일 탭만 갱신한다.
    _pi_rerun_mail_fragment()


def _pi_stay_on_mail_after_send() -> bool:
    return bool(st.session_state.get("pi_keep_mail_after_send"))


def _pi_clear_mail_stay_flags() -> None:
    st.session_state.pop("pi_keep_mail_after_send", None)
    st.session_state.pop("pi_block_left_nav", None)
    st.session_state.pop("pi_send_lock", None)


def _pi_consume_left_nav_block() -> bool:
    """발송 직후 한 번은 요약/미리보기·재발송을 무시한다."""
    locked = bool(st.session_state.pop("pi_send_lock", None))
    blocked = bool(st.session_state.pop("pi_block_left_nav", None))
    return locked or blocked


def _paint_live_compose_addrs() -> None:
    """작성 초안의 수신·참조 값만 맞춘다."""
    _pi_apply_fields_to_compose()


def _pi_keep_compose_on_tab_leave() -> None:
    """다른 탭을 누르기 전에 제목·본문 칸을 확정한다."""
    st.html(
        """<script>
        (function(){
          var d;
          try { d = window.parent.document; } catch (e) { return; }
          if (!d || d.__piComposeKeep2) return;
          d.__piComposeKeep2 = true;
          function mailField(t){
            if (!t) return false;
            var label = t.getAttribute('aria-label') || '';
            return label === '메일 제목' || label === '메일 본문';
          }
          d.addEventListener('pointerdown', function(ev){
            var el = ev.target;
            if (!el || !el.closest) return;
            if (!el.closest('[role="tab"]') && !el.closest('button')) return;
            var active = d.activeElement;
            if (mailField(active) && typeof active.blur === 'function') active.blur();
          }, true);
        })();
        </script>""",
        unsafe_allow_javascript=True,
    )


def _render_pi_left_mail_compose(*, smtp_cfg: dict) -> None:
    """왼쪽 패널: 메일 제목·본문 작성 + 최종 발송."""
    draft, to_addr = _sync_mail_draft_to_addr(st.session_state.get("pi_mail_draft") or {})
    attach_letter = _pi_attach_letter_pdf()
    st.session_state["pi_mail_attach_letter"] = attach_letter
    pdf_name = str(st.session_state.get("pi_pdf_name") or draft.get("pdf_name") or "공문.pdf")
    pdf_bytes = st.session_state.get("pi_pdf_bytes") if attach_letter else None
    client = str(draft.get("client") or "")
    staff = str(draft.get("staff") or "")
    items_n = int(draft.get("items") or 0)

    st.markdown("##### 메일 작성")
    st.session_state.pop("_pi_compose_addr_ph", None)
    to_addr, cc_addr = _pi_apply_fields_to_compose()
    _render_compose_addr_lines(to_addr=to_addr, cc_addr=cc_addr)
    _pi_seed_compose_widgets_from_draft(draft)
    if "pi_mail_compose_subject" not in st.session_state:
        st.session_state["pi_mail_compose_subject"] = str(draft.get("subject") or "")
    kept = _pi_compose_body_keep(
        str(st.session_state.get("pi_mail_compose_body") or ""),
        str(draft.get("body") or ""),
    )
    if "pi_mail_compose_body" not in st.session_state or (
        not str(st.session_state.get("pi_mail_compose_body") or "").strip() and kept.strip()
    ):
        st.session_state["pi_mail_compose_body"] = kept
    st.text_input(
        "메일 제목",
        key="pi_mail_compose_subject",
        on_change=_remember_mail_compose_text,
    )
    st.text_area(
        "메일 본문",
        height=260,
        key="pi_mail_compose_body",
        on_change=_remember_mail_compose_text,
    )
    _remember_mail_compose_text()
    _pi_keep_compose_on_tab_leave()
    _render_mail_signature_preview()
    extra_files = _render_mail_attachments(pdf_name=pdf_name, pdf_bytes=pdf_bytes)

    editing_hold = str(st.session_state.get("pi_hold_editing_id") or "").strip()
    if editing_hold:
        st.caption("임시저장 메일을 고치는 중입니다. 다시 임시저장하면 같은 메일에 덮어씁니다.")
    c1, c2, c3 = st.columns(3)
    with c1:
        do_cancel = st.button("작성 취소", use_container_width=True, key="pi_mail_inline_cancel")
    with c2:
        do_hold = st.button(
            "다시 임시저장" if editing_hold else "임시저장",
            use_container_width=True,
            key="pi_mail_inline_hold",
            on_click=_pi_commit_hold_from_screen,
        )
    with c3:
        can_send = bool(to_addr and smtp_cfg.get("ready"))
        do_final = st.button(
            "최종 발송",
            type="primary",
            use_container_width=True,
            key="pi_mail_inline_send",
            disabled=not can_send,
        )
    transfer_err = st.session_state.pop("pi_bulk_transfer_error", None)
    if transfer_err:
        st.error(str(transfer_err))
    if st.button(
        "일괄 발송으로 넘기기",
        use_container_width=True,
        key="pi_mail_to_bulk",
        help="지금 쓴 제목·본문·추가 첨부를 일괄 발송의 공통 메일로 옮깁니다.",
    ):
        _remember_mail_compose_text()
        pack = dict(st.session_state.get("_pi_left_pack") or {})
        payload = bulk_custom_mail_payload(
            subject=str(st.session_state.get("pi_mail_compose_subject") or ""),
            body=str(st.session_state.get("pi_mail_compose_body") or ""),
            cc=str(st.session_state.get("pi_single_cc") or draft.get("cc") or ""),
            attach_letter=bool(attach_letter),
            letter_title=str(pack.get("title") or ""),
            letter_body=str(pack.get("letter_body") or ""),
            effective=str(pack.get("effective_s") or ""),
            source_client=str(pack.get("client") or client or ""),
            extra_files=extra_files,
        )
        if not str(payload.get("subject") or "").strip():
            st.session_state["pi_bulk_transfer_error"] = "넘길 메일 제목을 입력하세요."
            st.error("넘길 메일 제목을 입력하세요.")
        else:
            st.session_state["pi_bulk_custom_mail"] = payload
            for stale in (
                "pi_bulk_custom_subject",
                "pi_bulk_custom_body",
                "pi_bulk_custom_attach",
            ):
                st.session_state.pop(stale, None)
            st.session_state["pi_bulk_open_tab"] = True
            _pi_rerun_mail_fragment()
    if st.session_state.get("_pi_nav_blocked_now"):
        do_final = False
        do_cancel = False
        do_hold = False
        st.session_state["pi_left_mode"] = "mail"
    if do_final:
        do_cancel = False
        st.session_state["pi_left_mode"] = "mail"
    if not smtp_cfg.get("ready"):
        st.warning("SMTP 미연동 — 아래에서 다음메일 계정을 저장·연결 테스트하세요.")
    if do_final:
        subject = str(st.session_state.get("pi_mail_compose_subject") or "").strip()
        body = _with_mail_signature(str(st.session_state.get("pi_mail_compose_body") or ""))
        if not subject:
            _set_pi_send_flash(ok=False, msg="메일 제목을 입력하세요.", to_addr=to_addr)
        else:
            try:
                pack = st.session_state.get("_pi_left_pack") or {}
                letter_kwargs = dict(pack.get("letter_kwargs") or {})
                send_pdf_name = str(pack.get("pdf_name") or pdf_name)
                can_send_now = True
                if attach_letter and not pdf_bytes:
                    with st.spinner("공문 PDF 준비 중…"):
                        ok_att = _ensure_compose_letter_pdf(letter_kwargs, send_pdf_name)
                    pdf_bytes = st.session_state.get("pi_pdf_bytes")
                    pdf_name = str(st.session_state.get("pi_pdf_name") or send_pdf_name)
                    if not ok_att or not pdf_bytes:
                        _set_pi_send_flash(
                            ok=False,
                            msg=f"첨부 PDF 생성 실패: {st.session_state.get('pi_pdf_error') or ''}",
                            to_addr=to_addr,
                        )
                        can_send_now = False
                if can_send_now:
                    with st.spinner("메일 발송 중…"):
                        ok, msg = send_mail_smtp(
                            to_addr=to_addr,
                            subject=subject,
                            body=body,
                            attachment_bytes=pdf_bytes,
                            attachment_name=pdf_name,
                            extra_attachments=extra_files,
                            cc=cc_for_plain_mail(
                                str(draft.get("cc") or ""),
                                attach_letter=attach_letter,
                            ),
                        )
                    append_sent_log(
                        client=client,
                        email=to_addr,
                        subject=subject,
                        ok=ok,
                        mode="single",
                        staff=staff,
                        items=items_n,
                        msg=msg,
                        body=body,
                        attach_letter=attach_letter,
                        letter_kwargs=letter_kwargs if attach_letter else {},
                    )
                    _finish_pi_mail_send(
                        ok=ok,
                        msg=msg or ("발송 완료" if ok else "발송 실패"),
                        to_addr=to_addr,
                    )
            except Exception as e:
                _set_pi_send_flash(ok=False, msg=f"발송 오류: {e}", to_addr=to_addr)
    elif do_hold and not st.session_state.get("_pi_nav_blocked_now"):
        hold_err = st.session_state.pop("pi_hold_save_error", None)
        if hold_err:
            st.error(str(hold_err))
        elif _pi_request_hold_tab():
            return
    elif do_cancel and not st.session_state.get("_pi_nav_blocked_now"):
        edit_id = str(st.session_state.get("pi_hold_editing_id") or "").strip()
        dropped = False
        if edit_id:
            dropped = delete_hold_mail(edit_id)
            if dropped:
                st.session_state["pi_hold_rev"] = int(st.session_state.get("pi_hold_rev") or 0) + 1
                st.session_state["pi_hold_show"] = True
                st.session_state["pi_hold_drop_flash"] = "수정 중이던 임시저장 메일을 삭제했습니다."
        _pi_clear_mail_stay_flags()
        st.session_state["pi_left_mode"] = "summary"
        _clear_pi_mail_compose_state()
        _pi_rerun(full=True)
    _render_pi_send_flash()


def _render_items_table(
    *,
    editor_key: str,
    items: list[dict],
    pct_default: float,
    client: str = "",
    price_df: pd.DataFrame | None = None,
) -> list[dict]:
    st.markdown("##### 단가 조정 내용")

    mode = st.radio(
        "인상 적용 방식",
        ["퍼센테이지(%)", "인상금액(원)"],
        horizontal=True,
        key=f"{editor_key}_mode",
    )
    is_pct = _increase_mode_is_pct(mode)
    pct_key = f"{editor_key}_pct"
    amt_key = f"{editor_key}_amt"
    if pct_key not in st.session_state:
        st.session_state[pct_key] = float(pct_default)
    if amt_key not in st.session_state:
        st.session_state[amt_key] = 0.0
    pct_val = st.number_input(
        "적용 퍼센테이지(%)",
        min_value=0.0,
        max_value=100.0,
        step=0.5,
        key=pct_key,
        disabled=not is_pct,
    )
    amt_val = st.number_input(
        "인상금액(원)",
        min_value=0.0,
        max_value=1_000_000.0,
        step=100.0,
        key=amt_key,
        disabled=is_pct,
    )
    c_apply, c_reload = st.columns(2)
    with c_apply:
        if st.button("인상단가에 적용", key=f"{editor_key}_apply", use_container_width=True, type="primary"):
            # 위젯에 남아 있는 선택·수정단가를 기준으로 계산한 뒤, 표를 새로 연다.
            # 같은 실행에서 편집 결과를 원본에 다시 쓰면 클릭이 한 번 더 되돌아간다.
            base = _pi_live_editor_items(editor_key, st.session_state.get(editor_key, items))
            if is_pct:
                st.session_state[editor_key] = _apply_pct_to_items(
                    base, float(pct_val), only_selected=True
                )
                st.session_state[f"{editor_key}_apply_note"] = f"{float(pct_val):g}% 적용"
            else:
                st.session_state[editor_key] = _apply_amount_to_items(
                    base, float(amt_val), only_selected=True
                )
                st.session_state[f"{editor_key}_apply_note"] = f"{float(amt_val):,.0f}원 가산"
            _bump_editor_widget(editor_key)
            _pi_rerun()
    with c_reload:
        if st.button("매출 최종단가 다시 불러오기", key=f"{editor_key}_reload", use_container_width=True):
            if isinstance(price_df, pd.DataFrame):
                st.session_state[editor_key] = _init_items_from_prices(client, price_df, 0.0)
            else:
                st.session_state.pop(editor_key, None)
            _bump_editor_widget(editor_key)
            _pi_rerun()

    if editor_key not in st.session_state:
        st.session_state[editor_key] = _normalize_items_selection(items)
    else:
        normalized = _normalize_items_selection(st.session_state[editor_key])
        if _pi_editor_signature(normalized) != _pi_editor_signature(st.session_state[editor_key]):
            st.session_state[editor_key] = normalized
            _bump_editor_widget(editor_key)

    cur_items = st.session_state[editor_key]
    if "pi_include_old_price" not in st.session_state:
        st.session_state["pi_include_old_price"] = True
    st.caption("공문 단가표는 현재 공급가액 대비 인상액, 적용일자, 비고로 적습니다.")
    edit_df = _items_df_for_editor(cur_items)

    edited = st.data_editor(
        edit_df,
        column_config={
            "선택": st.column_config.CheckboxColumn(
                "선택",
                help="이 품목을 공문에 넣을지 고릅니다.",
                default=True,
                width="small",
            ),
            "제품명": st.column_config.TextColumn("제품명", width="medium", disabled=False),
            "기존단가": st.column_config.NumberColumn(
                "기존단가", min_value=0, format="%d", step=1, width="small", disabled=False
            ),
            "직전6개월 월평균사용량": st.column_config.NumberColumn(
                "직전6개월 월평균사용량",
                format="%.1f",
                width="medium",
                disabled=True,
            ),
            "인상단가": st.column_config.NumberColumn(
                "인상단가", min_value=0, format="%d", step=1, width="small"
            ),
            "비고": st.column_config.TextColumn("비고", width="small"),
        },
        column_order=_PI_EDITOR_COLUMNS,
        num_rows="dynamic",
        hide_index=True,
        use_container_width=True,
        key=_editor_widget_key(editor_key),
    )

    b1, b2, b3 = st.columns(3)
    with b1:
        if st.button("빈 행 모두 제거", key=f"{editor_key}_drop_empty", use_container_width=True):
            cleaned = _items_from_editor_df(edited)
            st.session_state[editor_key] = cleaned
            _bump_editor_widget(editor_key)
            _pi_rerun()
    with b2:
        if st.button("표 초기화(전체 삭제)", key=f"{editor_key}_clear", use_container_width=True):
            st.session_state[editor_key] = []
            _bump_editor_widget(editor_key)
            _pi_rerun()
    with b3:
        if st.button("표 내용 저장", key=f"{editor_key}_save", type="primary", use_container_width=True):
            saved = _normalize_items_selection(_items_from_editor_df(edited))
            st.session_state[editor_key] = saved
            _bump_editor_widget(editor_key)
            shown = _pi_sync_saved_items_into_pack(saved)
            _pi_push_price_table_to_preview(shown[0], shown[1])
            st.session_state[f"{editor_key}_apply_note"] = "품목표 저장됨"
            _pi_rerun()

    # 선택·인상단가 수정은 위젯에만 둔다. 원본에 다시 넣으면 다음 실행에서 체크가 되돌아간다.
    result = _normalize_items_selection(_items_from_editor_df(edited))
    apply_note = str(st.session_state.get(f"{editor_key}_apply_note") or "").strip()
    chosen = _selected_items(result)
    if result:
        preview = " · ".join(
            f"{it['품목명']} {float(it['기존단가']):,.0f}➠{float(it['인상적용단가']):,.0f}"
            for it in chosen[:5]
        )
        if len(chosen) > 5:
            preview += f" 외 {len(chosen) - 5}건"
        st.caption(
            (f"{apply_note} · " if apply_note else "")
            + f"전체 {len(result)}개 · 공문 반영 {len(chosen)}개"
            + (f" — {preview}" if chosen else " — (선택 없음)")
        )
    return result


def _render_letter_content_editor(client: str, items: list[dict], effective_s: str) -> dict:
    """호환용 — 새 레이아웃에서는 사용하지 않음."""
    del client, items, effective_s
    return {
        "doc_no": "",
        "send_date": date.today(),
        "letter_paras": dict(_DEFAULT_LETTER_PARAS),
        "c37_override": "",
        "c38_override": "",
    }


def _render_pi_left_summary(
    *,
    client: str,
    email: str,
    title: str,
    effective_s: str,
    items: list[dict],
    last: Optional[dict],
    letter_body: str,
) -> None:
    """왼쪽: 요약 보기 (업무일지 요약 칸에 해당)."""
    st.markdown(
        f"""
<div style="border:1px solid #E2E8F0;border-radius:12px;padding:14px 16px;background:linear-gradient(180deg,#F8FAFC,#fff);">
  <div style="font-size:13px;color:#64748B;margin-bottom:6px;">요약</div>
  <div style="font-size:16px;font-weight:700;color:#0F172A;">{client}</div>
  <div style="margin-top:8px;font-size:13px;color:#334155;line-height:1.55;">
    <div>수신 메일: <b>{email or "(미입력)"}</b></div>
    <div>제목: {title}</div>
    <div>시행일: {_format_korean_effective(effective_s)}</div>
    <div>품목: {len(items)}건</div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )
    if last:
        st.caption(f"최근 발송: {last.get('date')} · {last.get('subject') or '-'}")
    else:
        st.caption("최근 발송 이력 없음")
    if items:
        st.markdown("###### 단가 조정 표")
        st.dataframe(_items_df_for_editor(items), use_container_width=True, hide_index=True)
    with st.expander("공문 본문 미리보기", expanded=False):
        st.text(letter_body or "(본문 없음)")


def _pi_data_uri(path: str) -> str:
    """미리보기 로고. 없으면 빈 문자열."""
    import base64

    try:
        if not path or not os.path.isfile(path):
            return ""
        ext = os.path.splitext(path)[1].lower()
        mime = "image/jpeg" if ext in (".jpg", ".jpeg") else "image/png"
        with open(path, "rb") as f:
            raw = f.read()
        if not raw or len(raw) > 1_500_000:
            return ""
        return f"data:{mime};base64,{base64.b64encode(raw).decode('ascii')}"
    except Exception:
        return ""


def _pi_letter_image_uris() -> dict[str, str]:
    """공문 로고·도장 data-uri (세션 캐시). 제목 클릭마다 파일을 다시 읽지 않는다."""
    try:
        box = st.session_state.setdefault("_pi_letter_img_uri", {})
    except Exception:
        box = {}
    imgs = _extract_template_images(ensure_default_template())
    header_p = str(imgs.get("header") or "")
    footer_p = str(imgs.get("footer") or imgs.get("header") or "")
    stamp_p = str(imgs.get("stamp") or "")
    key = (header_p, footer_p, stamp_p)
    if box.get("key") == key and isinstance(box.get("header"), str):
        return {
            "header": str(box.get("header") or ""),
            "footer": str(box.get("footer") or ""),
            "stamp": str(box.get("stamp") or ""),
        }
    out = {
        "key": key,
        "header": _pi_data_uri(header_p),
        "footer": _pi_data_uri(footer_p),
        "stamp": _pi_data_uri(stamp_p),
    }
    try:
        st.session_state["_pi_letter_img_uri"] = out
    except Exception:
        pass
    return {"header": out["header"], "footer": out["footer"], "stamp": out["stamp"]}


def _pi_sync_body_into_pack(body_key: str) -> None:
    """공문 본문만 저장한다. 미리보기 화면은 다시 그리지 않는다."""
    body = str(st.session_state.get(body_key) or "")
    pack = dict(st.session_state.get("_pi_left_pack") or {})
    if not pack:
        return
    kwargs = dict(pack.get("letter_kwargs") or {})
    kwargs["letter_paras"] = _body_text_to_paras(body)
    pack["letter_body"] = body
    pack["letter_kwargs"] = kwargs
    st.session_state["_pi_left_pack"] = pack


_PI_LETTER_BIND_JS = r"""
(function(){
  var d;
  try { d = window.parent.document; } catch (e) { return; }
  if (!d) return;
  function paintLetter(text){
    var frames = d.querySelectorAll('iframe');
    for (var i = 0; i < frames.length; i++) {
      var doc = null;
      try { doc = frames[i].contentDocument; } catch (e1) { continue; }
      if (!doc) continue;
      var box = doc.getElementById('pi-letter-live');
      if (!box) continue;
      box.textContent = '';
      var lines = String(text == null ? '' : text).split('\n');
      for (var j = 0; j < lines.length; j++) {
        var row = doc.createElement('div');
        row.style.lineHeight = '1.35';
        row.style.minHeight = '1.35em';
        row.style.whiteSpace = 'pre-wrap';
        row.textContent = lines[j].length ? lines[j] : '\u00a0';
        box.appendChild(row);
      }
      try {
        var win = frames[i].contentWindow;
        if (win && typeof win.__piFillPage === 'function') win.__piFillPage();
      } catch (e2) {}
    }
  }
  d.__piLetterPaint = paintLetter;
  if (d.__piLetterOnInput) {
    d.removeEventListener('input', d.__piLetterOnInput, true);
    d.removeEventListener('keyup', d.__piLetterOnInput, true);
  }
  d.__piLetterOnInput = function(ev){
    var t = ev.target;
    if (!t || t.tagName !== 'TEXTAREA') return;
    if ((t.getAttribute('aria-label') || '') !== '공문 본문') return;
    paintLetter(t.value);
  };
  d.addEventListener('input', d.__piLetterOnInput, true);
  d.addEventListener('keyup', d.__piLetterOnInput, true);
  var areas = d.querySelectorAll('textarea');
  for (var k = 0; k < areas.length; k++) {
    if ((areas[k].getAttribute('aria-label') || '') === '공문 본문') {
      paintLetter(areas[k].value);
      break;
    }
  }
})();
"""


def _pi_release_preview_slot_height() -> None:
    """엑셀 미리보기가 남긴 칸 높이를 지운다. 메일 작성 입력칸이 아래로 밀리지 않게."""
    st.components.v1.html(
        """<script>
        (function(){
          try {
            var d = window.parent.document;
            function release(el) {
              if (!el) return;
              el.style.height = '';
              el.style.minHeight = '';
              el.removeAttribute('data-pi-a4-host');
            }
            var frames = d.querySelectorAll('iframe');
            for (var i = 0; i < frames.length; i++) {
              var frame = frames[i];
              var doc = null;
              try { doc = frame.contentDocument; } catch (e1) {}
              if (doc && doc.getElementById('pi-a4')) continue;
              var host = frame.parentElement;
              var h = host ? parseFloat(host.style.height || '0') : 0;
              if (host && (host.getAttribute('data-pi-a4-host') || h > 500)) {
                release(host);
                frame.style.height = '';
              }
            }
            var nodes = d.querySelectorAll('[data-pi-a4-host]');
            for (var j = 0; j < nodes.length; j++) {
              var el = nodes[j];
              var idoc = null;
              var ifr = el.querySelector('iframe');
              try { idoc = ifr && ifr.contentDocument; } catch (e2) {}
              if (idoc && idoc.getElementById('pi-a4')) continue;
              release(el);
            }
            var heads = d.querySelectorAll('h5');
            for (var k = 0; k < heads.length; k++) {
              if ((heads[k].textContent || '').trim() !== '메일 작성') continue;
              var box = heads[k].closest('.stElementContainer');
              var bh = box ? parseFloat(box.style.height || '0') : 0;
              if (bh > 200) release(box);
            }
          } catch (e) {}
        })();
        </script>""",
        height=0,
    )


def _pi_price_preview_html(
    items: list[dict], effective_s: str, *, include_old: bool | None = None
) -> str:
    """인쇄 미리보기 단가표. 품목이 없으면 빈 문자열."""
    del include_old
    headers = _pi_letter_price_headers()
    rows_html = ""
    for row in _pi_letter_price_rows(items, effective_s):
        rows_html += "<tr>" + "".join(
            "<td style='padding:4px 6px;border:1px solid #94A3B8;text-align:center;'>"
            f"{html_lib.escape(row[h])}</td>"
            for h in headers
        ) + "</tr>"
    if not rows_html:
        return ""
    head = "".join(
        f"<th style='padding:6px;border:1px solid #0F766E;text-align:center;'>{html_lib.escape(h)}</th>"
        for h in headers
    )
    return (
        "<div style='font-weight:700;text-align:center;font-size:15px;'>단가 조정 내용</div>"
        "<div style='text-align:right;font-size:12px;margin-top:4px;'>(단위: 원, VAT 별도)</div>"
        "<table style='width:100%;border-collapse:collapse;margin-top:4px;font-size:13px;'>"
        f"<thead><tr style='background:#0F766E;color:#fff;'>{head}</tr></thead>"
        f"<tbody>{rows_html}</tbody></table>"
    )


def _pi_sync_saved_items_into_pack(items: list[dict]) -> tuple[list[dict], str]:
    """저장한 단가표를 미리보기 데이터에 넣는다. 선택 해제된 행은 표에서 뺀다."""
    pack = dict(st.session_state.get("_pi_left_pack") or {})
    shown = _selected_items(items) if st.session_state.get("pi_include_price", True) else []
    eff = st.session_state.get("pi_single_eff")
    effective_s = eff.strftime("%Y-%m-%d") if hasattr(eff, "strftime") else str(pack.get("effective_s") or "")
    kwargs = dict(pack.get("letter_kwargs") or {})
    kwargs["items"] = shown
    if effective_s:
        kwargs["effective"] = effective_s
    pack["items_now"] = shown
    pack["effective_s"] = effective_s
    pack["letter_kwargs"] = kwargs
    st.session_state["_pi_left_pack"] = pack
    return shown, effective_s


def _pi_push_price_table_to_preview(items: list[dict], effective_s: str) -> None:
    """열려 있는 인쇄 미리보기의 단가표만 바로 바꾼다."""
    payload = json.dumps(_pi_price_preview_html(items, effective_s)).replace("<", "\\u003c")
    st.components.v1.html(
        "<script>(function(){try{"
        "var d=window.parent.document;"
        f"var html={payload};"
        "var frames=d.querySelectorAll('iframe');"
        "for(var i=0;i<frames.length;i++){"
        "var doc=null;try{doc=frames[i].contentDocument;}catch(e1){continue;}"
        "if(!doc)continue;"
        "var box=doc.getElementById('pi-letter-price');"
        "if(!box)continue;"
        "box.innerHTML=html;"
        "try{var w=frames[i].contentWindow;if(w&&typeof w.__piFillPage==='function')w.__piFillPage();}catch(e2){}"
        "}"
        "}catch(e){}})();</script>",
        height=0,
    )


def _pi_push_letter_body_to_preview() -> None:
    """공문 본문 칸의 글자·띄어쓰기를 엑셀 미리보기에 바로 넣는다."""
    st.components.v1.html(
        "<script>" + _PI_LETTER_BIND_JS + "</script>",
        height=0,
    )


def _render_pi_live_letter_page(
    *,
    client: str,
    title: str,
    doc_no: str,
    send_date: date,
    effective_s: str,
    letter_body: str,
    items: list[dict],
    compact: bool = False,
    show_print: bool = False,
) -> None:
    """엑셀 미리보기. 본문 수정은 이 페이지 안에서만 바로 그린다.

    compact=True 이면 개별발송 왼쪽 인쇄 미리보기와 비슷한 폭으로 맞춘다.
    show_print=True 이면 하단에 인쇄하기 버튼을 둔다.
    """
    body_html = "".join(
        "<div style='min-height:1.35em;line-height:1.35;'>&nbsp;</div>"
        if not line.strip()
        else f"<div style='line-height:1.35;white-space:pre-wrap;'>{html_lib.escape(line)}</div>"
        for line in str(letter_body or "").splitlines()
    )
    send_s = send_date.strftime("%Y.%m.%d") if hasattr(send_date, "strftime") else str(send_date)
    price_block = _pi_price_preview_html(items, effective_s)
    uris = _pi_letter_image_uris()
    header_src = str(uris.get("header") or "")
    footer_src = str(uris.get("footer") or "")
    stamp_src = str(uris.get("stamp") or "")
    # 개별발송 왼쪽 칸과 비슷한 로고·여백
    header_w = 180 if compact else 240
    footer_w = 150 if compact else 200
    stamp_w = 48 if compact else 64
    pad_cm = "0.7cm" if compact else "2cm"
    max_w = 420 if compact else 0
    iframe_h = (620 if compact else 780) + (56 if show_print else 0)
    font_meta = "13px" if compact else "15px"
    font_body = "12.5px" if compact else "14px"
    header_html = (
        f'<img src="{header_src}" alt="" style="display:block;width:{header_w}px;height:auto;margin:0 auto 8px;">'
        if header_src
        else ""
    )
    footer_logo = (
        f'<img src="{footer_src}" alt="" style="width:{footer_w}px;height:auto;">'
        if footer_src
        else ""
    )
    stamp_html = (
        f'<img src="{stamp_src}" alt="" style="width:{stamp_w}px;height:auto;margin-left:6px;vertical-align:middle;">'
        if stamp_src
        else ""
    )
    print_bar = (
        """
<div id="pi-print-bar" style="box-sizing:border-box;width:100%;padding:0 12px 10px;text-align:center;">
  <button type="button" id="pi-print-btn"
    style="width:100%;max-width:420px;height:40px;border:1px solid #CBD5E1;border-radius:8px;background:#fff;color:#0F172A;font-size:14px;font-weight:600;cursor:pointer;">
    인쇄하기
  </button>
</div>
"""
        if show_print
        else ""
    )
    print_js = (
        """
  var printBtn = document.getElementById('pi-print-btn');
  if (printBtn) {
    printBtn.addEventListener('click', function(){
      try { window.focus(); window.print(); } catch (ePrint) {}
    });
  }
"""
        if show_print
        else ""
    )
    page = f"""<!DOCTYPE html><html><head><meta charset="utf-8">
<style>
@media print {{
  body {{ background:#fff !important; }}
  #pi-print-bar {{ display:none !important; }}
  #pi-a4-wrap {{ padding:0 !important; }}
  #pi-a4 {{ border:none !important; box-shadow:none !important; }}
}}
</style>
</head>
<body style="margin:0;background:#F8FAFC;font-family:-apple-system,BlinkMacSystemFont,'Apple SD Gothic Neo',sans-serif;">
<div id="pi-a4-wrap" style="box-sizing:border-box;padding:{pad_cm};width:100%;">
<div id="pi-a4" style="box-sizing:border-box;width:100%;aspect-ratio:210/297;margin:0 auto;background:#fff;border:1px solid #94A3B8;display:flex;flex-direction:column;padding:12px 14px 10px;color:#111;overflow:auto;">
{header_html}
<div style="height:2px;background:#D1D5DB;"></div>
<div style="text-align:center;font-size:11px;padding:5px 0;">우 18524 경기도 화성시 팔탄면 서해로 1327-17 / 전화 031-366-0799 / FAX 031-366-5633</div>
<div style="height:2px;background:#D1D5DB;margin-bottom:10px;"></div>
<div style="font-size:{font_meta};line-height:1.65;">
<div>문서번호 : {html_lib.escape(str(doc_no or ""))}</div>
<div>발송일자 : {html_lib.escape(str(send_s or ""))}</div>
<div>수&nbsp;&nbsp;&nbsp;&nbsp;신 : {html_lib.escape(str(client or ""))}</div>
<div>제&nbsp;&nbsp;&nbsp;&nbsp;목 : {html_lib.escape(str(title or ""))}</div>
</div>
<div style="height:2px;background:#B0B0B0;margin:10px 0;"></div>
<div id="pi-letter-live" style="font-size:{font_body};">{body_html}</div>
<div id="pi-letter-price">{price_block}</div>
<div id="pi-letter-foot" style="margin-top:auto;">
<div style="display:flex;justify-content:space-between;align-items:flex-end;gap:12px;">
<div>{footer_logo}</div>
<div style="font-weight:700;font-size:15px;white-space:nowrap;">대표자 : 유 봉 래{stamp_html}</div>
</div>
<div style="height:1px;background:#B4B4B4;margin:8px 0;"></div>
<div style="text-align:center;font-weight:700;font-size:15px;letter-spacing:0.18em;">(주) 신 일 가 스</div>
</div>
</div>
</div>
{print_bar}
<script>
(function(){{
  var MAX_W = {int(max_w)};
  var PAD_CM = {0.7 if compact else 2.0};
  var EXTRA_H = {56 if show_print else 0};
  function fitA4(){{
    var sheet = document.getElementById('pi-a4');
    var wrap = document.getElementById('pi-a4-wrap');
    if (!sheet || !wrap) return;
    var pad = (96 / 2.54) * PAD_CM;
    var frame = window.frameElement;
    var hostW = (frame && frame.clientWidth) ? frame.clientWidth : document.documentElement.clientWidth;
    if (!hostW || hostW < 80) {{
      requestAnimationFrame(fitA4);
      return;
    }}
    var w = Math.max(220, (hostW - pad * 2) * 0.9);
    if (MAX_W > 0) w = Math.min(MAX_W, w);
    var h = w * (297 / 210);
    sheet.style.width = w + 'px';
    sheet.style.height = h + 'px';
    sheet.style.marginLeft = 'auto';
    sheet.style.marginRight = 'auto';
    wrap.style.padding = PAD_CM + 'cm';
    wrap.style.width = '100%';
    var px = Math.ceil(h + pad * 2 + EXTRA_H);
    if (frame) {{
      frame.style.height = px + 'px';
      frame.setAttribute('height', String(px));
      var host = frame.parentElement;
      if (host) {{
        host.style.height = px + 'px';
        host.setAttribute('data-pi-a4-host', '1');
      }}
    }}
    fillPage();
  }}
  function fillPage(){{
    var live = document.getElementById('pi-letter-live');
    var price = document.getElementById('pi-letter-price');
    var foot = document.getElementById('pi-letter-foot');
    if (!live || !foot) return;
    var rows = live.children;
    for (var i = 0; i < rows.length; i++) rows[i].style.marginTop = '0px';
    var hasPrice = !!(price && (price.textContent || '').trim());
    if (!hasPrice) {{
      if (price) price.style.marginTop = '0px';
      foot.style.marginTop = 'auto';
      return;
    }}
    price.style.marginTop = '0px';
    foot.style.marginTop = 'auto';
    var gap = foot.getBoundingClientRect().top - price.getBoundingClientRect().bottom;
    var half = gap > 8 ? gap / 2 : 16;
    price.style.marginTop = half + 'px';
    foot.style.marginTop = half + 'px';
  }}
  window.__piFillPage = fillPage;
  try {{ fitA4(); }} catch (eFit) {{}}
  window.addEventListener('resize', function(){{ try {{ fitA4(); }} catch (eFit2) {{}} }});
{print_js}
{_PI_LETTER_BIND_JS if not compact else ""}
}})();
</script>
</body></html>"""
    st.components.v1.html(page, height=iframe_h, scrolling=False)


def _render_letter_form_preview(
    *,
    client: str,
    title: str,
    doc_no: str,
    send_date: date,
    effective_s: str,
    letter_body: str,
    items: list[dict],
) -> None:
    """엑셀 양식 적용 결과를 왼쪽 칸에 바로 보여 줌."""
    flowed_body = _pi_flow_letter_body(letter_body)
    body_html = "".join(
        f"<p style='margin:0 0 0.7em 0;text-align:left;line-height:1.45;'>{html_lib.escape(line)}</p>"
        for line in flowed_body.splitlines()
        if line.strip()
    )
    send_s = send_date.strftime("%Y.%m.%d") if hasattr(send_date, "strftime") else str(send_date)
    price_block = _pi_price_preview_html(items, effective_s)
    st.markdown(
        f"""
<div style="border:1px solid #CBD5E1;border-radius:10px;padding:14px 16px;background:#fff;max-height:640px;overflow:auto;">
  <div style="text-align:center;font-weight:800;font-size:16px;color:#0F766E;margin-bottom:8px;">공문 미리보기</div>
  <div style="height:2px;background:#D1D5DB;margin:6px 0;"></div>
  <div style="text-align:center;font-size:11px;color:#475569;padding:4px 0;">
    우 18524 경기도 화성시 팔탄면 서해로 1327-17 &nbsp;/&nbsp; 전화 031-366-0799 &nbsp;/&nbsp; FAX 031-366-5633
  </div>
  <div style="height:2px;background:#D1D5DB;margin:6px 0 10px;"></div>
  <div style="font-size:14px;line-height:1.7;color:#0F172A;">
    <div>문서번호 : {doc_no}</div>
    <div>발송일자 : {send_s}</div>
    <div>수&nbsp;&nbsp;&nbsp;&nbsp;신 : {client}</div>
    <div>제&nbsp;&nbsp;&nbsp;&nbsp;목 : {title}</div>
  </div>
  <div style="height:2px;background:#C4C4C4;margin:12px 0;"></div>
  <div style="font-size:13px;line-height:1.55;color:#1E293B;white-space:normal;">{body_html}</div>
  {price_block}
</div>
""",
        unsafe_allow_html=True,
    )


def _collect_letter_kwargs(
    *,
    client: str,
    email: str,
    body_key: str,
    items_key: str,
) -> tuple[dict, str, list[dict], str]:
    """오른쪽 입력(session_state) 기준으로 공문 생성 인자 수집."""
    title = str(st.session_state.get("pi_single_title") or _default_letter_title())
    effective = st.session_state.get("pi_single_eff") or date.today().replace(day=1)
    effective_s = (
        effective.strftime("%Y-%m-%d") if hasattr(effective, "strftime") else str(effective)
    )
    contact = str(st.session_state.get("pi_single_contact") or "031-366-0799")
    doc_no = str(st.session_state.get("pi_letter_doc_no") or _default_doc_no(client))
    send_date = st.session_state.get("pi_letter_send_date") or date.today()
    if not isinstance(send_date, date):
        send_date = date.today()
    letter_body = str(st.session_state.get(body_key) or _default_letter_body_text())
    items_all = _pi_live_editor_items(
        items_key, list(st.session_state.get(items_key) or [])
    )
    items = _selected_items(items_all)
    letter_paras = _body_text_to_paras(letter_body)
    mail_body = _default_mail_body(client, effective_s, items)
    kwargs = dict(
        client=client,
        email=email,
        title=title,
        body=mail_body,
        effective=effective_s,
        contact=contact,
        items=items,
        doc_no=doc_no,
        send_date=send_date,
        letter_paras=letter_paras,
        include_old_price=_pi_include_old_price(),
    )
    return kwargs, letter_body, items, effective_s


def _pi_on_email_change() -> None:
    """수신 목록을 정리하고 작성 수신·발송 주소를 같이 바꿈."""
    live = join_recipient_emails([str(st.session_state.get("pi_single_email") or "")])
    st.session_state["pi_single_email"] = live
    draft = dict(st.session_state.get("pi_mail_draft") or {})
    draft["to"] = live
    st.session_state["pi_mail_draft"] = draft
    st.session_state["pi_mail_inline_to"] = live
    st.session_state["pi_mail_compose_to_view"] = live


def _pi_on_cc_change() -> None:
    """참조는 직접 입력만. 쉼표 목록으로 정리해 메일 작성 참조에 반영."""
    live = join_recipient_emails([str(st.session_state.get("pi_single_cc") or "")])
    st.session_state["pi_single_cc"] = live
    draft = dict(st.session_state.get("pi_mail_draft") or {})
    draft["cc"] = live
    st.session_state["pi_mail_draft"] = draft
    st.session_state["pi_mail_inline_cc"] = live
    st.session_state["pi_mail_compose_cc_view"] = live


def _block_auto_email(email: str) -> None:
    """거래처 자동메일을 지운 뒤 단가표를 다시 그리지 않고 재충전만 막는다."""
    em = str(email or "").strip()
    if not em or "@" not in em:
        return
    blocked = [
        str(x).strip()
        for x in (st.session_state.get("pi_blocked_auto_emails") or [])
        if str(x).strip()
    ]
    if em.lower() not in {x.lower() for x in blocked}:
        blocked.append(em)
    st.session_state["pi_blocked_auto_emails"] = blocked


def _unblock_emails(emails: list[str]) -> None:
    drop = {str(e).strip().lower() for e in emails if str(e).strip()}
    if not drop:
        return
    left = [
        str(x).strip()
        for x in (st.session_state.get("pi_blocked_auto_emails") or [])
        if str(x).strip() and str(x).strip().lower() not in drop
    ]
    st.session_state["pi_blocked_auto_emails"] = left


def _take_typed_addrs(raw: str, dest_key: str) -> bool:
    """직접 입력 주소를 수신·참조 목록에 넣고 True면 작성란도 맞춘다."""
    extra = str(raw or "").strip()
    if not extra or "@" not in extra:
        return False
    st.session_state[dest_key] = join_recipient_emails(
        [str(st.session_state.get(dest_key) or ""), extra]
    )
    if dest_key == "pi_single_email":
        _unblock_emails(split_email_addrs(extra))
        _pi_on_email_change()
    else:
        _pi_on_cc_change()
    _paint_live_compose_addrs()
    return True


def _stash_typed_addr(widget_key: str) -> None:
    """엔터로 확정된 입력칸 값을 다음 그리기 전에 넣기 위해 보관. rerun 금지."""
    st.session_state[f"{widget_key}_commit"] = str(st.session_state.get(widget_key) or "")


def _on_to_add_change() -> None:
    _stash_typed_addr("pi_to_add")


def _on_cc_add_change() -> None:
    _stash_typed_addr("pi_cc_add")


def _typed_addr_source(widget_key: str, raw: str | None = None) -> str:
    """폼 반환값·엔터 보관값·입력칸 순으로 주소를 고른다. clear_on_submit 뒤에도 남는다."""
    for part in (
        str(raw or "").strip(),
        str(st.session_state.get(f"{widget_key}_commit") or "").strip(),
        str(st.session_state.get(widget_key) or "").strip(),
    ):
        if part and "@" in part:
            return part
    return ""


def _flush_typed_addr(widget_key: str, dest_key: str, raw: str | None = None) -> bool:
    """수신·참조 입력칸의 엔터/추가를 목록과 메일 작성에 넣고 칸을 비운다."""
    src = _typed_addr_source(widget_key, raw)
    if not _take_typed_addrs(src, dest_key):
        return False
    st.session_state[widget_key] = ""
    st.session_state.pop(f"{widget_key}_commit", None)
    if dest_key == "pi_single_email":
        _pi_bind_manual_emails_to_selected(src, note="수신칸 추가")
    return True


def _consume_typed_addr_commit(widget_key: str, dest_key: str) -> bool:
    """엔터로 넣은 주소를 칩·메일 작성보다 먼저 반영하고 입력칸을 비운다."""
    raw = str(st.session_state.pop(f"{widget_key}_commit", None) or "").strip()
    if not raw:
        return False
    if not _take_typed_addrs(raw, dest_key):
        return False
    st.session_state[widget_key] = ""
    if dest_key == "pi_single_email":
        _pi_bind_manual_emails_to_selected(raw, note="수신칸 추가")
    return True


def _pi_selected_clients() -> list[str]:
    """현재 선택 거래처(읽기 전용). 위젯 키를 건드리지 않는다."""
    picked = _norm_client_list(st.session_state.get("pi_single_clients"))
    if picked:
        return picked
    one = str(st.session_state.get("pi_single_client") or "").strip()
    return [one] if one else []


def _apply_merged_to_emails(auto_email: str, matched: list[str], *, client_token: str) -> None:
    """거래처 자동메일과 수신칸에 이미 있는 직접 입력을 합친다."""
    cur = str(st.session_state.get("pi_single_email") or "").strip()
    prev_auto = str(st.session_state.get("pi_email_auto") or "")
    merged = merge_keep_manual_emails(cur, prev_auto, auto_email)
    merged = exclude_blocked_emails(
        merged, st.session_state.get("pi_blocked_auto_emails")
    )
    auto_kept = exclude_blocked_emails(
        auto_email, st.session_state.get("pi_blocked_auto_emails")
    )
    st.session_state["pi_email_client"] = client_token
    st.session_state["pi_email_auto"] = auto_kept
    st.session_state["pi_email_matched_as"] = "; ".join(matched)
    st.session_state.pop("pi_single_email", None)
    st.session_state["pi_single_email"] = merged
    _pi_on_email_change()


def _pi_canonicalize_selected_clients() -> list[str]:
    """다른 표기로 고른 이름을 원장·매출 정식 이름으로 되돌린다.

    multiselect 위젯 생성 전·on_change에서만 호출한다. 렌더 중 반복 호출하면
    pi_single_clients 갱신으로 무한 로딩이 난다.
    """
    raw = _norm_client_list(st.session_state.get("pi_single_clients"))
    alias = st.session_state.get("_pi_client_alias") or {}
    sales_df = st.session_state.get("_pi_sales_df_cache")
    picked: list[str] = []
    for name in raw:
        canon = str(alias.get(name) or name)
        if isinstance(sales_df, pd.DataFrame):
            canon = resolve_sales_client_name(canon, sales_df) or canon
        if canon not in picked:
            picked.append(canon)
    if picked != raw:
        st.session_state["pi_single_clients"] = picked
    one = picked[0] if picked else ""
    if str(st.session_state.get("pi_single_client") or "") != one:
        st.session_state["pi_single_client"] = one
    return picked


def _pi_clear_recipients_for_new_clients(prev_token: str, picked: list[str]) -> None:
    """거래처를 다른 곳으로 바꾸면 이전 수신 메일을 비운다."""
    prev_set = {x for x in str(prev_token or "").split("\n") if x}
    new_set = set(picked or [])
    if not new_set:
        return
    # 이전 선택이 비어 있어도(임시저장 직후 등) 새로 고른 거래처 메일만 남긴다.
    if prev_set and prev_set.intersection(new_set):
        return
    st.session_state["pi_single_email"] = ""
    st.session_state["pi_email_auto"] = ""
    st.session_state.pop("pi_blocked_auto_emails", None)
    draft = dict(st.session_state.get("pi_mail_draft") or {})
    if draft:
        draft["to"] = ""
        st.session_state["pi_mail_draft"] = draft


def _pi_sync_draft_client(picked: list[str]) -> None:
    """고른 거래처를 메일 초안 client에 바로 맞춘다."""
    draft = dict(st.session_state.get("pi_mail_draft") or {})
    if not draft and not picked:
        return
    draft["client"] = ", ".join(picked) if picked else ""
    st.session_state["pi_mail_draft"] = draft


def _pi_on_clients_change() -> None:
    """거래처 다중 선택 변경 시 수신메일을 반영. 직접 입력한 주소는 유지·병합."""
    st.session_state.pop("pi_skip_email_fill", None)
    st.session_state.pop("pi_hold_addr_lock", None)
    prev_token = str(st.session_state.get("pi_email_client") or "")
    picked = _pi_canonicalize_selected_clients()
    st.session_state["pi_single_client"] = picked[0] if picked else ""
    _pi_sync_draft_client(picked)
    _pi_clear_recipients_for_new_clients(prev_token, picked)
    mail_df = st.session_state.get("_pi_mail_df_cache")
    joined, matched, _missing = lookup_emails_for_clients(
        picked, mail_df if isinstance(mail_df, pd.DataFrame) else pd.DataFrame()
    )
    _apply_merged_to_emails(joined, matched, client_token="\n".join(picked))


def _pi_letter_name_cache(
    sales_df: pd.DataFrame, staff: str, mail_df: pd.DataFrame, extra: list[str]
) -> list[str]:
    token = str(st.session_state.get("pi_sales_cache_token") or "")
    try:
        mtime = float(os.path.getmtime(PI_MAIL_CSV)) if os.path.isfile(PI_MAIL_CSV) else 0.0
    except OSError:
        mtime = 0.0
    nmail = 0 if mail_df is None else int(len(mail_df))
    key = (str(staff or ""), token, mtime, nmail)
    box = st.session_state.setdefault("_pi_letter_name_cache", {})
    if box.get("key") != key:
        box["key"] = key
        box["names"] = list_clients_for_letter(sales_df, staff, mail_df)
    names = list(box.get("names") or [])
    have = set(names)
    for one in _norm_client_list(extra):
        if one not in have:
            names.append(one)
            have.add(one)
    return names


def _pi_set_selected_clients(picked: list[str]) -> bool:
    """선택 목록 갱신. 대표 거래처가 바뀌면 True(공문·단가 재계산 필요)."""
    picked = _norm_client_list(picked)
    old_p = str(st.session_state.get("pi_single_client") or "").strip()
    st.session_state["pi_single_clients"] = picked
    st.session_state["pi_single_client"] = picked[0] if picked else ""
    _pi_on_clients_change()
    new_p = picked[0] if picked else ""
    return new_p != old_p


def _pi_choose_client_name(name: str) -> None:
    """검색 결과에서 고른 거래처를 넣고 검색어는 비운다."""
    _pi_add_selected_client(name)
    st.session_state["pi_client_q"] = ""


def _pi_add_selected_client(name: str) -> None:
    name = _clean_client_label(name)
    if not name:
        return
    picked = _pi_selected_clients()
    if name not in picked:
        picked = picked + [name]
        mail_df = st.session_state.get("_pi_mail_df_cache")
        em, _as = lookup_email_with_meta(
            name, mail_df if isinstance(mail_df, pd.DataFrame) else pd.DataFrame()
        )
        if em:
            _unblock_emails([str(em)])
    _pi_set_selected_clients(picked)
    st.session_state.pop("pi_client_q", None)


def _pi_drop_selected_client(name: str) -> None:
    name = str(name or "").strip()
    picked = [x for x in _pi_selected_clients() if x != name]
    _pi_set_selected_clients(picked)


def _pi_chip_btn_css() -> None:
    st.markdown(
        "<style>"
        "div[class*='st-key-pi_chip_del'] button,"
        "div[class*='st-key-pi_to_del'] button,"
        "div[class*='st-key-pi_cc_del'] button,"
        "div[class*='st-key-pi_to_rm'] button,"
        "div[class*='st-key-pi_cc_rm'] button{"
        "min-height:1.6rem!important;height:auto!important;"
        "padding:0.15rem 0.55rem!important;width:auto!important;"
        "max-width:100%!important;min-width:0!important;font-size:0.85rem!important;"
        "line-height:1.2!important;white-space:normal!important;word-break:break-all!important;}"
        "div[class*='st-key-pi_left_preview'] button,"
        "div[class*='st-key-pi_left_send'] button,"
        "div[class*='st-key-pi_left_summary'] button,"
        "div[class*='st-key-pi_mail_inline_cancel'] button,"
        "div[class*='st-key-pi_mail_inline_hold'] button,"
        "div[class*='st-key-pi_mail_inline_send'] button{"
        "white-space:normal!important;height:auto!important;min-height:2.4rem!important;"
        "line-height:1.25!important;padding:0.35rem 0.35rem!important;}"
        "</style>",
        unsafe_allow_html=True,
    )


def _render_addr_chip_buttons(addrs: list[str], *, key_prefix: str) -> str | None:
    """주소+× 한 버튼. 칸을 나누면 ×가 화면 밖으로 빠진다."""
    dropped = None
    for i, em in enumerate(addrs):
        if st.button(f"{em} ×", key=f"{key_prefix}_{i}"):
            dropped = em
    return dropped


def _render_email_addr_fields() -> None:
    """수신·참조를 나란히. 미리보기·공문 입력보다 위에 둔다."""
    _apply_pending_addr_drops()
    _consume_typed_addr_commit("pi_to_add", "pi_single_email")
    _consume_typed_addr_commit("pi_cc_add", "pi_single_cc")
    _pi_chip_btn_css()
    to_col, cc_col = st.columns(2, gap="medium")
    with to_col:
        to_addrs = split_email_addrs(st.session_state.get("pi_single_email") or "")
        st.markdown("수신 이메일")
        drop_to = _render_addr_chip_buttons(to_addrs, key_prefix="pi_to_rm")
        if drop_to:
            _drop_to_addr(drop_to)
            _pi_rerun()
        with st.form("pi_to_add_form", clear_on_submit=True, border=False):
            add_c1, add_c2 = st.columns([5, 1])
            with add_c1:
                raw_to = st.text_input(
                    "수신 이메일",
                    key="pi_to_add",
                    placeholder="받는곳@메일.com, 다음@메일.com",
                    label_visibility="collapsed",
                )
            with add_c2:
                add_to = st.form_submit_button(
                    "추가",
                    use_container_width=True,
                    on_click=_on_to_add_change,
                )
        if add_to:
            if _flush_typed_addr("pi_to_add", "pi_single_email", raw_to):
                _pi_rerun()
    with cc_col:
        cc_addrs = split_email_addrs(st.session_state.get("pi_single_cc") or "")
        st.markdown("참조 이메일")
        drop_cc = _render_addr_chip_buttons(cc_addrs, key_prefix="pi_cc_rm")
        if drop_cc:
            _drop_cc_addr(drop_cc)
            _pi_rerun()
        with st.form("pi_cc_add_form", clear_on_submit=True, border=False):
            cc_c1, cc_c2 = st.columns([5, 1])
            with cc_c1:
                raw_cc = st.text_input(
                    "참조 이메일",
                    key="pi_cc_add",
                    placeholder="참조@메일.com, 다음@메일.com",
                    label_visibility="collapsed",
                )
            with cc_c2:
                add_cc = st.form_submit_button(
                    "추가",
                    use_container_width=True,
                    on_click=_on_cc_add_change,
                )
        if add_cc:
            if _flush_typed_addr("pi_cc_add", "pi_single_cc", raw_cc):
                _pi_rerun()
    bound_flash = st.session_state.pop("_pi_mail_bound_flash", None)
    if bound_flash:
        st.success(f"연락처에 저장됨 · {bound_flash} (다음 선택부터 자동 반영)")
    missing = list(st.session_state.get("_pi_mail_missing") or [])
    auto_email = str(st.session_state.get("_pi_mail_auto_cap") or "")
    picked_n = int(st.session_state.get("_pi_mail_picked_n") or 0)
    if missing:
        st.caption("메일 없음: " + ", ".join(missing[:8]) + " · 수신칸에 넣고 추가·임시저장하면 연락처에 저장됩니다")
    elif not auto_email and picked_n:
        mail_df = st.session_state.get("_pi_mail_df_cache")
        if isinstance(mail_df, pd.DataFrame) and mail_df.empty:
            st.warning(
                "연락처가 없어 자동반영할 수 없습니다. "
                "아래 **📇 메일 연락처 관리**에서 저장하거나, 수신 이메일을 직접 입력하세요."
            )
    elif picked_n > 1 and auto_email:
        st.caption(f"수신 {len([x for x in auto_email.split(',') if x.strip()])}곳")


def _detach_clients_for_email(email: str) -> None:
    """지운 자동메일의 재충전만 막는다. 거래처·단가표 키는 건드리지 않는다."""
    _block_auto_email(email)
    st.session_state["pi_email_auto"] = remove_email_addr(
        str(st.session_state.get("pi_email_auto") or ""), email
    )


def _drop_to_addr(email: str) -> None:
    st.session_state["pi_single_email"] = remove_email_addr(
        str(st.session_state.get("pi_single_email") or ""), email
    )
    _detach_clients_for_email(email)
    st.session_state["pi_skip_email_fill"] = True
    _pi_on_email_change()
    _paint_live_compose_addrs()


def _drop_cc_addr(email: str) -> None:
    st.session_state["pi_single_cc"] = remove_email_addr(
        str(st.session_state.get("pi_single_cc") or ""), email
    )
    st.session_state["pi_skip_email_fill"] = True
    _pi_on_cc_change()
    _paint_live_compose_addrs()


def _apply_pending_addr_drops() -> None:
    """× 삭제는 자동채움보다 먼저 적용해야 메일 작성에서 사라진다."""
    drop_to = st.session_state.pop("pi_pending_drop_to", None)
    drop_cc = st.session_state.pop("pi_pending_drop_cc", None)
    if drop_to:
        _drop_to_addr(str(drop_to))
    if drop_cc:
        _drop_cc_addr(str(drop_cc))


def _prune_clients_missing_from_to() -> None:
    """수신칸에서 뺀 거래처 자동메일은 재충전 목록에서만 뺀다. 단가표 키는 유지."""
    live = {e.lower() for e in split_email_addrs(st.session_state.get("pi_single_email") or "")}
    mail_df = st.session_state.get("_pi_mail_df_cache")
    if not isinstance(mail_df, pd.DataFrame):
        mail_df = pd.DataFrame()
    auto_keep: list[str] = []
    matched: list[str] = []
    for name in _pi_selected_clients():
        em, as_name = lookup_email_with_meta(name, mail_df)
        em_s = str(em or "").strip()
        if em_s and em_s.lower() not in live:
            _block_auto_email(em_s)
            continue
        if em_s:
            auto_keep.append(em_s)
            matched.append(str(as_name or name))
    st.session_state["pi_email_auto"] = join_recipient_emails(auto_keep)
    st.session_state["pi_email_matched_as"] = "; ".join(matched)


def _pi_on_include_letter_body_change() -> None:
    """메일 작성 중 공문 첨부 on/off는 위젯 재실행으로 반영. 콜백에서 rerun 금지."""
    if st.session_state.get("pi_left_mode") == "mail" or st.session_state.get("pi_mail_draft"):
        st.session_state.pop("pi_mail_letter_token", None)
        st.session_state["pi_mail_letter_sync"] = True


def _render_include_letter_body_fields() -> None:
    """공문내용 첨부 체크. 메일 작성 중에는 부모에서 그려 첨부가 바로 반영되게 한다."""
    if "pi_include_letter_body" not in st.session_state:
        st.session_state["pi_include_letter_body"] = True
    st.checkbox(
        "1. 공문내용 첨부 포함 (선택)",
        key="pi_include_letter_body",
        on_change=_pi_on_include_letter_body_change,
    )


@st.fragment
def _render_include_letter_body_toggle() -> None:
    """공문내용 첨부 on/off만  comm김 — 메일 작성 중이 아니면 탭 전체 재로딩 없음."""
    _render_include_letter_body_fields()


def _pi_dashboard_staff() -> str:
    """상단 필터에서 고른 담당자. 메일 탭 거래처 검색이 그 사람을 따른다."""
    picked = st.session_state.get("dash_filter_staff")
    if isinstance(picked, (list, tuple)) and picked:
        return str(picked[0] or "").strip()
    if isinstance(picked, str):
        return picked.strip()
    return ""


def _pi_staff_widget_value(
    staff_opts: list[str],
    *,
    current: str | None,
    saved: str,
    dash: str,
    follow: str,
) -> str | None:
    """담당자 칸에 넣을 값.

    다른 탭을 다녀오면 위젯 값이 지워져 기본값 '전체'가 된다.
    그때는 마지막으로 고른 담당자를 다시 넣는다. None이면 지금 칸을 그대로 둔다.
    """
    opts = {str(one) for one in staff_opts}
    if current is not None:
        if dash in opts and follow != dash:
            return dash
        return None
    if saved in opts:
        return saved
    if dash in opts:
        return dash
    return None


def _render_single_client_picker(sales_df: pd.DataFrame, mail_df: pd.DataFrame) -> None:
    """거래처 검색·추가·삭제. 수신칸과 같은 화면에서 메일을 바로 넣는다."""
    st.session_state["_pi_mail_df_cache"] = mail_df
    st.session_state["_pi_sales_df_cache"] = sales_df
    staff_opts = ["전체"] + list_staff_options(sales_df)
    dash_staff = _pi_dashboard_staff()
    current = st.session_state.get("pi_single_staff") if "pi_single_staff" in st.session_state else None
    restore = _pi_staff_widget_value(
        staff_opts,
        current=None if current is None else str(current),
        saved=str(st.session_state.get("pi_staff_picked") or ""),
        dash=dash_staff,
        follow=str(st.session_state.get("_pi_staff_follow") or ""),
    )
    if restore is not None:
        st.session_state["pi_single_staff"] = restore
        if restore == dash_staff:
            st.session_state["_pi_staff_follow"] = dash_staff
    r1c1, r1c2, r1c3 = st.columns([1.0, 2.8, 1.0])
    with r1c1:
        staff = st.selectbox("담당자", staff_opts, key="pi_single_staff")
    st.session_state["pi_staff_picked"] = str(staff or "")
    names = _pi_letter_name_cache(sales_df, staff, mail_df, [])
    allowed = set(names)
    picked = [one for one in _pi_selected_clients() if one in allowed]
    if list(st.session_state.get("pi_single_clients") or []) != picked:
        st.session_state["pi_single_clients"] = picked
    with r1c2:
        opts, alias_of = _client_options_with_aliases(list(names))
        st.session_state["_pi_client_alias"] = alias_of
        cur = st.session_state.get("pi_single_clients")
        if isinstance(cur, str):
            st.session_state["pi_single_clients"] = [cur] if cur.strip() else []
        elif not isinstance(cur, list):
            st.session_state["pi_single_clients"] = list(picked)
        _pi_canonicalize_selected_clients()
        picked = st.multiselect(
            "거래처",
            options=opts,
            placeholder="거래처명 입력",
            key="pi_single_clients",
            on_change=_pi_on_clients_change,
        )
        picked = _norm_client_list(picked)
    client = picked[0] if picked else ""
    with r1c3:
        if len(picked) > 1:
            st.caption(f"선택 **{len(picked)}곳** · 공문 **{client}**")
        else:
            kind = classify_client_kind(client, sales_df) if client else ""
            st.caption(f"유형: **{kind}**" if kind else "일반 메일")


def _pi_on_client_change() -> None:
    """이전 단일 선택 콜백 — 다중 선택과 동일하게 맞춤."""
    one = str(st.session_state.get("pi_single_client") or "").strip()
    if "pi_single_clients" not in st.session_state:
        st.session_state["pi_single_clients"] = [one] if one else []
    _pi_on_clients_change()


def _render_email_row(clients: str | list[str], mail_df: pd.DataFrame) -> str:
    """거래처 선택 시 연락처에서 메일 자동반영(여러 곳이면 모두)."""
    st.session_state["_pi_mail_df_cache"] = mail_df
    _apply_pending_addr_drops()
    _consume_typed_addr_commit("pi_to_add", "pi_single_email")
    _consume_typed_addr_commit("pi_cc_add", "pi_single_cc")
    skip_fill = bool(st.session_state.get("pi_skip_email_fill"))
    _pi_apply_fields_to_compose()
    picked = _pi_selected_clients() or _norm_client_list(clients)
    token = "\n".join(picked)
    auto_email, matched_as, missing = lookup_emails_for_clients(picked, mail_df)
    try:
        mail_mtime = float(os.path.getmtime(PI_MAIL_CSV)) if os.path.isfile(PI_MAIL_CSV) else 0.0
    except OSError:
        mail_mtime = 0.0
    prev_client = st.session_state.get("pi_email_client")
    prev_mtime = st.session_state.get("pi_email_mail_mtime")
    cur_email = str(st.session_state.get("pi_single_email") or "").strip()
    client_changed = prev_client != token
    contacts_changed = prev_mtime != mail_mtime
    should_fill = False
    if picked and client_changed:
        should_fill = True
        st.session_state.pop("pi_skip_email_fill", None)
        skip_fill = False
        _pi_clear_recipients_for_new_clients(str(prev_client or ""), picked)
        cur_email = str(st.session_state.get("pi_single_email") or "").strip()
    if st.session_state.pop("pi_hold_addr_lock", None):
        should_fill = False
        st.session_state["pi_email_client"] = token
        st.session_state["pi_email_mail_mtime"] = mail_mtime
        st.session_state["pi_skip_email_fill"] = True
    elif picked and contacts_changed:
        should_fill = True
    elif picked and auto_email and not cur_email:
        should_fill = True
    if skip_fill:
        should_fill = False
    if should_fill:
        st.session_state["pi_email_mail_mtime"] = mail_mtime
        _apply_merged_to_emails(auto_email, matched_as, client_token=token)
    else:
        _prune_clients_missing_from_to()
        picked = _pi_selected_clients()
        token = "\n".join(picked)
        auto_email, matched_as, missing = lookup_emails_for_clients(picked, mail_df)

    st.session_state["_pi_mail_missing"] = list(missing or [])
    st.session_state["_pi_mail_auto_cap"] = str(auto_email or "")
    st.session_state["_pi_mail_picked_n"] = len(picked)
    return str(st.session_state.get("pi_single_email") or "")


def _render_mail_settings_expander(mail_df: pd.DataFrame) -> pd.DataFrame:
    with st.expander("📇 메일 연락처 관리", expanded=False):

        # ── 수동 등록 (항상 표시) ──
        st.markdown("##### 수동으로 거래처 메일 저장")
        with st.form("pi_mail_manual_upsert"):
            c1, c2, c3 = st.columns([1.4, 1.8, 1.0])
            with c1:
                n = st.text_input(
                    "거래처",
                    value=str(st.session_state.get("pi_single_client") or ""),
                    placeholder="예: 경민산업",
                )
            with c2:
                e = st.text_input("이메일", placeholder="name@example.com")
            with c3:
                note = st.text_input("비고", placeholder="선택")
            saved = st.form_submit_button("저장", type="primary", use_container_width=True)
        if saved:
            try:
                mail_df = upsert_mail_contact(mail_df, client=n, email=e, note=note)
                st.session_state["_pi_mail_df_cache"] = mail_df
                st.session_state.pop("_pi_mail_autoload_done", None)
                st.session_state["_pi_mail_saved_noted"] = False
                st.session_state["pi_email_mail_mtime"] = (
                    float(os.path.getmtime(PI_MAIL_CSV)) if os.path.isfile(PI_MAIL_CSV) else 0.0
                )
                cur_client = str(st.session_state.get("pi_single_client") or "").strip()
                if cur_client and _norm_name(cur_client) == _norm_name(n):
                    cur_em = str(st.session_state.get("pi_single_email") or "")
                    merged = join_recipient_emails([cur_em, str(e).strip()])
                    if merged != cur_em:
                        st.session_state.pop("pi_single_email", None)
                        st.session_state["pi_single_email"] = merged
                st.success(f"저장됨: {n} → {e}")
                _pi_rerun()
            except ValueError as err:
                st.error(str(err))

        # ── CSV 업로드 ──
        up = st.file_uploader("연락처 CSV 업로드", type=["csv"], key="pi_mail_upload")
        if up is not None:
            raw_bytes = up.getvalue()
            file_id = f"{up.name}:{len(raw_bytes)}:{hash(raw_bytes)}"
            already = st.session_state.get("_pi_mail_upload_id") == file_id
            if not already:
                try:
                    raw = _read_contacts_csv_bytes(raw_bytes)
                    merged = _normalize_mail_df(raw)
                except Exception as ex:
                    st.error(f"CSV 읽기 실패: {ex}")
                    raw = pd.DataFrame()
                    merged = pd.DataFrame(columns=["거래처", "이메일", "비고"])
                if not merged.empty:
                    # 업로드본과 기존 수동본 병합(같은 거래처는 업로드가 우선)
                    if mail_df is not None and not mail_df.empty:
                        merged = (
                            pd.concat([mail_df, merged], ignore_index=True)
                            .drop_duplicates(subset=["거래처"], keep="last")
                            .reset_index(drop=True)
                        )
                    save_mail_contacts(merged)
                    st.session_state["_pi_mail_upload_id"] = file_id
                    st.session_state.pop("_pi_mail_autoload_done", None)
                    st.session_state["_pi_mail_saved_noted"] = False
                    st.session_state["pi_email_mail_mtime"] = (
                        float(os.path.getmtime(PI_MAIL_CSV)) if os.path.isfile(PI_MAIL_CSV) else 0.0
                    )
                    st.success(f"`{up.name}` → 총 {len(merged)}건 저장")
                    mail_df = load_mail_contacts()
                    cur_client = str(st.session_state.get("pi_single_client") or "").strip()
                    picked_now = _pi_selected_clients()
                    if picked_now:
                        joined, matched, _missing = lookup_emails_for_clients(picked_now, mail_df)
                        _apply_merged_to_emails(
                            joined, matched, client_token="\n".join(picked_now)
                        )
                else:
                    cols = list(raw.columns) if raw is not None and not raw.empty else []
                    st.error(
                        "이메일·이름/회사 열을 찾지 못했습니다. "
                        "다음 주소록은 「아웃룩 주소록(.csv)」으로 내보내기 하세요."
                    )
                    if cols:
                        st.caption("감지된 열: " + ", ".join(str(c) for c in cols[:20]))
            elif not mail_df.empty:
                st.caption(f"업로드 반영됨 · 등록 {len(mail_df)}건")

        # ── 등록 목록: 통합 펼치기·접기 (시작 시 항상 접힘) ──
        if mail_df is None or mail_df.empty:
            st.info("등록된 연락처가 없습니다. 위에서 수동 저장하거나 CSV를 업로드하세요.")
            return mail_df

        q = st.text_input(
            "연락처 검색",
            key="pi_mail_contact_search",
            placeholder="거래처·이메일 일부 입력",
        )
        view = mail_df.copy()
        for c in ("거래처", "이메일", "비고"):
            if c not in view.columns:
                view[c] = ""
        if q and str(q).strip():
            qq = str(q).strip().lower()
            mask = (
                view["거래처"].astype(str).str.lower().str.contains(qq, na=False)
                | view["이메일"].astype(str).str.lower().str.contains(qq, na=False)
                | view["비고"].astype(str).str.lower().str.contains(qq, na=False)
            )
            view = view.loc[mask]

        st.caption(
            f"등록 {len(mail_df)}건"
            + (f" · 검색결과 {len(view)}건" if q else "")
        )
        if view.empty:
            st.warning("검색 결과가 없습니다.")
            return mail_df

        view = view.sort_values("거래처", kind="mergesort")
        gdf = pd.DataFrame(
            [
                {
                    "거래처": str(r.get("거래처") or "").strip(),
                    "이메일": str(r.get("이메일") or "").strip(),
                    "비고": (
                        ""
                        if str(r.get("비고") or "").strip().lower() == "nan"
                        else str(r.get("비고") or "").strip()
                    ),
                }
                for _, r in view.iterrows()
            ]
        )
        # 자음 분할 없이 통합 1개 expander · 시작 시 항상 접힘
        with st.expander(f"등록 연락처 전체 · {len(gdf)}건", expanded=False):
            st.dataframe(
                gdf,
                use_container_width=True,
                hide_index=True,
                height=min(420, 40 + 28 * min(len(gdf), 14)),
            )
            labels = [f"{r['거래처']}  ·  {r['이메일']}" for _, r in gdf.iterrows()]
            chosen = st.selectbox(
                "수정·삭제할 거래처",
                labels,
                key="pi_mail_list_pick",
            )
            sel_nm, sel_em = "", ""
            if "  ·  " in chosen:
                sel_nm, sel_em = chosen.split("  ·  ", 1)
            else:
                sel_nm = chosen
            sel_bg = ""
            hit = gdf[gdf["거래처"].astype(str) == sel_nm]
            if not hit.empty:
                sel_bg = str(hit.iloc[0].get("비고") or "")
                if not sel_em:
                    sel_em = str(hit.iloc[0].get("이메일") or "")
            with st.form("pi_mail_edit_all"):
                new_em = st.text_input("이메일 수정", value=sel_em)
                new_bg = st.text_input("비고 수정", value=sel_bg)
                b1, b2 = st.columns(2)
                with b1:
                    do_save = st.form_submit_button("수정 저장", use_container_width=True)
                with b2:
                    do_del = st.form_submit_button("삭제", use_container_width=True)
            if do_save:
                try:
                    mail_df = upsert_mail_contact(
                        mail_df, client=sel_nm, email=new_em, note=new_bg
                    )
                    st.session_state["_pi_mail_df_cache"] = mail_df
                    st.session_state["pi_email_mail_mtime"] = (
                        float(os.path.getmtime(PI_MAIL_CSV))
                        if os.path.isfile(PI_MAIL_CSV)
                        else 0.0
                    )
                    st.success(f"수정됨: {sel_nm}")
                    _pi_rerun()
                except ValueError as err:
                    st.error(str(err))
            if do_del:
                mail_df = delete_mail_contact(mail_df, sel_nm, sel_em)
                st.session_state["_pi_mail_df_cache"] = mail_df
                st.session_state["pi_email_mail_mtime"] = (
                    float(os.path.getmtime(PI_MAIL_CSV))
                    if os.path.isfile(PI_MAIL_CSV)
                    else 0.0
                )
                st.success(f"삭제됨: {sel_nm}")
                _pi_rerun()
    return mail_df


def _pi_clear_widget_session_keys() -> None:
    """defer 탭 복원 시 dialog 잔여 키만 제거.

    절대 지우면 안 되는 것: pi_left_* 버튼, pi_mail_compose_* 작성칸,
    pi_mail_upload, pi_single_* — 지우면 클릭·메일작성이 무시된다.
    """
    for k in list(st.session_state.keys()):
        if not isinstance(k, str):
            continue
        if k.startswith(("pi_dialog_",)):
            st.session_state.pop(k, None)


def _render_smtp_bar() -> dict:
    cfg = smtp_settings()
    tpl = resolve_letter_template()
    # 연동됨: 상단 공간을 덜 쓰도록 SMTP/테스트를 접힌 칸에 모음
    if cfg.get("ready"):
        with st.expander(
            f"SMTP · {smtp_status_label(cfg)} · 양식 `{os.path.basename(tpl)}`",
            expanded=False,
        ):
            t1, t2 = st.columns([1, 1])
            with t1:
                st.session_state.pop("pi_smtp_test", None)
                if st.button("SMTP 연결 테스트", use_container_width=True, key="pi_smtp_test_btn"):
                    ok, msg = test_smtp_connection(cfg)
                    (st.success if ok else st.error)(msg)
                    if not ok:
                        st.caption(
                            "연동됨으로 보여도 로그인이 실패하면 비밀번호·POP3/IMAP을 다시 확인하세요. "
                            "아래「SMTP 계정 변경」에서 다시 저장 후 테스트."
                        )
            with t2:
                st.caption(f"양식 경로: `{tpl}`")
    else:
        c1, c2, c3 = st.columns([2.5, 1.2, 1.2])
        with c1:
            st.caption(f"SMTP · {smtp_status_label(cfg)}")
        with c2:
            st.session_state.pop("pi_smtp_test", None)
            if st.button("SMTP 연결 테스트", use_container_width=True, key="pi_smtp_test_btn"):
                ok, msg = test_smtp_connection(cfg)
                (st.success if ok else st.error)(msg)
        with c3:
            st.caption(f"양식: `{os.path.basename(tpl)}`")

    # 미연동이면 expander 없이 바로 입력폼 표시
    if not cfg.get("ready") and not _pi_is_streamlit_cloud():
        st.info(
            "**다음메일 SMTP 미연동** — 아래에 아이디·비밀번호를 넣고 「저장 · 연동」을 누르세요. "
            "(다음메일 설정에서 POP3/IMAP 사용 ON)"
        )
        local = load_local_smtp()
        u0 = str(cfg.get("user") or local.get("smtp_user") or "")
        p0 = str(local.get("smtp_password") or "")
        with st.form("pi_local_smtp_form"):
            st.markdown("##### 🔐 SMTP 계정 설정 (다음메일)")
            provider = st.selectbox(
                "메일",
                ["daum", "gmail", "naver"],
                index=["daum", "gmail", "naver"].index(
                    str(local.get("smtp_provider") or cfg.get("provider") or "daum")
                )
                if str(local.get("smtp_provider") or cfg.get("provider") or "daum")
                in ("daum", "gmail", "naver")
                else 0,
            )
            user = st.text_input("메일 아이디", value=u0, placeholder="아이디@daum.net")
            password = st.text_input(
                "메일 비밀번호", value=p0, type="password", placeholder="다음메일 비밀번호"
            )
            from_name = st.text_input(
                "보내는 이름",
                value=str(local.get("smtp_from_name") or cfg.get("from_name") or "신일가스"),
            )
            relax_ssl = st.checkbox(
                "Mac SSL 오류 시 검증 완화 (CERTIFICATE_VERIFY_FAILED)",
                value=True,
            )
            saved = st.form_submit_button("저장 · 연동", use_container_width=True)
        if saved:
            if not user or not password:
                st.error("아이디와 비밀번호를 모두 입력하세요.")
            else:
                path = save_local_smtp(
                    user=user,
                    password=password,
                    provider=str(provider),
                    from_name=from_name,
                    ssl_verify="0" if relax_ssl else "1",
                )
                st.success(f"저장됨 → `{path}` · 연결 테스트로 확인하세요.")
                _pi_rerun()
        return smtp_settings()

    if not _pi_is_streamlit_cloud():
        with st.expander("🔐 SMTP 계정 변경 (다음메일)", expanded=False):
            st.caption(
                "로그인 실패 시 비밀번호를 다시 넣고 저장하세요. "
                f"`{PI_SMTP_LOCAL}`"
            )
            local = load_local_smtp()
            u0 = str(cfg.get("user") or local.get("smtp_user") or "")
            p0 = str(local.get("smtp_password") or "")
            with st.form("pi_local_smtp_form_edit"):
                provider = st.selectbox(
                    "메일",
                    ["daum", "gmail", "naver"],
                    index=["daum", "gmail", "naver"].index(
                        str(local.get("smtp_provider") or cfg.get("provider") or "daum")
                    )
                    if str(local.get("smtp_provider") or cfg.get("provider") or "daum")
                    in ("daum", "gmail", "naver")
                    else 0,
                )
                user = st.text_input("메일 아이디", value=u0, placeholder="아이디@daum.net")
                password = st.text_input(
                    "메일 비밀번호", value=p0, type="password", placeholder="다음메일 비밀번호"
                )
                from_name = st.text_input(
                    "보내는 이름",
                    value=str(local.get("smtp_from_name") or cfg.get("from_name") or "신일가스"),
                )
                relax_ssl = st.checkbox(
                    "Mac SSL 오류 시 검증 완화",
                    value=str(local.get("smtp_ssl_verify") or "0") in ("0", "false", "off"),
                )
                saved = st.form_submit_button("저장 · 연동", use_container_width=True)
            if saved:
                if not user or not password:
                    st.error("아이디와 비밀번호를 모두 입력하세요.")
                else:
                    path = save_local_smtp(
                        user=user,
                        password=password,
                        provider=str(provider),
                        from_name=from_name,
                        ssl_verify="0" if relax_ssl else "1",
                    )
                    st.success(f"저장됨 → `{path}`")
                    _pi_rerun()
    elif not cfg.get("ready"):
        st.warning("Cloud Secrets에 `smtp_user` / `smtp_password` 를 넣으세요.")
    return smtp_settings()


def _store_pi_left_pack(
    *,
    client: str,
    picked: list[str],
    email: str,
    staff: str,
    body_key: str,
    items_key: str,
    last: Optional[dict],
) -> dict:
    """오른쪽 공문 입력을 왼쪽 미리보기·메일보내기가 읽도록 저장."""
    letter_kwargs, letter_body, items_now, effective_s = _collect_letter_kwargs(
        client=client,
        email=email,
        body_key=body_key,
        items_key=items_key,
    )
    if not st.session_state.get("pi_include_price", True):
        letter_kwargs = dict(letter_kwargs)
        letter_kwargs["items"] = []
        items_now = []
    if not st.session_state.get("pi_include_letter_body", True):
        letter_kwargs = _strip_letter_body_from_kwargs(letter_kwargs)
        letter_body = ""
    title = str(letter_kwargs.get("title") or "")
    day_tag = date.today().strftime("%Y%m%d")
    pack = {
        "client": client,
        "picked": list(picked),
        "email": email,
        "staff": staff,
        "letter_kwargs": letter_kwargs,
        "letter_body": letter_body,
        "items_now": items_now,
        "effective_s": effective_s,
        "title": title,
        "pdf_name": f"공문_{client}_{day_tag}.pdf",
        "xlsx_name": f"공문_{client}_{day_tag}.xlsx",
        "last": last,
    }
    st.session_state["_pi_left_pack"] = pack
    return pack


def _fill_mail_compose_from_pack(pack: dict, *, keep: bool = False) -> None:
    """현재 공문 입력으로 메일 작성 초안을 연다. PDF는 만들지 않는다."""
    client = str(pack.get("client") or "")
    picked = list(pack.get("picked") or [])
    who = ", ".join(picked) if picked else client
    letter_kwargs = dict(pack.get("letter_kwargs") or {})
    items_now = list(pack.get("items_now") or [])
    effective_s = str(pack.get("effective_s") or "")
    title = str(pack.get("title") or "")
    pdf_name = str(pack.get("pdf_name") or "공문.pdf")
    staff = str(pack.get("staff") or "")
    attach_letter = _pi_attach_letter_pdf()
    to_now, cc_now = _pi_apply_fields_to_compose()
    if attach_letter:
        mail_body = _default_mail_body(who or "", effective_s, items_now)
        send_title = title or _default_letter_title()
    else:
        mail_body = _plain_mail_intro(who)
        send_title = (
            title if title and title != _default_letter_title() else ""
        )
    _open_mail_compose_dialog(
        client=who or "일반메일",
        email=to_now,
        title=send_title,
        body=mail_body,
        pdf_name=pdf_name,
        cc=cc_now,
        keep_compose=keep,
        letter_kwargs=letter_kwargs,
        staff=staff if staff != "전체" else "",
        items_n=len(items_now),
        attach_letter=attach_letter,
    )


def _ensure_mail_compose_first_screen(pack: dict) -> None:
    """메일 탭 첫 화면은 작성. 요약/엑셀을 누른 뒤에는 그 화면을 유지."""
    _restore_compose_live()
    if _pi_stay_on_mail_after_send():
        st.session_state["pi_left_mode"] = "mail"
    if not st.session_state.get("pi_left_opened"):
        st.session_state["pi_left_opened"] = True
        if st.session_state.get("pi_left_mode") in (None, "", "summary"):
            st.session_state["pi_left_mode"] = "mail"
    if "pi_left_mode" not in st.session_state:
        st.session_state["pi_left_mode"] = "mail"
    if st.session_state.get("pi_left_mode") != "mail":
        return
    # 임시저장 수정 중이거나 이미 초안이 있으면 공문 기본문으로 덮지 않는다.
    if st.session_state.get("pi_hold_editing_id") or st.session_state.get("pi_mail_draft"):
        return
    _fill_mail_compose_from_pack(pack)


@st.fragment
def _render_pi_left_panel() -> None:
    """미리보기·메일보내기·요약. 단가표는 부모에 두고 이 칸만 다시 그린다."""
    if st.session_state.get("pi_hold_show") and not st.session_state.get("pi_hold_save_error"):
        if _pi_request_hold_tab():
            return
    pack = dict(st.session_state.get("_pi_left_pack") or {})
    smtp_cfg = smtp_settings()
    client = str(pack.get("client") or "")
    picked = list(pack.get("picked") or [])
    email = str(pack.get("email") or "")
    staff = str(pack.get("staff") or "")
    letter_kwargs = dict(pack.get("letter_kwargs") or {})
    letter_body = str(pack.get("letter_body") or "")
    items_now = list(pack.get("items_now") or [])
    effective_s = str(pack.get("effective_s") or "")
    title = str(pack.get("title") or "")
    pdf_name = str(pack.get("pdf_name") or "공문.pdf")
    xlsx_name = str(pack.get("xlsx_name") or "공문.xlsx")
    last = pack.get("last")
    ignore_nav = _pi_consume_left_nav_block()
    st.session_state["_pi_nav_blocked_now"] = ignore_nav
    _ensure_mail_compose_first_screen(pack)
    _pi_chip_btn_css()

    st.markdown("##### 미리보기")
    mode_hint = st.session_state.get("pi_left_mode") or "mail"
    p1, p2, p3 = st.columns([1, 1, 1])
    with p1:
        do_preview = st.button(
            "엑셀 미리보기",
            use_container_width=True,
            type="primary" if mode_hint == "pdf" else "secondary",
            key="pi_left_preview",
        )
    with p2:
        do_send = st.button(
            "메일보내기",
            type="primary" if mode_hint == "mail" else "secondary",
            use_container_width=True,
            key="pi_left_send",
        )
    with p3:
        do_summary = st.button(
            "요약 보기",
            use_container_width=True,
            type="primary" if mode_hint == "summary" else "secondary",
            key="pi_left_summary_btn",
        )
    if ignore_nav or st.session_state.get("pi_mail_inline_send"):
        do_preview = False
        do_send = False
        do_summary = False
        st.session_state["pi_left_mode"] = "mail"

    mode = st.session_state.get("pi_left_mode") or "mail"

    if do_preview:
        # 미리보기로 나가기 전에 작성 칸을 초안에 남긴다.
        _remember_mail_compose_text()
        _pi_clear_mail_stay_flags()
        mode = "pdf"
        st.session_state["pi_left_mode"] = "pdf"

    if do_send:
        _remember_mail_compose_text()
        _fill_mail_compose_from_pack(pack, keep=_mail_compose_in_progress())
        mode = "mail"
        st.session_state["pi_left_mode"] = "mail"

    if do_summary:
        _remember_mail_compose_text()
        _pi_clear_mail_stay_flags()
        mode = "summary"
        st.session_state["pi_left_mode"] = "summary"

    if mode not in ("pdf", "excel"):
        _pi_release_preview_slot_height()

    if mode == "mail":
        if st.session_state.get("pi_mail_draft"):
            attach_now = _pi_attach_letter_pdf()
            if st.session_state.pop("pi_mail_letter_sync", None):
                ok_att = _sync_mail_letter_attachment(
                    letter_kwargs=letter_kwargs,
                    pdf_name=pdf_name,
                    attach_letter=attach_now,
                    force=True,
                    need_xlsx=False,
                )
                if attach_now and not ok_att and st.session_state.get("pi_pdf_error"):
                    st.error(f"첨부 PDF 생성 실패: {st.session_state.get('pi_pdf_error')}")
        _render_pi_left_mail_compose(smtp_cfg=smtp_cfg)
    elif mode in ("pdf", "excel"):
        try:
            _render_pi_history_excel_print(
                {
                    "client": client,
                    "title": title or str(letter_kwargs.get("title") or ""),
                    "doc_no": str(letter_kwargs.get("doc_no") or ""),
                    "send_date": letter_kwargs.get("send_date") or date.today(),
                    "effective_s": effective_s,
                    "letter_body": letter_body,
                    "items": list(items_now or []),
                    "letter_kwargs": letter_kwargs,
                },
                client=client,
            )
        except Exception as e:
            st.warning(f"엑셀 미리보기 표시 실패: {e}")
            _render_pi_live_letter_page(
                client=client,
                title=title or str(letter_kwargs.get("title") or ""),
                doc_no=str(letter_kwargs.get("doc_no") or ""),
                send_date=letter_kwargs.get("send_date") or date.today(),
                effective_s=effective_s,
                letter_body=letter_body,
                items=items_now,
                show_print=True,
            )
    else:
        _render_pi_left_summary(
            client=client,
            email=email,
            title=title,
            effective_s=effective_s,
            items=items_now,
            last=last if isinstance(last, dict) else None,
            letter_body=letter_body,
        )
        if st.session_state.get("pi_pdf_bytes"):
            st.download_button(
                "📥 최근 생성 PDF 다운로드",
                data=st.session_state["pi_pdf_bytes"],
                file_name=st.session_state.get("pi_pdf_name") or pdf_name,
                mime="application/pdf",
                key="pi_single_dl_pdf_keep",
                use_container_width=True,
            )


@st.fragment
def _render_pi_letter_body_box(body_key: str) -> None:
    """공문 본문만 다시 그린다. 엑셀 미리보기는 글자만 바꾼다."""
    # 임시저장 수정 복원본은 fragment 안에서 위젯 생성 직전에 심는다.
    pending_body = st.session_state.pop("pi_hold_letter_body_pending", None)
    if pending_body is not None and body_key:
        st.session_state[body_key] = str(pending_body)
    st.markdown("**1. 공문내용**")
    if st.button("기본공문양식 적용", key="pi_body_reset", use_container_width=True):
        if body_key:
            st.session_state[body_key] = _default_letter_body_text()
    st.text_area(
        "공문 본문",
        height=300,
        key=body_key or "pi_letter_body_none",
        label_visibility="collapsed",
    )
    _pi_sync_body_into_pack(body_key)
    _pi_push_letter_body_to_preview()


@st.fragment
def _render_pi_right_letter_form() -> None:
    """공문 입력·단가표만 다시 그린다. 왼쪽 메일 칸은 건드리지 않는다."""
    pack = dict(st.session_state.get("_pi_right_pack") or {})
    client = str(pack.get("client") or "")
    body_key = str(pack.get("body_key") or "")
    items_key = str(pack.get("items_key") or "")
    pct_key = "pi_global_pct"
    price_df = pack.get("price_df")
    if not isinstance(price_df, pd.DataFrame):
        price_df = pd.DataFrame()

    st.markdown("##### 공문 입력")
    _render_include_letter_body_fields()
    m1, m2 = st.columns(2)
    with m1:
        st.text_input("문서번호", value=_default_doc_no(client), key="pi_letter_doc_no")
    with m2:
        st.date_input("발송일자", value=date.today(), key="pi_letter_send_date")
    m3, m4, m5 = st.columns([2, 1, 1])
    with m3:
        letters = _pi_price_letter_choices()
        by_label = {row["label"]: row for row in letters}
        # 임시저장 수정 시 복원 제목을 보여 준다(양식 selectbox만 있으면 빈칸으로 보임).
        freeform_title = bool(st.session_state.get("pi_hold_title_freeform")) or bool(
            st.session_state.get("pi_hold_editing_id")
        )
        if by_label and not freeform_title:
            picked = st.selectbox(
                "제목",
                list(by_label),
                key="pi_letter_src",
                index=None,
                placeholder="공문 제목을 검색·선택하거나 직접 입력하세요",
                accept_new_options=True,
            )
            chosen = by_label.get(str(picked or ""))
            if chosen:
                _pi_apply_open_letter_file(body_key, letters, _pi_letter_book_token())
            elif str(picked or "").strip():
                # 목록에 없는 값은 직접 기입한 제목으로 쓴다.
                _pi_set_single_title(str(picked).strip())
        else:
            # 양식 선택은 제목 위젯보다 먼저 반영(위젯 생성 후 pi_single_title 수정 금지)
            if by_label:
                cur_src = st.session_state.get("pi_letter_src")
                if cur_src not in (None, "") and cur_src not in by_label:
                    st.session_state["pi_letter_src"] = None
                if st.session_state.get("pi_letter_src") and _pi_apply_open_letter_file(
                    body_key, letters, _pi_letter_book_token()
                ):
                    st.session_state.pop("pi_hold_title_freeform", None)
            _pi_consume_pending_single_title()
            if "pi_single_title" not in st.session_state:
                st.session_state["pi_single_title"] = _default_letter_title()
            st.text_input("제목", key="pi_single_title")
            if by_label:
                with st.expander("공문 양식에서 불러오기", expanded=False):
                    st.selectbox(
                        "양식 제목",
                        list(by_label),
                        key="pi_letter_src",
                        index=None,
                        placeholder="공문 제목을 검색하거나 선택하세요",
                    )
    with m4:
        st.date_input("시행일", value=date.today().replace(day=1), key="pi_single_eff")
    with m5:
        st.text_input("문의", value="031-366-0799", key="pi_single_contact")

    _render_pi_letter_body_box(body_key)

    if "pi_include_price" not in st.session_state:
        st.session_state["pi_include_price"] = True
    st.checkbox(
        "2. 단가적용 포함 (선택)",
        key="pi_include_price",
        help="끄면 공문·메일에 단가표가 들어가지 않습니다. 표는 그대로 보입니다.",
    )
    if not client:
        st.info("거래처를 선택하면 매출 단가표가 채워집니다.")
        items = []
    else:
        items = _render_items_table(
            editor_key=items_key or "pi_items_none",
            items=list(st.session_state.get(items_key) or []),
            pct_default=float(st.session_state.get(pct_key, 5.0)),
            client=client,
            price_df=price_df,
        )
        st.session_state[pct_key] = float(
            st.session_state.get(f"{items_key}_pct", st.session_state.get(pct_key, 5.0))
        )
        if not items:
            st.info("이 거래처의 매출 단가를 찾지 못했습니다. 표를 직접 입력하거나 ‘매출 최종단가 다시 불러오기’를 누르세요.")

    prev = dict(st.session_state.get("_pi_left_pack") or {})
    if prev and items_key and body_key:
        _store_pi_left_pack(
            client=str(prev.get("client") or client),
            picked=list(prev.get("picked") or []),
            email=str(st.session_state.get("pi_single_email") or prev.get("email") or ""),
            staff=str(prev.get("staff") or ""),
            body_key=body_key,
            items_key=items_key,
            last=prev.get("last"),
        )


@st.fragment
def render_price_increase_tab(sales_df: pd.DataFrame, latest_update_str: str = "") -> None:
    """공문 탭 — 업무일지형 좌우 레이아웃 · 개별·일괄·이력.

    fragment: 저장·버튼 클릭 시 공문 탭만 갱신(다른 탭·사이드바 전체 로딩 생략).
    """
    _ensure_dirs()
    _pi_apply_fresh_mail()
    _consume_hold_edit_open()
    _pi_hold_edit_kick_button()
    _rehydrate_compose_text()
    _pi_clear_widget_session_keys()
    # 매출 스냅샷 토큰 — 바뀌면 단가 캐시 무효화
    _n = 0 if sales_df is None else int(len(sales_df))
    st.session_state["pi_sales_cache_token"] = f"{latest_update_str}|{_n}"

    st.markdown(
        "<div class='sub-header dashboard-tab-panel-head'>📨 메일</div>",
        unsafe_allow_html=True,
    )
    cap = f"빌드 {PI_UI_BUILD}"
    if latest_update_str:
        cap += f" · 매출 {latest_update_str}"
    dev_caption(cap)

    mail_df, _autoload_note = ensure_mail_contacts_autoload()
    st.session_state["_pi_mail_df_cache"] = mail_df
    st.session_state["_pi_sales_df_cache"] = sales_df
    smtp_cfg = smtp_settings()

    tab_single, tab_bulk, tab_hold, tab_hist = st.tabs(
        ["개별 발송", "일괄 발송", "임시저장", "발송 이력"]
    )

    # ── 개별 발송 (업무일지형: 왼쪽 요약·미리보기·메일 / 오른쪽 공문·단가) ──
    with tab_single:
        _render_single_client_picker(sales_df, mail_df)
        picked = _pi_selected_clients()
        email = _render_email_row(picked, mail_df)
        client = picked[0] if picked else ""
        staff = str(st.session_state.get("pi_single_staff") or "전체")

        if True:
            last = last_sent_for_client(client)

            price_df = latest_unit_prices(sales_df, client)
            pct_key = "pi_global_pct"
            if pct_key not in st.session_state:
                st.session_state[pct_key] = 5.0
            items_key = _items_key(client)
            restoring_hold = isinstance(st.session_state.get("pi_hold_letter_restore"), dict)
            prev_price_client = str(st.session_state.get("pi_last_client") or "")
            if _pi_reload_prices_for_client(prev_price_client, client, restoring=restoring_hold):
                st.session_state[items_key] = _init_items_from_prices(
                    client, price_df, st.session_state[pct_key]
                )
                st.session_state["pi_include_price"] = True
                _bump_editor_widget(items_key)
            elif items_key not in st.session_state:
                st.session_state[items_key] = _init_items_from_prices(
                    client, price_df, st.session_state[pct_key]
                )
            elif not restoring_hold:
                # 화면 새로고침 전에 위젯의 선택·단가를 한 번만 확정한다.
                _pi_commit_editor_widget(items_key)
                renamed = _pi_rename_liter_bulk_items(st.session_state[items_key], price_df)
                if _pi_editor_signature(renamed) != _pi_editor_signature(st.session_state[items_key]):
                    st.session_state[items_key] = renamed
                    _bump_editor_widget(items_key)
                enriched = _enrich_items_monthly_avg(st.session_state[items_key], price_df)
                if _pi_editor_signature(enriched) != _pi_editor_signature(st.session_state[items_key]):
                    st.session_state[items_key] = enriched
                    _bump_editor_widget(items_key)
                flag = f"{items_key}_avg_col_v1"
                if not st.session_state.get(flag):
                    _bump_editor_widget(items_key)
                    st.session_state[flag] = True
            st.session_state["pi_last_client"] = client

            # 공문 본문 키 (거래처별). 제목으로 지정한 본문은 거래처를 바꿔도 유지.
            body_key = f"pi_letter_body_{_norm_name(client)}"
            prev_client = str(st.session_state.get("pi_body_client") or "")
            if not restoring_hold:
                st.session_state[body_key] = _pi_keep_letter_body(
                    client=client,
                    body_key=body_key,
                    prev_client=prev_client,
                    pinned=bool(st.session_state.get("_pi_letter_src_applied")),
                    bodies=st.session_state,
                )
                st.session_state["pi_body_client"] = client
            _apply_hold_letter_restore(client=client, body_key=body_key, items_key=items_key)

            _render_email_addr_fields()
            col_left, col_right = st.columns([1, 1], gap="medium")

            # 오른쪽 입력을 먼저 실행해 session_state를 갱신한 뒤 왼쪽 미리보기에 반영
            # (화면 배치는 columns 생성 순서대로 왼쪽|오른쪽 유지)
            st.session_state["_pi_right_pack"] = {
                "client": client,
                "body_key": body_key,
                "items_key": items_key,
                "price_df": price_df,
            }
            with col_right:
                _render_pi_right_letter_form()

            email = str(st.session_state.get("pi_single_email") or email or "")
            _store_pi_left_pack(
                client=client,
                picked=picked,
                email=email,
                staff=staff,
                body_key=body_key,
                items_key=items_key,
                last=last,
            )
            with col_left:
                _render_pi_left_panel()
    # ── 일괄 발송 (담당자 단위 · 거래처는 한 곳씩 개별 공문) ──
    with tab_bulk:
        bulk_mail = _render_bulk_single_mail_preview()
        letter_pick = _render_bulk_letter_attach(bulk_mail)
        staff_list = list_staff_options(sales_df)
        if not staff_list:
            st.warning("담당자 목록이 없습니다. 매출 데이터를 확인하세요.")
            b_staff = ""
        else:
            # index=None: 개별발송만 볼 때 일괄 표(거래처×분류)를 미리 만들지 않는다
            b_staff = st.selectbox(
                "담당자 (필수)",
                staff_list,
                key="pi_bulk_staff",
                index=None,
                placeholder="담당자를 선택하세요",
            ) or ""
        bulk_clients = list_clients_for_staff(sales_df, b_staff) if b_staff else []

        # 담당자 바뀌면 선택 위젯 리셋 → 다시 전체 선택
        prev_staff = st.session_state.get("pi_bulk_staff_prev")
        if prev_staff != b_staff:
            st.session_state["pi_bulk_staff_prev"] = b_staff
            st.session_state.pop("pi_bulk_select", None)
            ver = int(st.session_state.get("pi_bulk_sel_ver", 0)) + 1
            st.session_state["pi_bulk_sel_ver"] = ver

        rows = []
        for cl in bulk_clients:
            em = lookup_email(cl, mail_df)
            last = last_sent_for_client(cl)
            rows.append(
                {
                    "발송": True,  # 담당자 내 거래처 전체 선택 기본
                    "거래처": cl,
                    "이메일": em or "(미등록)",
                    "유형": classify_client_kind(cl, sales_df),
                    "최근발송일": last.get("date", "") if last else "",
                    "최근제목": last.get("subject", "") if last else "",
                }
            )
        bulk_df = pd.DataFrame(rows)
        if not b_staff:
            st.info("담당자를 선택하세요.")
        elif bulk_df.empty:
            st.info("해당 담당자 거래처가 없습니다.")
        else:
            sel1, sel2 = st.columns(2)
            with sel1:
                if st.button("담당자 거래처 전체 선택", key="pi_bulk_all_on", use_container_width=True):
                    st.session_state["pi_bulk_force_all"] = True
                    st.session_state["pi_bulk_force_none"] = False
                    st.session_state["pi_bulk_sel_ver"] = int(st.session_state.get("pi_bulk_sel_ver", 0)) + 1
                    st.session_state.pop("pi_bulk_select", None)
                    _pi_rerun()
            with sel2:
                if st.button("전체 제외", key="pi_bulk_all_off", use_container_width=True):
                    st.session_state["pi_bulk_force_all"] = False
                    st.session_state["pi_bulk_force_none"] = True
                    st.session_state["pi_bulk_sel_ver"] = int(st.session_state.get("pi_bulk_sel_ver", 0)) + 1
                    st.session_state.pop("pi_bulk_select", None)
                    _pi_rerun()

            if st.session_state.get("pi_bulk_force_none"):
                bulk_df["발송"] = False
            elif st.session_state.get("pi_bulk_force_all", True):
                bulk_df["발송"] = True
            # force 플래그는 한 번 반영 후 유지 위해 데이터에만 적용; 위젯 키는 ver로 갱신

            _pi_commit_bulk_email_on_leave()
            edited_bulk = st.data_editor(
                bulk_df,
                column_config={
                    "발송": st.column_config.CheckboxColumn(
                        "발송",
                        default=True,
                    ),
                    "거래처": st.column_config.TextColumn("거래처", disabled=True),
                    "이메일": st.column_config.TextColumn(
                        "이메일",
                        help="미등록이면 주소를 적습니다. 적은 메일은 거래처에 저장됩니다.",
                    ),
                    "유형": st.column_config.TextColumn("유형", disabled=True),
                    "최근발송일": st.column_config.TextColumn("최근발송일", disabled=True),
                    "최근제목": st.column_config.TextColumn("최근제목", disabled=True),
                },
                hide_index=True,
                use_container_width=True,
                key=f"pi_bulk_select_v{int(st.session_state.get('pi_bulk_sel_ver', 0))}",
            )
            mail_df, saved_bulk_emails = save_bulk_unregistered_emails(edited_bulk, mail_df)
            if saved_bulk_emails:
                st.session_state["_pi_mail_df_cache"] = mail_df
                st.caption("거래처에 저장한 메일: " + ", ".join(saved_bulk_emails))
            # 발송 체크된 곳 — 표에 적은 메일도 발송 대상에 넣는다
            checked = edited_bulk[edited_bulk["발송"] == True].copy()  # noqa: E712
            checked["_typed_email"] = checked["이메일"].map(bulk_typed_client_email)
            has_mail = checked["_typed_email"].astype(str).str.contains("@", na=False)
            targets = checked[has_mail].copy()
            targets["이메일"] = targets["_typed_email"]
            no_mail = checked[~has_mail]
            st.caption(
                f"담당자 **{b_staff}** · 선택 {len(checked)}/{len(bulk_df)}곳 "
                f"· 발송가능(메일) **{len(targets)}**곳 · 메일미등록 {len(no_mail)}곳"
            )
            if not no_mail.empty:
                st.caption(
                    "메일 미등록 거래처는 이메일 칸에 주소를 적으면 거래처에 저장됩니다: "
                    + ", ".join(no_mail["거래처"].astype(str).head(8).tolist())
                    + (" …" if len(no_mail) > 8 else "")
                )

            mail_now = _pi_bulk_source_mail()
            custom_subject = str(mail_now.get("subject") or "").strip()
            letter_ready = bool(letter_pick.get("ready"))
            confirm = st.checkbox(
                f"선택 거래처에 **개별 발송 내용**을 한 곳씩 보냅니다 ({len(targets)}곳, 되돌릴 수 없음)",
                key="pi_bulk_confirm",
            )
            if not custom_subject:
                st.error("개별 발송에서 메일 제목을 입력하세요.")
            if letter_pick.get("attach_letter") and not letter_ready:
                st.error("첨부할 공문을 지정하거나 공문 PDF 파일을 올리세요.")
            if st.button(
                "📧 개별 발송 내용 일괄 전송",
                type="primary",
                key="pi_bulk_send",
                disabled=not confirm or targets.empty or not custom_subject or not letter_ready,
            ):
                if not smtp_cfg.get("ready"):
                    st.error("SMTP secrets 미설정")
                else:
                    prog = st.progress(0.0)
                    status = st.empty()
                    results: list[str] = []
                    n = len(targets)
                    body_b = str(mail_now.get("body") or "")
                    custom_extra = bulk_custom_extra_attachments(mail_now)
                    custom_attach = bool(letter_pick.get("attach_letter"))
                    custom_cc = cc_for_plain_mail(
                        str(mail_now.get("cc") or ""),
                        attach_letter=custom_attach,
                    )
                    letter_title = (
                        str(letter_pick.get("letter_title") or "").strip()
                        or str(mail_now.get("letter_title") or "").strip()
                        or custom_subject
                    )
                    letter_body = str(
                        letter_pick.get("letter_body") or mail_now.get("letter_body") or ""
                    )
                    letter_eff = (
                        str(letter_pick.get("effective") or mail_now.get("effective") or "").strip()
                        or date.today().replace(day=1).strftime("%Y-%m-%d")
                    )
                    letter_paras = (
                        _body_text_to_paras(letter_body)
                        if letter_body.strip()
                        else dict(_DEFAULT_LETTER_PARAS)
                    )
                    uploaded_pdf = letter_pick.get("letter_pdf_bytes")
                    uploaded_name = str(letter_pick.get("letter_pdf_name") or "").strip()
                    include_price = bool(st.session_state.get("pi_include_price", True))
                    for i, (_, row) in enumerate(targets.iterrows()):
                        cl = str(row["거래처"])
                        em = str(row["이메일"]).strip()
                        status.info(f"({i + 1}/{n}) **{cl}** 개별 발송 중…")
                        items_b: list[dict] = []
                        pdf_b = None
                        dl = ""
                        letter_kw_b: dict = {}
                        subject_b = custom_subject
                        if custom_attach:
                            price_df_b = latest_unit_prices(sales_df, cl)
                            items_b = (
                                _init_items_from_prices(cl, price_df_b, 0.0)
                                if include_price
                                else []
                            )
                            letter_kw_b = {
                                "client": cl,
                                "email": em,
                                "title": letter_title,
                                "body": letter_body,
                                "effective": letter_eff,
                                "contact": "031-366-0799",
                                "items": items_b,
                                "letter_paras": letter_paras,
                            }
                            if isinstance(uploaded_pdf, (bytes, bytearray)) and uploaded_pdf:
                                pdf_b = bytes(uploaded_pdf)
                                dl = uploaded_name or "공문.pdf"
                            else:
                                dl = f"공문_{cl}_{date.today().strftime('%Y%m%d')}.pdf"
                                pdf_b = _build_letter_pdf_bytes(**letter_kw_b)
                        ok, msg = send_mail_smtp(
                            to_addr=em,
                            subject=subject_b,
                            body=_with_mail_signature(body_b),
                            attachment_bytes=pdf_b,
                            attachment_name=dl or "공문.pdf",
                            extra_attachments=custom_extra,
                            cc=custom_cc,
                        )
                        append_sent_log(
                            client=cl,
                            email=em,
                            subject=subject_b,
                            ok=ok,
                            mode="bulk",
                            staff=b_staff,
                            items=len(items_b),
                            msg=msg,
                            body=_with_mail_signature(body_b),
                            attach_letter=bool(pdf_b),
                            letter_kwargs=letter_kw_b,
                        )
                        results.append(f"{'✅' if ok else '❌'} {cl}: {msg}")
                        prog.progress((i + 1) / max(n, 1))
                    status.empty()
                    for line in results:
                        st.write(line)
                    st.success(f"담당자 [{b_staff}] 거래처별 개별 발송 완료 ({n}건)")

    # ── 임시저장 (일괄 발송과 발송 이력 사이) ──
    with tab_hold:
        _render_pi_hold_mail(smtp_cfg)
    if st.session_state.pop("pi_hold_open_mail_tab", None):
        _pi_focus_single_tab()
    elif st.session_state.pop("pi_hold_show", None):
        _pi_focus_hold_tab()
    elif st.session_state.pop("pi_bulk_open_tab", None):
        _pi_click_inner_tab("일괄발송", nonce=f"bulk-mail:{time.time_ns()}")

    # ── 발송 이력 ──
    with tab_hist:
        _render_pi_sent_history()

    smtp_cfg = _render_smtp_bar()
    mail_df = _render_mail_settings_expander(mail_df)
    st.session_state["_pi_mail_df_cache"] = mail_df

