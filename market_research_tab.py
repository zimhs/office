"""시장조사 탭 — Drive「Desktop/업무/시장조사」자료를 지역·산업단지·공급사로 정리해 조회."""
from __future__ import annotations

import http.cookiejar
import io
import json
import math
import os
import pickle
import re
import shutil
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import uuid
from collections import Counter
from datetime import date, datetime, timezone
from pathlib import Path

import pandas as pd
import streamlit as st

try:
    import market_research_cascade as mr_cascade
except Exception:  # pragma: no cover
    mr_cascade = None

try:
    from openpyxl import load_workbook
except Exception:  # pragma: no cover
    load_workbook = None

MR_CACHE_DIR = os.path.join("uploaded_cache", "market_research")
MR_HP_GAS_FILE = os.path.join(MR_CACHE_DIR, "hp_gas_directory.csv")
MR_HP_GAS_META = os.path.join(MR_CACHE_DIR, "hp_gas_directory.meta.json")
MR_HP_GAS_INFO_URL = "https://file.localdata.go.kr/file/high_pressure_gas/info"
MR_HP_GAS_DOWNLOAD_URL = "https://file.localdata.go.kr/file/download/high_pressure_gas/info"
_HP_GAS_VEHICLE = (
    "CNG",
    "LPG",
    "LNG",
    "수소",
    "천연가스",
    "도시가스",
    "한국가스공사",
    "충전소",
    "주유",
    "소방",
    "119",
    "바이오가스",
    "엘피지",
    "에너지",
)
_HP_GAS_INDUSTRIAL = ("가스", "산소", "질소", "탄산", "알곤", "아르곤", "헬륨", "헬리움")
_HP_GAS_SIDO = (
    "서울특별시",
    "부산광역시",
    "대구광역시",
    "인천광역시",
    "광주광역시",
    "대전광역시",
    "울산광역시",
    "세종특별자치시",
    "경기도",
    "강원특별자치도",
    "강원도",
    "충청북도",
    "충청남도",
    "전북특별자치도",
    "전라북도",
    "전라남도",
    "전남광주통합특별시",
    "경상북도",
    "경상남도",
    "제주특별자치도",
    "제주도",
)
MR_CATEGORIES = ("전체", "시장조사", "거래처", "충전소", "판매점")
MR_DIRECTORY_CATS = frozenset({"충전소", "판매점"})
MR_FOUND_EMAIL_FILE = os.path.join(MR_CACHE_DIR, "found_emails.csv")
MR_ADDRESS_FILE = os.path.join("uploaded_cache", "address.csv")
MR_SALES_DIR = os.path.join("uploaded_cache", "sales")
_MR_EMAIL_RE = re.compile(r"[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}", re.I)
MR_MANUAL_FILE = os.path.join(MR_CACHE_DIR, "manual_entries.json")
MR_UPLOAD_DIR = os.path.join(MR_CACHE_DIR, "uploads")
MR_UPLOAD_MANIFEST = os.path.join(MR_UPLOAD_DIR, "manifest.json")
MR_MANUAL_SOURCE = "직접입력"
MR_FRAME_PKL = os.path.join(MR_CACHE_DIR, "_merged_frame.pkl")
MR_FRAME_SIG = os.path.join(MR_CACHE_DIR, "_merged_frame.sig")
MR_BUNDLE_PKL = os.path.join(MR_CACHE_DIR, "_tab_bundle.pkl")
MR_BUNDLE_SIG = os.path.join(MR_CACHE_DIR, "_tab_bundle.sig")
_MR_DRIVE_SYNCED = False
MR_UPLOAD_KINDS = [
    ("자동", "파일명·양식으로 자동 감지"),
    ("지역시장조사", "시장조사(67) 스타일 — 상호/위치/현공급처"),
    ("방문조사", "김진혁·mail 스타일 — 업체명/공급처/사용가스"),
    ("LCO2경쟁사", "LCO2 경쟁사 취합본"),
    ("화성공장등록", "공장등록검색 (회사명·산업단지명)"),
    ("서진산업가스", "서진 거래처 시트"),
]
MR_DRIVE_CANDIDATES = [
    os.path.expanduser(
        "~/Library/CloudStorage/GoogleDrive-3023526@gmail.com/"
        "다른 컴퓨터/내 컴퓨터 (1)/Desktop/업무/시장조사"
    ),
    os.path.expanduser(
        "~/Library/CloudStorage/GoogleDrive-3023526@gmail.com/"
        "다른 컴퓨터/내 컴퓨터/업무/시장조사"
    ),
    os.path.join("Desktop", "업무", "시장조사"),
]

_SKIP_SHEET = re.compile(
    r"스케줄|원장|용기재고|재고현황|Sheet1\s*\(|^\d+$",
    re.I,
)

# 산업단지 분류 — 공장등록 DB 공식명 + 주소 키워드 + 읍면동/리 맵
# (업체마다 실시간 웹검색은 느리고 불안정 → 등록 DB·공개 단지 위치 규칙 사용)
_COMPLEX_RULES: list[tuple[re.Pattern[str], str]] = [
    (re.compile(r"동탄\s*도시\s*첨단|동탄도시첨단"), "화성동탄도시첨단산업단지"),
    (re.compile(r"동탄\s*일반|동탄산단|동탄\s*산업단지"), "화성동탄일반산업단지"),
    (re.compile(r"발안|팔탄.*발안|화성발안|발안리|구문천리|하길리"), "화성발안일반산업단지"),
    (re.compile(r"바이오\s*밸리|바이오밸리"), "화성바이오밸리일반산업단지"),
    (re.compile(r"전곡|전곡해양|전곡리|장외리"), "화성전곡해양일반산업단지"),
    (re.compile(r"마도\s*(일반|공단|산업)|화성마도|마도공단|마도안길|쌍송리|송정리|금당리|두곡리|석교리|해문리|백곡리"), "화성마도일반산업단지"),
    (re.compile(r"송산\s*테크노|테크노\s*파크|송산테크노|지화리|중송리"), "화성송산테크노파크일반산업단지"),
    (re.compile(r"송산\s*그린|그린\s*시티|송산그린|삼존리"), "송산그린시티 국가산업단지"),
    (re.compile(r"정남\s*(일반|산단|산업)|화성정남|음양리|귀래리|문학리|괘랑리|덕절리"), "화성정남일반산업단지"),
    (re.compile(r"향남\s*제약|제약\s*일반"), "화성향남제약일반산업단지"),
    (re.compile(r"향남\s*(지방|산단|산업|공단)|화성향남|동오리|백토리|화리현리|증거리|상신리|송곡리|길성리|상두리|수직리"), "화성향남지방산업단지"),
    (re.compile(r"주곡|화성주곡|주곡리"), "화성주곡일반산업단지"),
    (re.compile(r"화남|화성화남"), "화성화남일반산업단지"),
    (re.compile(r"장안\s*제?\s*2|장안2"), "장안제2첨단일반산업단지"),
    (re.compile(r"장안\s*제?\s*1|장안1|장안\s*첨단"), "장안제1첨단일반산업단지"),
    (re.compile(r"반월국가|반월\s*산단|반월동"), "반월국가산업단지"),
    (re.compile(r"시화|시화공단|시화MTV|정왕동"), "시화국가산업단지"),
    (re.compile(r"남동\s*(공단|산단|국가)|남동국가"), "남동국가산업단지"),
    (re.compile(r"포승|포승국가|평택.*포승"), "포승국가산업단지"),
    (re.compile(r"아산\s*국가|아산국가"), "아산국가산업단지"),
    (re.compile(r"평택\s*(산단|공단|일반)|평택공단"), "평택일반산업단지"),
    (re.compile(r"안성\s*(산단|공단|테크노)|안성공단"), "안성일반산업단지"),
    (re.compile(r"용인\s*(테크노|산단)|용인테크노"), "용인테크노밸리일반산업단지"),
    (re.compile(r"미음\s*산단|미음산단|과학산단"), "부산미음일반산업단지"),
    (re.compile(r"고덕\s*(산단|일반)|상몽산단|예산.*고덕"), "예산고덕일반산업단지"),
    (re.compile(r"증평\s*.*산단|증평2산단"), "증평일반산업단지"),
    (re.compile(r"메가폴리스|대소원"), "충주메가폴리스일반산업단지"),
    (re.compile(r"명지\s*(산단|국제)|녹산"), "부산명지녹산국가산업단지"),
    # 동 단위 (공장등록 고신뢰)
    (re.compile(r"영천동"), "화성동탄도시첨단산업단지"),
    (re.compile(r"방교동"), "화성동탄일반산업단지"),
]
# 주소에 「○○산단」만 있고 위 규칙에 안 걸릴 때 쓰는 보조 패턴
_COMPLEX_ADDR_TOKEN = re.compile(
    r"([가-힣A-Za-z0-9]{2,16})\s*산단(?:로|길|단지|공단)?"
)
_COMPLEX_AREA_ADDR = re.compile(
    r"(?:화성시|평택시|안산시|시흥시|안성시|용인시)?\s*"
    r"([가-힣]+(?:읍|면|동))"
    r"(?:\s*([가-힣]+리))?"
)

_REGION_RULES: list[tuple[re.Pattern[str], str]] = [
    (re.compile(r"화성|동탄|향남|팔탄|마도|봉담|우정|장안|비봉|양감|정남|서신"), "화성"),
    (re.compile(r"평택|송탄|팽성|청북|포승|안중"), "평택"),
    (re.compile(r"안성"), "안성"),
    (re.compile(r"오산"), "오산"),
    (re.compile(r"용인|처인|기흥|수지도"), "용인"),
    (re.compile(r"수원"), "수원"),
    (re.compile(r"안산|단원|상록"), "안산"),
    (re.compile(r"시흥|정왕|배곧"), "시흥"),
    (re.compile(r"광명"), "광명"),
    (re.compile(r"군포"), "군포"),
    (re.compile(r"의왕"), "의왕"),
    (re.compile(r"안양|동안|만안"), "안양"),
    (re.compile(r"과천"), "과천"),
    (re.compile(r"성남|분당|판교|수정구|중원구"), "성남"),
    (re.compile(r"광주(?:시|도)?(?!\s*광역시)|경기\s*광주"), "경기광주"),
    (re.compile(r"이천"), "이천"),
    (re.compile(r"여주"), "여주"),
    (re.compile(r"김포"), "김포"),
    (re.compile(r"부천"), "부천"),
    (re.compile(r"인천|남동|연수|부평|계양|서구\s*금곡|미추홀"), "인천"),
    (re.compile(r"서울|금천|가산|구로|영등포|강서|송파"), "서울"),
    (re.compile(r"당진"), "당진"),
    (re.compile(r"서산|태안|홍성|예산|아산|천안|공주|보령|논산|부여"), "충남"),
    (re.compile(r"음성|진천|증평|충주|청주|제천|옥천|영동|괴산"), "충북"),
    (re.compile(r"대전"), "대전"),
    (re.compile(r"세종"), "세종"),
    (re.compile(r"부산|강서구\s*미음|사하|사상"), "부산"),
    (re.compile(r"창원|진해|마산|김해|양산|함안|거제|통영|진주"), "경남"),
    (re.compile(r"울산"), "울산"),
    (re.compile(r"대구"), "대구"),
    (re.compile(r"광주광|광주시\s*서구|남구\s*서문대"), "광주"),
    (re.compile(r"여수|광양|순천|영암|무안|나주|목포"), "전남"),
    (re.compile(r"전주|군산|익산|완주"), "전북"),
    (re.compile(r"강원|원주|춘천|강릉"), "강원"),
    (re.compile(r"충남|충청남"), "충남"),
    (re.compile(r"충북|충청북"), "충북"),
    (re.compile(r"경기"), "경기기타"),
]


def _s(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and pd.isna(v):
        return ""
    t = str(v).strip()
    if t.lower() in {"nan", "none", "null"}:
        return ""
    return re.sub(r"\s+", " ", unicodedata.normalize("NFC", t))


def _company_key(name: str) -> str:
    """중복 병합용 업체 키 — ㈜/주식회사/공백·괄호 제거."""
    t = _s(name)
    t = re.sub(
        r"(주식회사|유한회사|유한책임회사|\(주\)|㈜|㈔|㈜)",
        "",
        t,
        flags=re.I,
    )
    t = re.sub(r"[\s\(\)（）\[\]【】·\.\-_/,，、xX×]+", "", t)
    return t.casefold()


def _mr_is_closed_client(name: str) -> bool:
    t = _s(name)
    return bool(t) and t[0] in {"z", "Z"}


def _mr_add_customer_key(keys: set[str], name: str) -> None:
    if _mr_is_closed_client(name):
        return
    k = _company_key(name)
    if len(k) >= 2:
        keys.add(k)


def _dashboard_customer_keys() -> set[str]:
    """대시보드 주소록·매출에 등록된 거래처명 키."""
    keys: set[str] = set()
    if os.path.isfile(MR_ADDRESS_FILE):
        try:
            raw = pd.read_csv(MR_ADDRESS_FILE, encoding="utf-8-sig", header=None)
        except Exception:
            try:
                raw = pd.read_csv(MR_ADDRESS_FILE, encoding="cp949", header=None)
            except Exception:
                raw = pd.DataFrame()
        header_i = None
        if not raw.empty:
            for i, row in raw.iterrows():
                vals = [_s(x) for x in row.tolist()]
                if "사업체명" in vals or "상호" in vals:
                    header_i = i
                    break
        if header_i is not None:
            body = raw.iloc[header_i + 1 :].copy()
            body.columns = [
                _s(x) or f"c{j}" for j, x in enumerate(raw.iloc[header_i].tolist())
            ]
            for col in ("사업체명", "상호"):
                if col not in body.columns:
                    continue
                for name in body[col].tolist():
                    _mr_add_customer_key(keys, name)
    if os.path.isdir(MR_SALES_DIR):
        for fn in sorted(os.listdir(MR_SALES_DIR)):
            if not fn.lower().endswith(".csv"):
                continue
            path = os.path.join(MR_SALES_DIR, fn)
            raw = pd.DataFrame()
            for enc in ("utf-8-sig", "cp949", "euc-kr"):
                try:
                    raw = pd.read_csv(path, encoding=enc, header=None, dtype=str)
                    break
                except Exception:
                    raw = pd.DataFrame()
            if raw.empty:
                continue
            header_i = None
            client_j = 0
            for i, row in raw.head(30).iterrows():
                vals = [_s(x) for x in row.tolist()]
                if "거래처" in vals:
                    header_i = i
                    client_j = vals.index("거래처")
                    break
            if header_i is None:
                continue
            for name in raw.iloc[header_i + 1 :, client_j].tolist():
                label = _s(name)
                if not label or label in {"거래처", "거래처별 합계", "합계", "미지정"}:
                    continue
                _mr_add_customer_key(keys, label)
    return keys


def _found_email_map() -> dict[str, str]:
    """확인된 메일. 같은 업체는 쉼표로 이어 붙인다."""
    out: dict[str, list[str]] = {}
    if not os.path.isfile(MR_FOUND_EMAIL_FILE):
        return {}
    try:
        df = pd.read_csv(MR_FOUND_EMAIL_FILE, encoding="utf-8-sig")
    except Exception:
        return {}
    if "업체명" not in df.columns or "메일주소" not in df.columns:
        return {}
    for _, row in df.iterrows():
        k = _company_key(row.get("업체명"))
        mail = _s(row.get("메일주소"))
        if len(k) < 2 or not mail or "@" not in mail:
            continue
        bucket = out.setdefault(k, [])
        if mail.casefold() not in {x.casefold() for x in bucket}:
            bucket.append(mail)
    return {k: ", ".join(v) for k, v in out.items()}


def _emails_in_text(text: str) -> list[str]:
    found: list[str] = []
    for mail in _MR_EMAIL_RE.findall(_s(text)):
        if mail.casefold() not in {x.casefold() for x in found}:
            found.append(mail)
    return found


def enrich_market_research_contacts(df: pd.DataFrame) -> pd.DataFrame:
    """메일주소 칸을 채우고, 대시보드 거래처와 같은 시장조사 행의 대분류를 거래처로 바꾼다."""
    if df is None or getattr(df, "empty", True):
        out = df.copy() if isinstance(df, pd.DataFrame) else pd.DataFrame()
        if "메일주소" not in out.columns:
            out["메일주소"] = ""
        return out
    out = df.copy()
    if "메일주소" not in out.columns:
        out["메일주소"] = ""
    else:
        out["메일주소"] = out["메일주소"].fillna("").astype(str)
    email_map = _found_email_map()
    cust_keys = _dashboard_customer_keys()
    names = out["업체명"].map(_s) if "업체명" in out.columns else pd.Series([""] * len(out))
    keys = names.map(_company_key)
    notes = (
        out["비고"].map(_s) if "비고" in out.columns else pd.Series([""] * len(out))
    )
    contacts = (
        out["연락처"].map(_s) if "연락처" in out.columns else pd.Series([""] * len(out))
    )
    owners = (
        out["담당자"].map(_s) if "담당자" in out.columns else pd.Series([""] * len(out))
    )
    cats = (
        out["대분류"].map(_s) if "대분류" in out.columns else pd.Series(["시장조사"] * len(out))
    )
    mails: list[str] = []
    new_cats: list[str] = []
    for i in range(len(out)):
        existing = _s(out["메일주소"].iloc[i])
        parts = _emails_in_text(existing)
        mapped = email_map.get(keys.iloc[i], "")
        for mail in _emails_in_text(mapped):
            if mail.casefold() not in {x.casefold() for x in parts}:
                parts.append(mail)
        for blob in (notes.iloc[i], contacts.iloc[i], owners.iloc[i]):
            for mail in _emails_in_text(blob):
                if mail.casefold() not in {x.casefold() for x in parts}:
                    parts.append(mail)
        mails.append(", ".join(parts))
        cat = cats.iloc[i] or "시장조사"
        if cat == "시장조사" and keys.iloc[i] in cust_keys:
            cat = "거래처"
        new_cats.append(cat)
    out["메일주소"] = mails
    if "대분류" in out.columns:
        out["대분류"] = new_cats
    if "_search" in out.columns:
        out["_search"] = (
            out["대분류"].astype(str)
            + " "
            + out.get("업체명", pd.Series([""] * len(out))).astype(str)
            + " "
            + out.get("주소", pd.Series([""] * len(out))).astype(str)
            + " "
            + out.get("업종", pd.Series([""] * len(out))).astype(str)
            + " "
            + out.get("사용가스", pd.Series([""] * len(out))).astype(str)
            + " "
            + out.get("공급사", pd.Series([""] * len(out))).astype(str)
            + " "
            + out.get("담당자", pd.Series([""] * len(out))).astype(str)
            + " "
            + out.get("연락처", pd.Series([""] * len(out))).astype(str)
            + " "
            + out["메일주소"].astype(str)
            + " "
            + out.get("비고", pd.Series([""] * len(out))).astype(str)
            + " "
            + out.get("출처", pd.Series([""] * len(out))).astype(str)
            + " "
            + out.get("산업단지", pd.Series([""] * len(out))).astype(str)
            + " "
            + out.get("조사일", pd.Series([""] * len(out))).astype(str)
        ).str.casefold()
    return out


def _merge_unique_text(values, *, sep: str = " · ", max_parts: int = 12) -> str:
    seen: set[str] = set()
    parts: list[str] = []
    for v in values:
        s = _s(v)
        if not s:
            continue
        for piece in re.split(r"\s*[|/·;；]\s*", s):
            piece = piece.strip()
            if not piece:
                continue
            key = piece.casefold()
            if key in seen:
                continue
            seen.add(key)
            parts.append(piece)
            if len(parts) >= max_parts:
                break
        if len(parts) >= max_parts:
            break
    return sep.join(parts)


def _best_text(values) -> str:
    """가장 길고 알찬 값 하나."""
    best = ""
    for v in values:
        s = _s(v)
        if len(s) > len(best):
            best = s
    return best


def _best_region(values) -> str:
    ranked = []
    for v in values:
        s = _s(v) or "미분류"
        ranked.append(s)
    for s in ranked:
        if s and s != "미분류":
            return s
    return ranked[0] if ranked else "미분류"


def _best_complex(values) -> str:
    """병합 시 산업단지 — 미분류가 아닌 값 중 가장 긴(공식명에 가까운) 것."""
    ranked = []
    for v in values:
        s = _s(v)
        if s and s != "미분류":
            ranked.append(s)
    if not ranked:
        return "미분류"
    return max(ranked, key=len)


def _normalize_survey_date(v) -> str:
    """시장조사일 → YYYY-MM-DD. 없거나 잘못된 값은 빈 문자열."""
    if v is None or v == "":
        return ""
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if hasattr(v, "to_pydatetime"):
        try:
            return v.to_pydatetime().date().isoformat()
        except Exception:
            pass
    s = _s(v)
    if not s:
        return ""
    m = re.match(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)
    if not m:
        return ""
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
    except ValueError:
        return ""


def _entry_survey_date(entry: dict) -> str:
    """직접입력 조사일. 없으면 저장시각의 날짜."""
    if not isinstance(entry, dict):
        return ""
    return _normalize_survey_date(entry.get("조사일")) or _normalize_survey_date(
        entry.get("saved_at")
    )


def _best_survey_date(values) -> str:
    """병합 시 가장 최근 조사일."""
    best = ""
    for v in values:
        s = _normalize_survey_date(v)
        if s and s > best:
            best = s
    return best


def merge_duplicate_rows(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """같은 업체키 행을 1건으로 병합. (병합 DF, 제거된 중복 건수).

    단일 행 그룹은 벡터로 통과시키고, 중복 키만 Python 병합한다.
    """
    if df.empty:
        return df, 0
    work = df.copy()
    if "산업단지" not in work.columns:
        work["산업단지"] = "미분류"
    work["업체키"] = work["업체명"].map(_company_key)
    work = work[work["업체키"].astype(str).str.len() >= 2]
    before = len(work)
    if before == 0:
        return work.reset_index(drop=True), 0
    vc = work["업체키"].value_counts(sort=False)
    dup_keys = set(vc[vc > 1].index)
    singles = work[~work["업체키"].isin(dup_keys)].copy()
    singles["병합건수"] = 1
    if not dup_keys:
        return singles.reset_index(drop=True), 0
    groups = []
    for key, g in work[work["업체키"].isin(dup_keys)].groupby("업체키", sort=False):
        groups.append(
            {
                "업체키": key,
                "업체명": _best_text(g["업체명"]),
                "지역": _best_region(g["지역"]),
                "산업단지": _best_complex(g["산업단지"]),
                "주소": _best_text(g["주소"]),
                "업종": _merge_unique_text(g["업종"], max_parts=6),
                "사용가스": _merge_unique_text(g["사용가스"], max_parts=8),
                "공급사": _merge_unique_text(g["공급사"], max_parts=8),
                "담당자": _merge_unique_text(g["담당자"], max_parts=6),
                "연락처": _merge_unique_text(g["연락처"], max_parts=6),
                "비고": _merge_unique_text(g["비고"], max_parts=10),
                "출처": _merge_unique_text(g["출처"], max_parts=8),
                "파일": _merge_unique_text(g["파일"], max_parts=6),
                "시트": _merge_unique_text(g["시트"], max_parts=8),
                "조사일": _best_survey_date(g["조사일"]) if "조사일" in g.columns else "",
                "병합건수": int(len(g)),
            }
        )
    out = pd.concat([singles, pd.DataFrame(groups)], ignore_index=True, sort=False)
    removed = before - len(out)
    return out.reset_index(drop=True), removed


def _norm_header(v) -> str:
    t = _s(v)
    t = t.replace(" ", "").replace("\u3000", "")
    return t


def infer_region(*texts: str, sheet_hint: str = "") -> str:
    blob = " ".join([sheet_hint, *[t for t in texts if t]])
    if not blob.strip():
        return "미분류"
    for pat, name in _REGION_RULES:
        if pat.search(blob):
            return name
    return "미분류"


def infer_complex(*texts: str, explicit: str = "") -> str:
    """주소·비고·시트·공장등록 산업단지명으로 단지 추정."""
    ex = _s(explicit)
    if ex and ex not in {"-", "없음", "해당없음", "해당 없음"}:
        # 등록 DB 값이 이미 공식명이면 그대로
        return ex
    blob = " ".join(t for t in texts if t)
    if not blob.strip():
        return "미분류"
    for pat, name in _COMPLEX_RULES:
        if pat.search(blob):
            return name
    # 「○○산단로/길」 형태만 있으면 토큰으로 표기 (검색·필터용)
    m = _COMPLEX_ADDR_TOKEN.search(blob)
    if m:
        token = m.group(1).strip()
        if token and token not in {"일반", "지방", "국가", "도시", "첨단"}:
            return f"{token}산업단지"
    return "미분류"


def _complex_choices() -> list[str]:
    seen: list[str] = []
    for _, name in _COMPLEX_RULES:
        if name not in seen:
            seen.append(name)
    return seen


def _ms_default(prev, options: list[str]) -> list[str]:
    """Multiselect default는 options 부분집합이어야 Streamlit 오류가 안 남."""
    opts = set(options or [])
    return [x for x in (prev or []) if x in opts]


def _mr_is_cloud() -> bool:
    """Streamlit Community Cloud — Drive 로컬 동기화 생략."""
    try:
        env = (os.environ.get("STREAMLIT_RUNTIME_ENVIRONMENT") or "").strip().lower()
        if env == "cloud":
            return True
        return os.path.abspath(os.getcwd()).startswith("/mount/src")
    except Exception:
        return False


def _build_area_complex_lookup_from_records(fac: list[dict]) -> dict[str, str]:
    """공장등록 레코드 → 읍면동/리 산업단지 맵 (엑셀 재파싱 없음)."""
    from collections import Counter, defaultdict

    votes: dict[str, Counter] = defaultdict(Counter)
    for r in fac:
        cx = _s(r.get("산업단지"))
        if not cx or cx == "미분류":
            continue
        addr = _s(r.get("주소"))
        mm = _COMPLEX_AREA_ADDR.search(addr)
        if not mm:
            continue
        dong, ri = mm.group(1), mm.group(2) or ""
        if ri:
            votes[f"{dong}|{ri}"][cx] += 1
        votes[dong][cx] += 1
    out: dict[str, str] = {}
    for key, c in votes.items():
        top, n = c.most_common(1)[0]
        tot = sum(c.values())
        if "|" in key:
            ok = n >= 8 and n / tot >= 0.8
        else:
            ok = n >= 80 and n / tot >= 0.9
        if ok:
            out[key] = top
    return out


@st.cache_data(show_spinner=False, ttl=600)
def _area_complex_lookup(_cache_sig: str) -> dict[str, str]:
    """공장등록 주소(읍면동·리) → 산업단지 고신뢰 맵."""
    root = ensure_market_research_cache()
    fac: list[dict] = []
    for p in _list_xlsx(root):
        nfc = unicodedata.normalize("NFC", p.name)
        if "화성" in nfc and "공장" in nfc:
            fac = _parse_factory_registry(p)
            break
    return _build_area_complex_lookup_from_records(fac)


def _complex_from_area(addr: str, lookup: dict[str, str]) -> str:
    if not addr or not lookup:
        return ""
    mm = _COMPLEX_AREA_ADDR.search(addr)
    if not mm:
        return ""
    dong, ri = mm.group(1), mm.group(2) or ""
    if ri:
        hit = lookup.get(f"{dong}|{ri}")
        if hit:
            return hit
    return lookup.get(dong, "")


def enrich_unclassified_complexes(
    df: pd.DataFrame, lookup: dict[str, str]
) -> tuple[pd.DataFrame, int]:
    """미분류 행을 주소 읍면동/리 맵으로 재분류. (변경 DF, 재분류 건수)."""
    if df.empty or "산업단지" not in df.columns or not lookup:
        return df, 0
    out = df.copy()
    n = 0
    for i in out.index:
        if _s(out.at[i, "산업단지"]) not in {"", "미분류"}:
            continue
        cx = _complex_from_area(_s(out.at[i, "주소"]), lookup)
        if not cx:
            # 지역+주소 텍스트로 한 번 더
            cx2 = infer_complex(
                _s(out.at[i, "주소"]),
                _s(out.at[i, "지역"]),
                _s(out.at[i, "업체명"]),
                _s(out.at[i, "비고"]),
            )
            if cx2 != "미분류":
                cx = cx2
        if cx and cx != "미분류":
            out.at[i, "산업단지"] = cx
            n += 1
    return out, n


def _find_header_row(rows: list[tuple], keywords: list[str], scan: int = 12) -> int | None:
    keys = [k.replace(" ", "") for k in keywords]
    for i, row in enumerate(rows[:scan]):
        cells = [_norm_header(c) for c in row]
        hit = sum(1 for k in keys if any(k in c for c in cells if c))
        if hit >= max(2, min(3, len(keys) // 2 + 1)):
            return i
    return None


def _row_dict(header: list[str], row: tuple) -> dict[str, str]:
    out: dict[str, str] = {}
    for i, h in enumerate(header):
        if not h:
            continue
        val = _s(row[i]) if i < len(row) else ""
        if h in out and out[h] and val:
            out[h] = f"{out[h]} / {val}"
        elif h not in out or not out[h]:
            out[h] = val
    return out


def _pick(d: dict[str, str], *cands: str) -> str:
    for c in cands:
        c2 = c.replace(" ", "")
        for k, v in d.items():
            kn = k.replace(" ", "")
            if c2 == kn or c2 in kn or kn in c2:
                if v:
                    return v
    return ""


def ensure_market_research_cache(*, force: bool = False) -> str:
    """Drive 원본이 있으면 캐시로 동기화. 프로세스·세션당 1회만 시도."""
    global _MR_DRIVE_SYNCED
    os.makedirs(MR_CACHE_DIR, exist_ok=True)
    if not force:
        try:
            if _MR_DRIVE_SYNCED or st.session_state.get("_mr_cache_synced"):
                return MR_CACHE_DIR
        except Exception:
            if _MR_DRIVE_SYNCED:
                return MR_CACHE_DIR
    if _mr_is_cloud():
        try:
            st.session_state["_mr_cache_synced"] = True
        except Exception:
            pass
        _MR_DRIVE_SYNCED = True
        return MR_CACHE_DIR
    for cand in MR_DRIVE_CANDIDATES:
        if cand and os.path.isdir(cand):
            try:
                for root, _dirs, files in os.walk(cand):
                    rel = os.path.relpath(root, cand)
                    dest_root = (
                        MR_CACHE_DIR if rel == "." else os.path.join(MR_CACHE_DIR, rel)
                    )
                    os.makedirs(dest_root, exist_ok=True)
                    for name in files:
                        if name.startswith("~$") or name.startswith("."):
                            continue
                        if not name.lower().endswith((".xlsx", ".xls", ".csv")):
                            continue
                        src = os.path.join(root, name)
                        dst = os.path.join(dest_root, name)
                        try:
                            if (not os.path.exists(dst)) or (
                                os.path.getmtime(src) > os.path.getmtime(dst) + 1
                            ):
                                shutil.copy2(src, dst)
                        except Exception:
                            pass
                try:
                    st.session_state["_mr_cache_synced"] = True
                except Exception:
                    pass
                _MR_DRIVE_SYNCED = True
                return MR_CACHE_DIR
            except Exception:
                continue
    try:
        st.session_state["_mr_cache_synced"] = True
    except Exception:
        pass
    _MR_DRIVE_SYNCED = True
    return MR_CACHE_DIR


def _manual_entries_path() -> str:
    os.makedirs(MR_CACHE_DIR, exist_ok=True)
    return MR_MANUAL_FILE


def load_manual_entries() -> list[dict]:
    path = _manual_entries_path()
    if not os.path.exists(path):
        return []
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list):
            return [x for x in data if isinstance(x, dict)]
    except Exception:
        return []
    return []


def save_manual_entries(entries: list[dict]) -> None:
    path = _manual_entries_path()
    with open(path, "w", encoding="utf-8") as f:
        json.dump(entries, f, ensure_ascii=False, indent=2)
    for cand in MR_DRIVE_CANDIDATES:
        if cand and os.path.isdir(cand):
            try:
                shutil.copy2(path, os.path.join(cand, "직접입력_시장조사.json"))
            except Exception:
                pass
            break


def _hp_gas_kind(raw) -> str:
    s = _s(raw)
    if s in {"충전소", "산업용용기충전", "산업용 용기충전"}:
        return "충전소"
    if s in {"판매점", "판매", "대리점"}:
        return "판매점"
    if "충전" in s:
        return "충전소"
    if "판매" in s or "대리" in s:
        return "판매점"
    return ""


def load_hp_gas_directory_records() -> list[dict]:
    """행정안전부 고압가스 인허가 — 산업용 용기충전소·판매점."""
    path = MR_HP_GAS_FILE
    if not os.path.isfile(path):
        return []
    try:
        df = pd.read_csv(path, encoding="utf-8-sig")
    except Exception:
        try:
            df = pd.read_csv(path, encoding="utf-8")
        except Exception:
            return []
    if df is None or df.empty:
        return []
    records: list[dict] = []
    for _, r in df.iterrows():
        name = _s(r.get("사업장명"))
        if len(name) < 2:
            continue
        kind = _hp_gas_kind(r.get("대분류") or r.get("구분"))
        if kind not in MR_DIRECTORY_CATS:
            continue
        road = _s(r.get("도로명주소"))
        lot = _s(r.get("지번주소"))
        addr = road or lot
        sido = _s(r.get("시도"))
        sigungu = _s(r.get("시군구"))
        note_bits = []
        for k in ("업태", "제조구분", "영업상태", "인허가일자"):
            v = _s(r.get(k))
            if v:
                note_bits.append(f"{k} {v}")
        rec = _attach_complex(
            {
                "출처": "고압가스인허가",
                "파일": Path(path).name,
                "시트": kind,
                "지역": infer_region(sido, sigungu, addr, name) or "미분류",
                "업체명": name,
                "주소": addr,
                "업종": _s(r.get("업태")) or kind,
                "사용가스": "",
                "공급사": "",
                "담당자": "",
                "연락처": "",
                "비고": " · ".join(note_bits),
                "산업단지": "",
                "조사일": "",
                "대분류": kind,
                "병합건수": 1,
            }
        )
        records.append(rec)
    return records


def _hp_gas_vehicle_name(name: str) -> bool:
    text = str(name or "").upper()
    return any(word.upper() in text for word in _HP_GAS_VEHICLE)


def _hp_gas_industrial_name(name: str) -> bool:
    text = str(name or "")
    return any(word in text for word in _HP_GAS_INDUSTRIAL)


def _hp_gas_split_addr(addr: str) -> tuple[str, str]:
    text = str(addr or "").strip()
    sido = ""
    for name in _HP_GAS_SIDO:
        if text.startswith(name):
            sido = name
            break
    rest = text[len(sido) :].strip() if sido else text
    sigungu = rest.split()[0] if rest else ""
    if sigungu and not sigungu.endswith(("시", "군", "구")):
        sigungu = ""
    return sido, sigungu


def _hp_tm5174_to_wgs84(x, y) -> tuple[float | None, float | None]:
    """행정 좌표(Bessel 중부원점, EPSG:5174)를 위도·경도로 바꾼다."""
    try:
        east = float(x)
        north = float(y)
    except (TypeError, ValueError):
        return None, None
    if not (math.isfinite(east) and math.isfinite(north)):
        return None, None
    if east < 1000 or north < 1000:
        return None, None
    a = 6377397.155
    f = 1 / 299.1528128
    b = a * (1 - f)
    e2 = (a * a - b * b) / (a * a)
    ep2 = e2 / (1 - e2)
    lat0 = math.radians(38)
    lon0 = math.radians(127.0028902777778)

    def meridional(phi: float) -> float:
        return a * (
            (1 - e2 / 4 - 3 * e2 * e2 / 64 - 5 * e2 ** 3 / 256) * phi
            - (3 * e2 / 8 + 3 * e2 * e2 / 32 + 45 * e2 ** 3 / 1024) * math.sin(2 * phi)
            + (15 * e2 * e2 / 256 + 45 * e2 ** 3 / 1024) * math.sin(4 * phi)
            - (35 * e2 ** 3 / 3072) * math.sin(6 * phi)
        )

    arc = meridional(lat0) + (north - 500000.0)
    mu = arc / (a * (1 - e2 / 4 - 3 * e2 * e2 / 64 - 5 * e2 ** 3 / 256))
    e1 = (1 - math.sqrt(1 - e2)) / (1 + math.sqrt(1 - e2))
    phi1 = (
        mu
        + (3 * e1 / 2 - 27 * e1 ** 3 / 32) * math.sin(2 * mu)
        + (21 * e1 * e1 / 16 - 55 * e1 ** 4 / 32) * math.sin(4 * mu)
        + (151 * e1 ** 3 / 96) * math.sin(6 * mu)
        + (1097 * e1 ** 4 / 512) * math.sin(8 * mu)
    )
    n1 = a / math.sqrt(1 - e2 * math.sin(phi1) ** 2)
    t1 = math.tan(phi1) ** 2
    c1 = ep2 * math.cos(phi1) ** 2
    r1 = a * (1 - e2) / (1 - e2 * math.sin(phi1) ** 2) ** 1.5
    d = (east - 200000.0) / n1
    lat = phi1 - (n1 * math.tan(phi1) / r1) * (
        d * d / 2
        - (5 + 3 * t1 + 10 * c1 - 4 * c1 * c1 - 9 * ep2) * d ** 4 / 24
        + (61 + 90 * t1 + 298 * c1 + 45 * t1 * t1 - 252 * ep2 - 3 * c1 * c1) * d ** 6 / 720
    )
    lon = lon0 + (
        d
        - (1 + 2 * t1 + c1) * d ** 3 / 6
        + (5 - 2 * c1 + 28 * t1 - 3 * c1 * c1 + 8 * ep2 + 24 * t1 * t1) * d ** 5 / 120
    ) / math.cos(phi1)
    dx, dy, dz = -145.907, 505.034, 685.756
    rx, ry, rz = [v * math.pi / 180 / 3600 for v in (-1.162, 2.347, 1.592)]
    scale = 1 + 6.342e-6
    sl, cl = math.sin(lat), math.cos(lat)
    n0 = a / math.sqrt(1 - e2 * sl * sl)
    ex = n0 * cl * math.cos(lon)
    ey = n0 * cl * math.sin(lon)
    ez = n0 * (1 - e2) * sl
    x2 = dx + scale * (ex - rz * ey + ry * ez)
    y2 = dy + scale * (rz * ex + ey - rx * ez)
    z2 = dz + scale * (-ry * ex + rx * ey + ez)
    a2 = 6378137.0
    f2 = 1 / 298.257223563
    e22 = f2 * (2 - f2)
    p = math.hypot(x2, y2)
    lon2 = math.atan2(y2, x2)
    lat2 = math.atan2(z2, p * (1 - e22))
    h = 0.0
    for _ in range(6):
        n2 = a2 / math.sqrt(1 - e22 * math.sin(lat2) ** 2)
        h = p / math.cos(lat2) - n2
        lat2 = math.atan2(z2, p * (1 - e22 * n2 / (n2 + h)))
    lat_d, lon_d = math.degrees(lat2), math.degrees(lon2)
    if not (33.0 <= lat_d <= 39.6 and 124.0 <= lon_d <= 132.2):
        return None, None
    return lat_d, lon_d


def _hp_gas_directory_from_source(raw: bytes) -> pd.DataFrame:
    """전국 고압가스업 CSV에서 영업중 산업용 충전소·판매점만 남긴다."""
    if not raw or raw.lstrip()[:1] == b"<":
        raise ValueError("고압가스업 원본 파일을 받지 못했습니다.")
    frame = None
    for enc in ("cp949", "utf-8-sig", "utf-8"):
        try:
            frame = pd.read_csv(io.BytesIO(raw), encoding=enc)
            break
        except Exception:
            frame = None
    if frame is None or frame.empty:
        raise ValueError("고압가스업 원본을 읽지 못했습니다.")
    cols = {str(c).strip(): c for c in frame.columns}
    def col(*names):
        for name in names:
            if name in cols:
                return cols[name]
        return None
    name_c = col("사업장명")
    status_c = col("상세영업상태명", "영업상태명", "영업상태")
    biz_c = col("업태구분명", "업태")
    make_c = col("제조구분명", "제조구분")
    road_c = col("도로명주소")
    lot_c = col("지번주소")
    date_c = col("인허가일자")
    x_c = col("좌표정보(X)", "위도")
    y_c = col("좌표정보(Y)", "경도")
    if not name_c or not status_c:
        raise ValueError("고압가스업 원본 열이 바뀌었습니다.")
    rows = []
    seen = set()
    for _, r in frame.iterrows():
        status = _s(r.get(status_c))
        if status not in {"영업중", "영업/정상"}:
            continue
        name = _s(r.get(name_c))
        if len(name) < 2 or _hp_gas_vehicle_name(name):
            continue
        biz = _s(r.get(biz_c)) if biz_c else ""
        make = _s(r.get(make_c)) if make_c else ""
        if make == "충전" and _hp_gas_industrial_name(name):
            kind = "충전소"
        elif biz == "판매":
            kind = "판매점"
        else:
            continue
        road = _s(r.get(road_c)) if road_c else ""
        lot = _s(r.get(lot_c)) if lot_c else ""
        key = (name, road, lot)
        if key in seen:
            continue
        seen.add(key)
        sido, sigungu = _hp_gas_split_addr(road or lot)
        lat, lon = (None, None)
        if x_c and y_c and x_c != "위도":
            lat, lon = _hp_tm5174_to_wgs84(r.get(x_c), r.get(y_c))
        elif x_c == "위도" and y_c == "경도":
            try:
                lat, lon = float(r.get(x_c)), float(r.get(y_c))
            except (TypeError, ValueError):
                lat, lon = None, None
        rows.append(
            {
                "대분류": kind,
                "사업장명": name,
                "도로명주소": road,
                "지번주소": lot,
                "시도": sido,
                "시군구": sigungu,
                "업태": biz,
                "제조구분": make,
                "영업상태": "영업중",
                "인허가일자": _s(r.get(date_c)) if date_c else "",
                "위도": "" if lat is None else round(float(lat), 6),
                "경도": "" if lon is None else round(float(lon), 6),
            }
        )
    out = pd.DataFrame(rows)
    if out.empty:
        return out
    out["_ord"] = out["대분류"].map({"충전소": 0, "판매점": 1}).fillna(2)
    out = out.sort_values(["_ord", "사업장명"], kind="mergesort").drop(columns=["_ord"])
    return out.reset_index(drop=True)


def _hp_gas_ssl_context():
    import ssl

    try:
        import certifi

        return ssl.create_default_context(cafile=certifi.where())
    except Exception:
        return ssl.create_default_context()


def _hp_gas_fetch_source(timeout: int = 60) -> bytes:
    """지방행정 인허가 파일. 안내 페이지 쿠키를 받은 뒤 전국 CSV를 받는다."""
    jar = http.cookiejar.CookieJar()
    opener = urllib.request.build_opener(
        urllib.request.HTTPSHandler(context=_hp_gas_ssl_context()),
        urllib.request.HTTPCookieProcessor(jar),
    )
    headers = {
        "User-Agent": "Mozilla/5.0",
        "Referer": MR_HP_GAS_INFO_URL,
    }
    opener.open(urllib.request.Request(MR_HP_GAS_INFO_URL, headers=headers), timeout=timeout).read(64)
    with opener.open(
        urllib.request.Request(MR_HP_GAS_DOWNLOAD_URL, headers=headers), timeout=timeout
    ) as resp:
        return resp.read()


def refresh_hp_gas_directory(fetch=None) -> dict:
    """충전소·판매점 목록을 공공 원본으로 다시 쓴다."""
    raw = (fetch or _hp_gas_fetch_source)()
    frame = _hp_gas_directory_from_source(raw)
    if frame.empty:
        raise ValueError("영업중인 충전소·판매점이 없습니다. 기존 목록은 그대로 둡니다.")
    os.makedirs(MR_CACHE_DIR, exist_ok=True)
    tmp = MR_HP_GAS_FILE + ".tmp"
    frame.to_csv(tmp, index=False, encoding="utf-8-sig")
    os.replace(tmp, MR_HP_GAS_FILE)
    info = {
        "updated_at": datetime.now().astimezone().strftime("%Y-%m-%d %H:%M"),
        "충전소": int((frame["대분류"] == "충전소").sum()),
        "판매점": int((frame["대분류"] == "판매점").sum()),
        "전체": int(len(frame)),
    }
    with open(MR_HP_GAS_META, "w", encoding="utf-8") as f:
        json.dump(info, f, ensure_ascii=False, indent=2)
    return info


def _hp_gas_meta() -> dict:
    if not os.path.isfile(MR_HP_GAS_META):
        return {}
    try:
        with open(MR_HP_GAS_META, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _attach_complex(rec: dict, *, explicit: str = "") -> dict:
    """레코드에 산업단지 필드 보정."""
    ex = _s(explicit) or _s(rec.get("산업단지"))
    rec["산업단지"] = infer_complex(
        rec.get("주소", ""),
        rec.get("업체명", ""),
        rec.get("비고", ""),
        rec.get("시트", ""),
        explicit=ex,
    )
    return rec


def _manual_to_record(entry: dict) -> dict:
    name = _s(entry.get("업체명"))
    addr = _s(entry.get("주소"))
    region = _s(entry.get("지역")) or infer_region(addr, name)
    note = _s(entry.get("비고"))
    park = _s(entry.get("산업단지"))
    return _attach_complex(
        {
            "출처": MR_MANUAL_SOURCE,
            "파일": "manual_entries.json",
            "시트": "직접입력",
            "지역": region or "미분류",
            "업체명": name,
            "주소": addr,
            "업종": _s(entry.get("업종")),
            "사용가스": _s(entry.get("사용가스")),
            "공급사": _s(entry.get("공급사")),
            "담당자": _s(entry.get("담당자")),
            "연락처": _s(entry.get("연락처")),
            "비고": note,
            "산업단지": park,
            "조사일": _entry_survey_date(entry),
        },
        explicit=park,
    )


def add_manual_entry(fields: dict) -> dict:
    name = _s(fields.get("업체명"))
    if len(name) < 2:
        raise ValueError("업체명을 2글자 이상 입력하세요.")
    entry = {
        "id": uuid.uuid4().hex[:12],
        "saved_at": datetime.now(timezone.utc)
        .astimezone()
        .strftime("%Y-%m-%d %H:%M:%S"),
        "업체명": name,
        "지역": _s(fields.get("지역")),
        "산업단지": _s(fields.get("산업단지")),
        "주소": _s(fields.get("주소")),
        "업종": _s(fields.get("업종")),
        "사용가스": _s(fields.get("사용가스")),
        "공급사": _s(fields.get("공급사")),
        "담당자": _s(fields.get("담당자")),
        "연락처": _s(fields.get("연락처")),
        "비고": _s(fields.get("비고")),
        "조사일": _normalize_survey_date(fields.get("조사일")) or date.today().isoformat(),
    }
    if not entry["지역"]:
        entry["지역"] = infer_region(entry["주소"], entry["업체명"])
    if not entry["산업단지"]:
        entry["산업단지"] = infer_complex(
            entry["주소"], entry["업체명"], entry["비고"]
        )
        if entry["산업단지"] == "미분류":
            entry["산업단지"] = ""
    entries = load_manual_entries()
    entries.insert(0, entry)
    save_manual_entries(entries)
    return entry


def delete_manual_entry(entry_id: str) -> bool:
    entries = load_manual_entries()
    n0 = len(entries)
    entries = [e for e in entries if str(e.get("id")) != str(entry_id)]
    if len(entries) == n0:
        return False
    save_manual_entries(entries)
    return True


def _invalidate_mr_loaded() -> None:
    for clear_fn in (
        load_market_research_frame,
        _cached_mr_cascade_index,
        _cached_mr_tab_bundle,
        _cached_cache_signature,
        _area_complex_lookup,
    ):
        try:
            clear_fn.clear()
        except Exception:
            pass
    for p in (MR_FRAME_PKL, MR_FRAME_SIG, MR_FRAME_PKL + ".tmp", MR_BUNDLE_PKL, MR_BUNDLE_SIG, MR_BUNDLE_PKL + ".tmp"):
        try:
            if os.path.exists(p):
                os.remove(p)
        except Exception:
            pass
    for k in (
        "_mr_data_warm",
        "_mr_data_sig",
        "_mr_df",
        "_mr_raw_n",
        "_mr_removed_n",
        "_mr_cascade",
        "_mr_ipad_bundle",
        "_mr_session_bundle",
    ):
        st.session_state.pop(k, None)


def _region_choices() -> list[str]:
    names: list[str] = []
    seen: set[str] = set()
    for _pat, name in _REGION_RULES:
        if name not in seen and name != "경기기타":
            seen.add(name)
            names.append(name)
    names.append("미분류")
    return names


def _list_xlsx(root: str) -> list[Path]:
    out: list[Path] = []
    p = Path(root)
    if not p.is_dir():
        return out
    for f in sorted(p.rglob("*.xlsx")):
        if f.name.startswith("~$"):
            continue
        if "고압가스" in f.name:
            continue
        out.append(f)
    return out


def _load_upload_manifest() -> list[dict]:
    if not os.path.exists(MR_UPLOAD_MANIFEST):
        return []
    try:
        with open(MR_UPLOAD_MANIFEST, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list):
            return [x for x in data if isinstance(x, dict)]
    except Exception:
        return []
    return []


def _save_upload_manifest(entries: list[dict]) -> None:
    os.makedirs(MR_UPLOAD_DIR, exist_ok=True)
    with open(MR_UPLOAD_MANIFEST, "w", encoding="utf-8") as f:
        json.dump(entries, f, ensure_ascii=False, indent=2)


def _guess_parse_kind(filename: str) -> str:
    nfc = unicodedata.normalize("NFC", filename or "")
    n = nfc.lower()
    if "lco2" in n or "경쟁사" in nfc:
        return "LCO2경쟁사"
    if "시장조사 (67)" in nfc or nfc.startswith("시장조사 (67)"):
        return "지역시장조사"
    if "화성" in nfc and "공장" in nfc:
        return "화성공장등록"
    if "김진혁" in nfc:
        return "방문조사"
    if "mail" in n or "시장조사ㅡ" in nfc or "시장조사-" in nfc:
        return "방문조사"
    if "서진" in nfc:
        return "서진산업가스"
    return "자동"


def _parse_by_kind(path: Path, kind: str) -> list[dict]:
    """업로드·기존 파일을 종류별로 파싱."""
    k = (kind or "자동").strip()
    if k == "자동":
        k = _guess_parse_kind(path.name)
        if k == "자동":
            # 양식 추정: 지역조사 → 방문조사 순
            rec = _parse_region_survey(path)
            if rec:
                return rec
            return _parse_visit_notes(path, "업로드조사")
    if k == "LCO2경쟁사":
        return _parse_lco2(path)
    if k == "지역시장조사":
        return _parse_region_survey(path)
    if k in {"방문조사", "방문조사(mail)", "방문조사(김진혁)"}:
        label = "업로드조사" if k == "방문조사" else k
        return _parse_visit_notes(path, label)
    if k == "화성공장등록":
        return _parse_factory_registry(path)
    if k == "서진산업가스":
        return _parse_seojin(path)
    return []


def _safe_upload_filename(original: str) -> str:
    base = unicodedata.normalize("NFC", Path(original or "upload.xlsx").name)
    base = re.sub(r"[^\w.\-가-힣()\[\] ]+", "_", base, flags=re.UNICODE)
    stem = Path(base).stem[:80] or "upload"
    suf = Path(base).suffix.lower()
    if suf not in {".xlsx", ".xls"}:
        suf = ".xlsx"
    stamp = datetime.now().astimezone().strftime("%Y%m%d_%H%M%S")
    return f"{stamp}_{stem}{suf}"


def save_uploaded_excel(file_obj, *, kind: str) -> dict:
    """탭에서 올린 엑셀을 uploads/에 저장하고 manifest에 기록."""
    os.makedirs(MR_UPLOAD_DIR, exist_ok=True)
    original = getattr(file_obj, "name", None) or "upload.xlsx"
    stored = _safe_upload_filename(original)
    dest = os.path.join(MR_UPLOAD_DIR, stored)
    data = file_obj.getbuffer() if hasattr(file_obj, "getbuffer") else file_obj.read()
    with open(dest, "wb") as f:
        f.write(data)
    # Drive에도 복사 (가능하면)
    for cand in MR_DRIVE_CANDIDATES:
        if cand and os.path.isdir(cand):
            try:
                drive_up = os.path.join(cand, "uploads")
                os.makedirs(drive_up, exist_ok=True)
                shutil.copy2(dest, os.path.join(drive_up, stored))
            except Exception:
                pass
            break
    entry = {
        "id": uuid.uuid4().hex[:12],
        "filename": stored,
        "original_name": unicodedata.normalize("NFC", Path(original).name),
        "kind": (kind or "자동").strip() or "자동",
        "uploaded_at": datetime.now(timezone.utc)
        .astimezone()
        .strftime("%Y-%m-%d %H:%M:%S"),
        "size": os.path.getsize(dest),
    }
    man = _load_upload_manifest()
    man.insert(0, entry)
    _save_upload_manifest(man)
    return entry


def delete_uploaded_excel(entry_id: str) -> bool:
    man = _load_upload_manifest()
    hit = None
    for e in man:
        if str(e.get("id")) == str(entry_id):
            hit = e
            break
    if not hit:
        return False
    path = os.path.join(MR_UPLOAD_DIR, hit.get("filename") or "")
    try:
        if os.path.isfile(path):
            os.remove(path)
    except OSError:
        pass
    man = [e for e in man if str(e.get("id")) != str(entry_id)]
    _save_upload_manifest(man)
    return True


def _read_sheet_rows(path: Path, sheet: str, max_rows: int = 20000) -> list[tuple]:
    if load_workbook is None:
        return []
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet not in wb.sheetnames:
            return []
        ws = wb[sheet]
        rows: list[tuple] = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            rows.append(tuple(row))
            if i >= max_rows:
                break
        return rows
    finally:
        wb.close()


def _parse_lco2(path: Path) -> list[dict]:
    if load_workbook is None or not path.exists():
        return []
    wb = load_workbook(path, read_only=True, data_only=True)
    records: list[dict] = []
    try:
        for sn in wb.sheetnames:
            rows = []
            ws = wb[sn]
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                rows.append(tuple(row))
                if i >= 5000:
                    break
            hi = _find_header_row(
                rows, ["상호명", "소재지", "공급사", "위치", "제품명"]
            )
            if hi is None:
                continue
            header = [_norm_header(c) for c in rows[hi]]
            last_region = sn.strip() or "미분류"
            for row in rows[hi + 1 :]:
                d = _row_dict(header, row)
                name = _pick(d, "상호명", "상호", "업체명")
                if not name or len(name) < 2:
                    continue
                loc = _pick(d, "위치", "지역")
                addr = _pick(d, "소재지", "주소")
                if _pick(d, "지역") and len(_pick(d, "지역")) <= 6:
                    last_region = _pick(d, "지역")
                region = infer_region(loc, addr, name, sheet_hint=last_region)
                note = _pick(d, "비고", "대납업체", "월사용량")
                records.append(
                    _attach_complex(
                        {
                            "출처": "LCO2경쟁사",
                            "파일": path.name,
                            "시트": sn.strip(),
                            "지역": region,
                            "업체명": name,
                            "주소": addr or loc,
                            "업종": _pick(d, "고압가스종류", "업종"),
                            "사용가스": _pick(d, "제품명", "사용가스"),
                            "공급사": _pick(d, "공급사", "현공급처"),
                            "담당자": _pick(d, "담당", "담당자"),
                            "연락처": _pick(d, "연락처", "전화"),
                            "비고": note,
                        }
                    )
                )
    finally:
        wb.close()
    return records


def _parse_region_survey(path: Path) -> list[dict]:
    """시장조사 (67).xlsx — 지역 시트별 표준 양식."""
    if load_workbook is None or not path.exists():
        return []
    wb = load_workbook(path, read_only=True, data_only=True)
    records: list[dict] = []
    try:
        for sn in wb.sheetnames:
            rows = []
            ws = wb[sn]
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                rows.append(tuple(row))
                if i >= 5000:
                    break
            hi = _find_header_row(
                rows, ["상호", "위치", "현공급처", "용기보유", "업종"]
            )
            if hi is None:
                # 헤더 없이 데이터만 있는 음성 시트 등
                hi = _find_header_row(rows, ["상호", "위치", "연락처"])
            header = (
                [_norm_header(c) for c in rows[hi]]
                if hi is not None
                else ["NO", "상호", "위치", "연락처", "담당", "업종", "용기보유현황", "현공급처", "비고"]
            )
            start = (hi + 1) if hi is not None else 4
            # 헤더가 약하면 고정 매핑
            if hi is None or not any("상호" in h for h in header):
                for row in rows[start:]:
                    vals = [_s(c) for c in row[:9]]
                    if len(vals) < 3 or not vals[1]:
                        continue
                    if vals[1] in {"상호", "상 호", "NO"}:
                        continue
                    addr = vals[2]
                    region = infer_region(addr, sn, sheet_hint=sn)
                    note = vals[8] if len(vals) > 8 else ""
                    records.append(
                        _attach_complex(
                            {
                                "출처": "지역시장조사",
                                "파일": path.name,
                                "시트": sn,
                                "지역": region,
                                "업체명": vals[1],
                                "주소": addr,
                                "업종": vals[5] if len(vals) > 5 else "",
                                "사용가스": vals[6] if len(vals) > 6 else "",
                                "공급사": vals[7] if len(vals) > 7 else "",
                                "담당자": vals[4] if len(vals) > 4 else "",
                                "연락처": vals[3] if len(vals) > 3 else "",
                                "비고": note,
                            }
                        )
                    )
                continue
            for row in rows[start:]:
                d = _row_dict(header, row)
                name = _pick(d, "상호", "상호명", "업체명")
                if not name or name in {"상호", "상 호"}:
                    continue
                addr = _pick(d, "위치", "주소", "소재지", "지역")
                region = infer_region(addr, sn, sheet_hint=sn)
                note = _pick(d, "비고", "비 고")
                records.append(
                    _attach_complex(
                        {
                            "출처": "지역시장조사",
                            "파일": path.name,
                            "시트": sn,
                            "지역": region,
                            "업체명": name,
                            "주소": addr,
                            "업종": _pick(d, "업종", "생산품목"),
                            "사용가스": _pick(d, "용기보유현황", "사용가스", "용기"),
                            "공급사": _pick(d, "현공급처", "공급처", "공급사"),
                            "담당자": _pick(d, "담당", "담당자"),
                            "연락처": _pick(d, "연락처", "전화", "전화번호"),
                            "비고": note,
                        }
                    )
                )
    finally:
        wb.close()
    return records


def _parse_visit_notes(path: Path, source_label: str) -> list[dict]:
    """김진혁/mail 등 — 시트명≈지역, 업체명·공급처·사용가스."""
    if load_workbook is None or not path.exists():
        return []
    wb = load_workbook(path, read_only=True, data_only=True)
    records: list[dict] = []
    try:
        for sn in wb.sheetnames:
            if _SKIP_SHEET.search(sn):
                continue
            if "통합" in sn and "모든내용" in sn:
                pass  # keep
            rows = []
            ws = wb[sn]
            # 넓은 시트(화성)는 앞 열만
            for i, row in enumerate(ws.iter_rows(values_only=True, max_col=14)):
                rows.append(tuple(row))
                if i >= 8000:
                    break
            hi = _find_header_row(
                rows, ["업체명", "지역", "공급처", "사용가스", "담당자"]
            )
            if hi is None:
                continue
            header = [_norm_header(c) for c in rows[hi]]
            for row in rows[hi + 1 :]:
                d = _row_dict(header, row)
                name = _pick(d, "업체명", "상호", "입체명")
                if not name or len(name) < 2:
                    continue
                if name.endswith("x") and len(name) <= 3:
                    continue
                addr = _pick(d, "지역", "주소", "위치", "회사위치")
                region = infer_region(addr, sn, sheet_hint=sn)
                note = _pick(d, "비고", "특이사항", "세부사항")
                records.append(
                    _attach_complex(
                        {
                            "출처": source_label,
                            "파일": path.name,
                            "시트": sn,
                            "지역": region,
                            "업체명": name.rstrip("x").strip() or name,
                            "주소": addr,
                            "업종": _pick(d, "생산품목", "업종", "종목"),
                            "사용가스": _pick(d, "사용가스", "가스"),
                            "공급사": _pick(d, "공급처", "현공급처", "공급사"),
                            "담당자": _pick(d, "담당자", "담당"),
                            "연락처": "",
                            "비고": note,
                        }
                    )
                )
    finally:
        wb.close()
    return records


def _parse_factory_registry(path: Path) -> list[dict]:
    """화성공장등록검색 — 대규모 공장 DB (샘플/필터용)."""
    if not path.exists():
        return []
    try:
        df = pd.read_excel(path, sheet_name=0, header=0, dtype=str)
    except Exception:
        return []
    cols = {str(c).strip(): c for c in df.columns}
    def col(*names):
        for n in names:
            for k, c in cols.items():
                if n in k.replace(" ", ""):
                    return c
        return None

    c_name = col("회사명")
    c_addr = col("공장주소", "주소")
    c_prod = col("생산품")
    c_ind = col("업종명", "대표업종")
    c_tel = col("전화번호")
    c_park = col("산업단지")
    if c_name is None:
        return []
    records: list[dict] = []
    for _, r in df.iterrows():
        name = _s(r.get(c_name))
        if not name:
            continue
        addr = _s(r.get(c_addr)) if c_addr is not None else ""
        region = infer_region(addr, sheet_hint="화성")
        park = _s(r.get(c_park)) if c_park is not None else ""
        prod = _s(r.get(c_prod)) if c_prod is not None else ""
        records.append(
            _attach_complex(
                {
                    "출처": "화성공장등록",
                    "파일": path.name,
                    "시트": "등록공장",
                    "지역": region if region != "미분류" else "화성",
                    "업체명": name,
                    "주소": addr,
                    "업종": _s(r.get(c_ind)) if c_ind is not None else "",
                    "사용가스": "",
                    "공급사": "",
                    "담당자": "",
                    "연락처": _s(r.get(c_tel)) if c_tel is not None else "",
                    "비고": prod,
                    "산업단지": park,
                },
                explicit=park,
            )
        )
    return records


def _parse_seojin(path: Path) -> list[dict]:
    if load_workbook is None or not path.exists():
        return []
    wb = load_workbook(path, read_only=True, data_only=True)
    records: list[dict] = []
    try:
        for sn in wb.sheetnames:
            if _SKIP_SHEET.search(sn) and "화성" not in sn:
                continue
            rows = []
            ws = wb[sn]
            for i, row in enumerate(ws.iter_rows(values_only=True, max_col=12)):
                rows.append(tuple(row))
                if i >= 3000:
                    break
            hi = _find_header_row(rows, ["입체명", "주소", "담당자", "업체명"])
            if hi is None:
                hi = _find_header_row(rows, ["업체명", "지역", "공급처"])
            if hi is None:
                continue
            header = [_norm_header(c) for c in rows[hi]]
            for row in rows[hi + 1 :]:
                d = _row_dict(header, row)
                name = _pick(d, "입체명", "업체명", "상호")
                if not name:
                    continue
                addr = _pick(d, "주소", "지역", "위치")
                note = _pick(d, "특이사항", "비고")
                records.append(
                    _attach_complex(
                        {
                            "출처": "서진산업가스",
                            "파일": path.name,
                            "시트": sn,
                            "지역": infer_region(addr, sn, sheet_hint=sn),
                            "업체명": name,
                            "주소": addr,
                            "업종": _pick(d, "종목", "업종", "생산품목"),
                            "사용가스": "",
                            "공급사": "서진산업가스",
                            "담당자": _pick(d, "담당자"),
                            "연락처": _pick(d, "전화번호", "연락처"),
                            "비고": note,
                        }
                    )
                )
    finally:
        wb.close()
    return records


def _bundle_disk_load(sig: str):
    if not sig or not os.path.isfile(MR_BUNDLE_PKL) or not os.path.isfile(MR_BUNDLE_SIG):
        return None
    try:
        with open(MR_BUNDLE_SIG, "r", encoding="utf-8") as f:
            if f.read().strip() != sig:
                return None
        with open(MR_BUNDLE_PKL, "rb") as f:
            payload = pickle.load(f)
        if not isinstance(payload, (tuple, list)) or len(payload) != 4:
            return None
        slim, raw_n, removed, cascade = payload
        if not isinstance(slim, pd.DataFrame) or not isinstance(cascade, dict):
            return None
        return slim, int(raw_n), int(removed), cascade
    except Exception:
        return None


def _bundle_disk_save(
    sig: str, slim: pd.DataFrame, raw_n: int, removed: int, cascade: dict
) -> None:
    if not sig:
        return
    try:
        os.makedirs(MR_CACHE_DIR, exist_ok=True)
        tmp = MR_BUNDLE_PKL + ".tmp"
        with open(tmp, "wb") as f:
            pickle.dump((slim, int(raw_n), int(removed), cascade), f, protocol=4)
        os.replace(tmp, MR_BUNDLE_PKL)
        with open(MR_BUNDLE_SIG, "w", encoding="utf-8") as f:
            f.write(sig)
    except Exception:
        try:
            if os.path.exists(MR_BUNDLE_PKL + ".tmp"):
                os.remove(MR_BUNDLE_PKL + ".tmp")
        except Exception:
            pass


def _frame_disk_load(sig: str):
    if not sig or not os.path.isfile(MR_FRAME_PKL) or not os.path.isfile(MR_FRAME_SIG):
        return None
    try:
        with open(MR_FRAME_SIG, "r", encoding="utf-8") as f:
            if f.read().strip() != sig:
                return None
        with open(MR_FRAME_PKL, "rb") as f:
            payload = pickle.load(f)
        if not isinstance(payload, (tuple, list)) or len(payload) != 3:
            return None
        df, raw_n, removed = payload
        if not isinstance(df, pd.DataFrame):
            return None
        return df, int(raw_n), int(removed)
    except Exception:
        return None


def _frame_disk_save(sig: str, df: pd.DataFrame, raw_n: int, removed: int) -> None:
    if not sig:
        return
    try:
        os.makedirs(MR_CACHE_DIR, exist_ok=True)
        tmp = MR_FRAME_PKL + ".tmp"
        with open(tmp, "wb") as f:
            pickle.dump((df, int(raw_n), int(removed)), f, protocol=4)
        os.replace(tmp, MR_FRAME_PKL)
        with open(MR_FRAME_SIG, "w", encoding="utf-8") as f:
            f.write(sig)
    except Exception:
        try:
            if os.path.exists(MR_FRAME_PKL + ".tmp"):
                os.remove(MR_FRAME_PKL + ".tmp")
        except Exception:
            pass


@st.cache_data(show_spinner=False, ttl=600)
def load_market_research_frame(_cache_sig: str) -> tuple[pd.DataFrame, int, int]:
    """모든 시장조사 엑셀을 합치고 중복 업체를 병합.

    Returns
    -------
    (merged_df, raw_count, removed_dup_count)
    """
    disk = _frame_disk_load(_cache_sig)
    if disk is not None:
        df, raw_n, removed = disk
        return enrich_market_research_contacts(df), raw_n, removed
    root = ensure_market_research_cache()
    files = list(_list_xlsx(root))
    kind_map = {
        str(e.get("filename")): str(e.get("kind") or "자동")
        for e in _load_upload_manifest()
        if e.get("filename")
    }
    records: list[dict] = []
    fac_for_lookup: list[dict] = []
    seen_paths: set[str] = set()

    for p in files:
        try:
            key = str(p.resolve())
        except Exception:
            key = str(p)
        if key in seen_paths:
            continue
        seen_paths.add(key)
        name = p.name
        nfc = unicodedata.normalize("NFC", name)
        # uploads/ 는 manifest 종류 우선
        if "uploads" in {x.casefold() for x in p.parts} and name in kind_map:
            records.extend(_parse_by_kind(p, kind_map[name]))
            continue
        n = nfc.lower()
        if "고압가스" in nfc:
            continue
        if "스페셜" in nfc or "스폐셜" in nfc:
            continue
        if "lco2" in n or "경쟁사" in nfc:
            records.extend(_parse_lco2(p))
        elif "시장조사 (67)" in nfc or nfc.startswith("시장조사 (67)"):
            records.extend(_parse_region_survey(p))
        elif "mail" in n or "시장조사ㅡ" in nfc or "시장조사-" in nfc:
            records.extend(_parse_visit_notes(p, "방문조사(mail)"))
        elif "화성" in nfc and "공장" in nfc:
            fac_recs = _parse_factory_registry(p)
            fac_for_lookup.extend(fac_recs)
            records.extend(fac_recs)
        elif "김진혁" in nfc:
            records.extend(_parse_visit_notes(p, "방문조사(김진혁)"))
        elif "서진" in nfc:
            records.extend(_parse_seojin(p))
        elif name in kind_map:
            records.extend(_parse_by_kind(p, kind_map[name]))
        # 그 외 이름 미매칭 파일은 무시 (업로드는 manifest로만)

    for ent in load_manual_entries():
        rec = _manual_to_record(ent)
        if len(rec["업체명"]) >= 2:
            records.append(rec)

    empty_cols = [
        "출처",
        "파일",
        "시트",
        "대분류",
        "지역",
        "산업단지",
        "업체명",
        "주소",
        "업종",
        "사용가스",
        "공급사",
        "담당자",
        "연락처",
        "메일주소",
        "비고",
        "업체키",
        "병합건수",
        "조사일",
    ]
    if not records:
        merged = pd.DataFrame(columns=empty_cols)
        raw_n = 0
        removed = 0
    else:
        df = pd.DataFrame(records)
        df = df[df["업체명"].map(lambda x: len(_s(x)) >= 2)].copy()
        raw_n = len(df)
        merged, removed = merge_duplicate_rows(df)
    if "대분류" not in merged.columns:
        merged["대분류"] = "시장조사"
    else:
        merged["대분류"] = merged["대분류"].map(lambda x: _s(x) or "시장조사")
    dir_recs = load_hp_gas_directory_records()
    if dir_recs:
        raw_n += len(dir_recs)
        merged = pd.concat(
            [merged, pd.DataFrame(dir_recs)], ignore_index=True, sort=False
        )
    # 검색·필터 가속용 사전계산 컬럼
    for c in (
        "업체명",
        "주소",
        "업종",
        "사용가스",
        "공급사",
        "담당자",
        "연락처",
        "메일주소",
        "비고",
        "출처",
        "시트",
        "지역",
        "산업단지",
        "조사일",
        "대분류",
    ):
        if c not in merged.columns:
            merged[c] = ""
        else:
            merged[c] = merged[c].fillna("").astype(str)
    merged["조사일"] = merged["조사일"].map(_normalize_survey_date)
    merged.loc[merged["산업단지"].isin(["", "nan"]), "산업단지"] = "미분류"
    # 미분류 → 공장등록 기반 읍면동/리 맵 + 주소 키워드로 재분류 (엑셀 재파싱 없음)
    lookup = _build_area_complex_lookup_from_records(fac_for_lookup)
    merged, _ = enrich_unclassified_complexes(merged, lookup)
    merged["_search"] = (
        merged["대분류"]
        + " "
        + merged["업체명"]
        + " "
        + merged["주소"]
        + " "
        + merged["업종"]
        + " "
        + merged["사용가스"]
        + " "
        + merged["공급사"]
        + " "
        + merged["담당자"]
        + " "
        + merged["비고"]
        + " "
        + merged["출처"]
        + " "
        + merged["산업단지"]
        + " "
        + merged["조사일"]
    ).str.casefold()
    merged["_factory_only"] = merged["출처"].eq("화성공장등록")
    merged["_has_factory"] = merged["출처"].str.contains(
        "화성공장등록", regex=False, na=False
    )
    merged = enrich_market_research_contacts(merged)
    _frame_disk_save(_cache_sig, merged, raw_n, removed)
    return merged, raw_n, removed


@st.cache_data(show_spinner=False, ttl=600)
def _cached_cache_signature() -> str:
    """xlsx·manifest 시그니처.

    name+size(+소파일 content hash)만 사용 — mtime 제외.
    Cloud git checkout 시 mtime이 바뀌어도 커밋된 `_tab_bundle.pkl`이
    그대로 hit 되게 한다 (콜드 파싱 ~8초 방지).
    """
    import hashlib

    root = MR_CACHE_DIR
    if not os.path.isdir(root):
        return "empty"
    parts = []
    for p in _list_xlsx(root):
        try:
            parts.append(f"{p.name}:{os.path.getsize(p)}")
        except OSError:
            parts.append(p.name)
    for extra in (
        _manual_entries_path(),
        MR_UPLOAD_MANIFEST,
        MR_HP_GAS_FILE,
        MR_FOUND_EMAIL_FILE,
        MR_ADDRESS_FILE,
    ):
        try:
            if not os.path.exists(extra):
                continue
            raw = Path(extra).read_bytes()
            digest = hashlib.md5(raw).hexdigest()[:12]
            parts.append(f"{Path(extra).name}:{len(raw)}:{digest}")
        except OSError:
            parts.append(f"{Path(extra).name}:0")
    if os.path.isdir(MR_SALES_DIR):
        for fn in sorted(os.listdir(MR_SALES_DIR)):
            if not fn.lower().endswith(".csv"):
                continue
            path = os.path.join(MR_SALES_DIR, fn)
            try:
                parts.append(f"sales:{fn}:{os.path.getsize(path)}")
            except OSError:
                parts.append(f"sales:{fn}:0")
    parts.append("mrlogic:email-client-v1")
    return "|".join(parts) or "empty"


def _cache_signature() -> str:
    return _cached_cache_signature()


_MR_SHOW_COLS = [
    "대분류",
    "조사일",
    "지역",
    "산업단지",
    "업체명",
    "주소",
    "업종",
    "사용가스",
    "공급사",
    "담당자",
    "연락처",
    "메일주소",
    "비고",
    "출처",
    "시트",
    "병합건수",
]
_MR_DISPLAY_LIMIT = 100
_MR_DISPLAY_LIMIT_MAX = 400
_MR_EXCEL_LIMIT = 10000


@st.cache_data(show_spinner=False)
def _mr_filter_excel_bytes(df: pd.DataFrame) -> bytes:
    """검색 결과 DataFrame → .xlsx 바이트."""
    buf = io.BytesIO()
    out = df.copy() if df is not None else pd.DataFrame()
    if out.empty:
        out = pd.DataFrame({"알림": ["검색 결과가 없습니다."]})
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        out.to_excel(writer, sheet_name="검색결과", index=False)
    return buf.getvalue()


@st.cache_data(show_spinner=False)
def _filter_frame(
    df: pd.DataFrame,
    *,
    regions: tuple,
    complexes: tuple,
    suppliers: tuple,
    query: str,
    include_factory: bool,
    hide_unclassified: bool = False,
    date_from: str = "",
    date_to: str = "",
    categories: tuple = (),
    _logic_ver: int = 13,
) -> pd.DataFrame:
    """가벼운 필터 — Pandas str.contains 대신 초고속 List Comprehension 적용"""
    view = df
    if not include_factory:
        view = view[~view["_factory_only"]]
    cats = tuple(c for c in (categories or ()) if c and c != "전체")
    if cats and "대분류" in view.columns:
        cat_set = {str(c).strip() for c in cats}
        view = view[view["대분류"].astype(str).str.strip().isin(cat_set)]
    if hide_unclassified and "산업단지" in view.columns:
        view = view[view["산업단지"] != "미분류"]
    d0 = _normalize_survey_date(date_from)
    d1 = _normalize_survey_date(date_to)
    if (d0 or d1) and "조사일" in view.columns:
        days = view["조사일"].map(_normalize_survey_date)
        has_day = days.str.len() > 0
        mask = has_day
        if d0:
            mask = mask & (days >= d0)
        if d1:
            mask = mask & (days <= d1)
        if "대분류" in view.columns:
            directory = view["대분류"].astype(str).isin(list(MR_DIRECTORY_CATS))
            view = view[directory | mask]
        else:
            view = view[mask]
    if regions:
        reg_set = {str(r).strip() for r in regions}
        view = view[view["지역"].astype(str).str.strip().isin(reg_set)]
    if complexes:
        cx_set = {str(c).strip() for c in complexes}
        view = view[view["산업단지"].astype(str).str.strip().isin(cx_set)]
        
    # 1. 공급사 검색 속도 극대화 (List Comprehension 적용)
    if suppliers:
        sup_lowers = [s.casefold() for s in suppliers]
        sup_list = view["공급사"].str.casefold().tolist()
        mask = [any(sl in v for sl in sup_lowers) for v in sup_list]
        view = view[mask]

    # 2. 띄어쓰기 기반 스마트 다중 검색 및 속도 극대화
    q = (query or "").strip()
    if q:
        # 띄어쓰기 기준으로 키워드 분리 (예: "동탄 산소" -> "동탄" AND "산소")
        keywords = [k.casefold() for k in q.split()]
        search_list = view["_search"].tolist()
        
        # 정규식(Regex) 엔진을 거치지 않는 Python 순수 in 연산자 사용 (압도적 속도)
        mask = [all(k in s for k in keywords) for s in search_list]
        view = view[mask]
        
    return view


def _metric_box(label: str, value: str) -> str:
    return (
        f"<div class='metric-box'><div class='metric-label'>{label}</div>"
        f"<div class='metric-value'>{value}</div></div>"
    )


def _mr_extract_suppliers(series, *, limit: int = 300) -> list[str]:
    """공급사 셀(·|/ 구분)에서 옵션 목록 추출."""
    seen: set[str] = set()
    out: list[str] = []
    for v in series.astype(str):
        for p in re.split(r"\s*[·|/]\s*", v):
            p = p.strip()
            if not p or p in seen:
                continue
            seen.add(p)
            out.append(p)
            if len(out) >= limit:
                return sorted(out)
    return sorted(out)


def _mr_cascade_base(
    df: pd.DataFrame,
    *,
    regions: list[str] | None = None,
    complexes: list[str] | None = None,
    include_factory: bool = False,
    hide_unclassified: bool = False,
) -> pd.DataFrame:
    """종속 옵션 계산용 범위 (검색어·공급사 필터는 제외)."""
    view = df
    if not include_factory and "_factory_only" in view.columns:
        view = view[~view["_factory_only"]]
    if hide_unclassified and "산업단지" in view.columns:
        view = view[view["산업단지"] != "미분류"]
    if regions:
        reg_set = {str(r).strip() for r in regions if r}
        view = view[view["지역"].astype(str).str.strip().isin(reg_set)]
    if complexes:
        cx_set = {str(c).strip() for c in complexes if c}
        view = view[view["산업단지"].astype(str).str.strip().isin(cx_set)]
    return view


def _mr_complex_options(base: pd.DataFrame) -> list[str]:
    """검색용 산업단지 — '미분류'는 옵션에서 제외 (없으면 빈 목록)."""
    if base is None or base.empty or "산업단지" not in base.columns:
        return []
    vals = base["산업단지"].dropna().astype(str).unique().tolist()
    return sorted([c for c in vals if c and c != "미분류"])


def _mr_widget_key(prefix: str, parts: list[str]) -> str:
    """상위 선택이 바뀌면 위젯을 새로 만들어 옵션이 확실히 갱신되게 함."""
    tail = "|".join(parts) if parts else "ALL"
    tail = re.sub(r"[^\w가-힣|.\-]+", "_", tail)[:80]
    return f"{prefix}__{tail}"


@st.cache_data(show_spinner=False, ttl=600)
def _cached_mr_cascade_index(_cache_sig: str) -> dict:
    if mr_cascade is None:
        empty = {"cxr": {}, "cxa": [], "sr": {}, "src": {}, "sa": []}
        return {"survey": empty, "all": empty, "union": empty, "cat": {}}
    frame, _, _ = load_market_research_frame(_cache_sig)
    return mr_cascade.build_cascade_index(frame)


_MR_SLIM_COLS = list(dict.fromkeys(
    list(_MR_SHOW_COLS) + ["_factory_only", "_has_factory", "_search"]
))


def _mr_slim_frame(df: pd.DataFrame) -> pd.DataFrame:
    cols = [c for c in _MR_SLIM_COLS if c in df.columns]
    return df.loc[:, cols]


@st.cache_data(show_spinner=False, ttl=600)
def _cached_mr_tab_bundle(_cache_sig: str) -> tuple[pd.DataFrame, int, int, dict]:
    """병합 DF(slim) + cascade — disk·cache 1회, cascade 중복 빌드 없음."""
    disk = _bundle_disk_load(_cache_sig)
    if disk is not None:
        slim, raw_n, removed_n, cascade = disk
        cats = (cascade or {}).get("cat") or {}
        if "메일주소" in slim.columns and "거래처" in cats:
            return slim, raw_n, removed_n, cascade
    df, raw_n, removed_n = load_market_research_frame(_cache_sig)
    slim = _mr_slim_frame(df)
    if mr_cascade is None:
        empty = {"cxr": {}, "cxa": [], "sr": {}, "src": {}, "sa": []}
        cascade: dict = {"survey": empty, "all": empty, "union": empty, "cat": {}}
    else:
        cascade = mr_cascade.build_cascade_index(df)
    _bundle_disk_save(_cache_sig, slim, raw_n, removed_n, cascade)
    return slim, raw_n, removed_n, cascade


def _mr_load_tab_bundle() -> tuple[pd.DataFrame, int, int, dict]:
    """세션 warm + st.cache_data — 적용 rerun 시 목록 재로딩 최소화."""
    ensure_market_research_cache()
    sig = _cache_signature()
    warm = st.session_state.get("_mr_session_bundle")
    if isinstance(warm, dict) and warm.get("sig") == sig and warm.get("df") is not None:
        return (
            warm["df"],
            int(warm.get("raw_n") or 0),
            int(warm.get("removed_n") or 0),
            warm.get("cascade") or {},
        )
    df, raw_n, removed_n, cascade = _cached_mr_tab_bundle(sig)
    st.session_state["_mr_session_bundle"] = {
        "sig": sig,
        "df": df,
        "raw_n": raw_n,
        "removed_n": removed_n,
        "cascade": cascade,
    }
    return df, raw_n, removed_n, cascade


def _mr_market_tab_keep_visible() -> None:
    """상단 필터 full rerun 시 시장조사 탭이 defer stub으로 바뀌지 않게."""
    mounted = st.session_state.setdefault("_dash_heavy_mounted", {})
    for idx in (9, 10, 11):
        mounted[idx] = True
        st.session_state[f"_dash_force_tab_{idx}"] = True
    st.session_state["_dash_filter_changed_flag"] = False


def _mr_is_touch_ui() -> bool:
    """iPad/touch만 True. 맥 로컬·맥 Cloud 브라우저는 False."""
    try:
        if st.session_state.get("force_touch_ui") is True:
            return True
        v = st.query_params.get("touch_ui", "")
        if isinstance(v, (list, tuple)):
            v = v[0] if v else ""
        if str(v).strip() in ("1", "true", "True"):
            st.session_state["force_touch_ui"] = True
            return True
    except Exception:
        pass
    try:
        cookies = getattr(st.context, "cookies", None)
        if cookies is not None and str(cookies.get("dashboard_touch", "") or "") == "1":
            st.session_state["force_touch_ui"] = True
            return True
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
            st.session_state["force_touch_ui"] = True
            return True
    except Exception:
        pass
    return bool(st.session_state.get("force_touch_ui"))


def _mr_touch_sync_apply() -> None:
    """아이패드: 선택 즉시 적용. 맥 위젯에는 연결하지 않음."""
    if not _mr_is_touch_ui():
        return
    bundle = st.session_state.get("_mr_session_bundle") or {}
    cascade = bundle.get("cascade") if isinstance(bundle, dict) else None
    if not isinstance(cascade, dict) or not cascade:
        return
    if mr_cascade is None:
        return
    _mr_apply_draft_filters(cascade)


def _mr_touch_kwargs() -> dict:
    return {"on_change": _mr_touch_sync_apply} if _mr_is_touch_ui() else {}


def _mr_inject_ipad_select_fix() -> None:
    """아이패드 드롭다운 탭이 무시되는 문제 — 맥에는 스타일·스크립트 없음."""
    if not _mr_is_touch_ui():
        return
    st.markdown(
        """
<style id="mr-ipad-select-fix">
html.dashboard-touch-mode [data-baseweb="popover"],
html.dashboard-touch-mode [data-baseweb="menu"],
html.dashboard-touch-mode [data-baseweb="layer"],
html.dashboard-touch-mode [data-testid="stSelectboxVirtualDropdown"] {
    z-index: 1000010 !important;
    pointer-events: auto !important;
}
html.dashboard-touch-mode [role="listbox"],
html.dashboard-touch-mode [role="option"] {
    pointer-events: auto !important;
}
html.dashboard-touch-mode [role="option"] {
    min-height: 44px !important;
}
</style>
        """,
        unsafe_allow_html=True,
    )
    try:
        import streamlit.components.v1 as _mr_components

        _mr_components.html(
            """
<script>
(function () {
  var doc = window.parent && window.parent.document ? window.parent.document : document;
  var html = doc.documentElement;
  if (!html || !html.classList.contains("dashboard-touch-mode")) return;
  if (doc.documentElement.getAttribute("data-mr-ipad-select") === "1") return;
  doc.documentElement.setAttribute("data-mr-ipad-select", "1");
  function synth(el) {
    try {
      var view = window.parent || window;
      el.dispatchEvent(new MouseEvent("mousedown", { bubbles: true, cancelable: true, view: view }));
      el.dispatchEvent(new MouseEvent("mouseup", { bubbles: true, cancelable: true, view: view }));
      el.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, view: view }));
    } catch (e1) {}
  }
  doc.addEventListener("touchend", function (e) {
    var t = e.target;
    if (!t || !t.closest) return;
    var opt = t.closest("[role=option]");
    if (opt) {
      e.preventDefault();
      synth(opt);
      return;
    }
    var btn = t.closest("button");
    if (btn && /적용/.test(btn.textContent || "")) {
      var ae = doc.activeElement;
      if (ae && ae.blur) ae.blur();
    }
  }, { capture: true, passive: false });
})();
</script>
            """,
            height=0,
        )
    except Exception:
        pass


def _mr_ensure_draft_widgets() -> None:
    """적용 전 초안(mr_w_*) — 최초 1회 applied(mr_v6_*)에서 복사."""
    if "mr_w_region" not in st.session_state:
        st.session_state["mr_w_region"] = list(st.session_state.get("mr_v6_region") or [])
    if "mr_w_complex" not in st.session_state:
        st.session_state["mr_w_complex"] = list(st.session_state.get("mr_v6_complex") or [])
    if "mr_w_sup" not in st.session_state:
        st.session_state["mr_w_sup"] = list(st.session_state.get("mr_v6_sup") or [])
    if "mr_w_q" not in st.session_state:
        st.session_state["mr_w_q"] = str(st.session_state.get("mr_v6_q") or "")
    if "mr_w_fac" not in st.session_state:
        st.session_state["mr_w_fac"] = bool(st.session_state.get("mr_v6_fac", False))
    if "mr_w_hide" not in st.session_state:
        st.session_state["mr_w_hide"] = bool(st.session_state.get("mr_v6_hide", False))
    if "mr_w_date_from" not in st.session_state:
        _d0 = _normalize_survey_date(st.session_state.get("mr_v6_date_from"))
        st.session_state["mr_w_date_from"] = date.fromisoformat(_d0) if _d0 else None
    if "mr_w_date_to" not in st.session_state:
        _d1 = _normalize_survey_date(st.session_state.get("mr_v6_date_to"))
        st.session_state["mr_w_date_to"] = date.fromisoformat(_d1) if _d1 else None
    if "mr_w_cat" not in st.session_state:
        _cat = str(st.session_state.get("mr_v6_cat") or "전체").strip()
        st.session_state["mr_w_cat"] = _cat if _cat in MR_CATEGORIES else "전체"


def _mr_apply_draft_filters(cascade: dict) -> dict:
    """초안 → 적용 상태. 유효하지 않은 단지·공급사는 자동 정리."""
    r_in = list(st.session_state.get("mr_w_region") or [])
    c_in = list(st.session_state.get("mr_w_complex") or [])
    s_in = list(st.session_state.get("mr_w_sup") or [])
    fac_in = bool(st.session_state.get("mr_w_fac", False))
    hide_in = bool(st.session_state.get("mr_w_hide", False))
    q_in = str(st.session_state.get("mr_w_q") or "").strip()
    d_from = _normalize_survey_date(st.session_state.get("mr_w_date_from"))
    d_to = _normalize_survey_date(st.session_state.get("mr_w_date_to"))
    cat_in = str(st.session_state.get("mr_w_cat") or "전체").strip()
    if cat_in not in MR_CATEGORIES:
        cat_in = "전체"

    st.session_state["mr_v6_region"] = r_in
    st.session_state["mr_v6_q"] = q_in
    st.session_state["mr_v6_fac"] = fac_in
    st.session_state["mr_v6_hide"] = hide_in
    st.session_state["mr_v6_date_from"] = d_from
    st.session_state["mr_v6_date_to"] = d_to
    st.session_state["mr_v6_cat"] = cat_in
    new_reg = mr_cascade.region_opts(
        cascade, include_factory=fac_in, category=cat_in
    )
    kept_r = [x for x in r_in if x in set(new_reg)]
    st.session_state["mr_v6_region"] = kept_r
    new_cx = mr_cascade.complex_opts(
        cascade, kept_r, include_factory=fac_in, category=cat_in
    )
    kept_c = [x for x in c_in if x in new_cx]
    st.session_state["mr_v6_complex"] = kept_c
    new_sup = mr_cascade.supplier_opts(
        cascade, kept_r, kept_c, include_factory=fac_in, category=cat_in
    )
    st.session_state["mr_v6_sup"] = [x for x in s_in if x in new_sup]
    return {"regions": kept_r, "complexes": len(kept_c), "query": q_in, "category": cat_in}


def _mr_filter_and_results_body(
    df: pd.DataFrame,
    regions: list[str],
    cascade: dict,
    latest_update_str: str,
) -> None:
    """필터+결과 본문. 맥은 fragment, 아이패드는 중첩 fragment 없이 호출."""
    if mr_cascade is None:
        st.error("market_research_cascade 모듈이 없습니다.")
        return

    _mr_inject_ipad_select_fix()
    _mr_ensure_draft_widgets()
    touch_kw = _mr_touch_kwargs()

    if _mr_is_touch_ui():
        st.caption("대분류 → 지역 → 산업단지 → 공급사 · 검색을 고르면 바로 적용됩니다.")
    else:
        st.caption("대분류 → 지역 → 산업단지 → 공급사 순으로 고른 뒤 **적용**을 누르세요.")

    draft_r = list(st.session_state.get("mr_w_region") or [])
    draft_c = list(st.session_state.get("mr_w_complex") or [])
    draft_fac = bool(st.session_state.get("mr_w_fac", False))
    draft_cat = str(st.session_state.get("mr_w_cat") or "전체").strip()
    if draft_cat not in MR_CATEGORIES:
        draft_cat = "전체"
        st.session_state["mr_w_cat"] = draft_cat

    form_region_opts = mr_cascade.region_opts(
        cascade, include_factory=draft_fac, category=draft_cat
    )
    if not form_region_opts:
        form_region_opts = list(regions)
    form_cx_opts = mr_cascade.complex_opts(
        cascade, draft_r, include_factory=draft_fac, category=draft_cat
    )
    form_sup_opts = mr_cascade.supplier_opts(
        cascade, draft_r, draft_c, include_factory=draft_fac, category=draft_cat
    )

    reg_set = set(form_region_opts)
    cx_set = set(form_cx_opts)
    sup_set = set(form_sup_opts)
    st.session_state["mr_w_region"] = [
        x for x in st.session_state.get("mr_w_region", []) if x in reg_set
    ]
    st.session_state["mr_w_complex"] = [
        x for x in st.session_state.get("mr_w_complex", []) if x in cx_set
    ]
    st.session_state["mr_w_sup"] = [
        x for x in st.session_state.get("mr_w_sup", []) if x in sup_set
    ]

    with st.container(border=True):
        st.radio(
            "대분류",
            options=list(MR_CATEGORIES),
            horizontal=True,
            key="mr_w_cat",
            help="시장조사 · 거래처 · 충전소 · 판매점. 전체를 고르면 목록을 같이 검색합니다.",
            **touch_kw,
        )
        c_fac, c_hide = st.columns(2)
        with c_fac:
            st.checkbox("화성공장 DB(단독) 포함", key="mr_w_fac", **touch_kw)
        with c_hide:
            st.checkbox("산업단지 미분류 제외", key="mr_w_hide", **touch_kw)

        f1, f2, f3, f4 = st.columns([1.2, 1.4, 1.2, 1.6])
        with f1:
            st.multiselect(
                "지역",
                options=form_region_opts,
                key="mr_w_region",
                placeholder="전체 지역",
                **touch_kw,
            )
        with f2:
            st.multiselect(
                "산업단지" + (f" ({len(form_cx_opts)}개)" if draft_r else ""),
                options=form_cx_opts,
                key="mr_w_complex",
                placeholder=(
                    "데이터 없음"
                    if (draft_r and not form_cx_opts)
                    else "전체 산업단지"
                ),
                **touch_kw,
            )
            if draft_r and not form_cx_opts:
                st.caption("선택 지역에 산업단지 데이터 없음")
        with f3:
            st.multiselect(
                "공급사",
                options=form_sup_opts,
                key="mr_w_sup",
                placeholder=(
                    "데이터 없음"
                    if (draft_c and not form_sup_opts)
                    else "전체 공급사"
                ),
                **touch_kw,
            )
        with f4:
            st.text_input("검색 (업체·주소·단지·가스·비고·조사일)", key="mr_w_q", **touch_kw)

        df1, df2, _dfsp = st.columns([1.2, 1.2, 2.8])
        with df1:
            st.date_input(
                "조사일 시작",
                format="YYYY/MM/DD",
                key="mr_w_date_from",
                help="비우면 시작일 제한 없음. 새 시장조사 입력의 조사일로 조회합니다.",
                **touch_kw,
            )
        with df2:
            st.date_input(
                "조사일 끝",
                format="YYYY/MM/DD",
                key="mr_w_date_to",
                help="비우면 종료일 제한 없음.",
                **touch_kw,
            )

        applied = st.button(
            "🔍 적용",
            type="primary",
            use_container_width=True,
            key="mr_apply_btn",
        )

    if applied or _mr_is_touch_ui():
        _mr_apply_draft_filters(cascade)

    app_r = list(st.session_state.get("mr_v6_region") or [])
    app_c = list(st.session_state.get("mr_v6_complex") or [])
    app_s = list(st.session_state.get("mr_v6_sup") or [])
    app_q = str(st.session_state.get("mr_v6_q") or "")
    app_fac = bool(st.session_state.get("mr_v6_fac", False))
    app_hide = bool(st.session_state.get("mr_v6_hide", False))
    app_d0 = _normalize_survey_date(st.session_state.get("mr_v6_date_from"))
    app_d1 = _normalize_survey_date(st.session_state.get("mr_v6_date_to"))
    app_cat = str(st.session_state.get("mr_v6_cat") or "전체").strip()
    if app_cat not in MR_CATEGORIES:
        app_cat = "전체"

    _applied_parts = []
    if app_cat and app_cat != "전체":
        _applied_parts.append("대분류=" + app_cat)
    if app_r:
        _applied_parts.append("지역=" + "·".join(app_r))
    if app_c:
        _applied_parts.append("단지=" + "·".join(app_c[:3]) + ("…" if len(app_c) > 3 else ""))
    if app_s:
        _applied_parts.append("공급사=" + "·".join(app_s[:2]) + ("…" if len(app_s) > 2 else ""))
    if app_q:
        _applied_parts.append(f"검색={app_q}")
    if app_fac:
        _applied_parts.append("화성공장DB포함")
    if app_hide:
        _applied_parts.append("미분류제외")
    if app_d0 or app_d1:
        _applied_parts.append(f"조사일={app_d0 or '…'}~{app_d1 or '…'}")
    if _applied_parts:
        st.caption("✅ 적용됨 · " + " · ".join(_applied_parts))
    else:
        st.caption("ℹ️ 적용 조건 없음 — 전체 목록 표시")

    view = _filter_frame(
        df,
        regions=tuple(app_r),
        complexes=tuple(app_c),
        suppliers=tuple(app_s),
        query=app_q,
        include_factory=app_fac,
        hide_unclassified=app_hide,
        date_from=app_d0,
        date_to=app_d1,
        categories=(app_cat,) if app_cat != "전체" else (),
    )

    show_cols = [c for c in _MR_SHOW_COLS if c in view.columns]
    limit = int(st.session_state.get("mr_display_limit") or _MR_DISPLAY_LIMIT)
    limit = min(max(limit, _MR_DISPLAY_LIMIT), _MR_DISPLAY_LIMIT_MAX)
    n_view = len(view)
    cap_c, dl_c = st.columns([2.4, 1])
    with cap_c:
        st.caption(f"검색 결과 **{n_view:,}**건 · 화면에 {min(n_view, limit):,}건 표시")
        if n_view > limit and limit < _MR_DISPLAY_LIMIT_MAX:
            if st.button(
                f"더 보기 (최대 {_MR_DISPLAY_LIMIT_MAX:,}건)",
                key="mr_show_more_rows",
            ):
                st.session_state["mr_display_limit"] = _MR_DISPLAY_LIMIT_MAX
                st.rerun(scope="fragment")
    with dl_c:
        if n_view > 0:
            xl_n = min(n_view, _MR_EXCEL_LIMIT)
            xl_df = view[show_cols].head(xl_n) if show_cols else view.head(xl_n)
            st.session_state.pop("mr_dl_xlsx_search", None)
            st.download_button(
                f"엑셀 다운로드 ({xl_n:,}건)",
                data=_mr_filter_excel_bytes(xl_df),
                file_name=f"시장조사_검색결과_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
    mode = st.radio(
        "보기",
        options=["통합 목록", "지역별", "공급사별", "화성공장 DB", "산업단지별"],
        horizontal=True,
        key="mr_view_v6",
    )

    if mode == "통합 목록":
        st.dataframe(
            view[show_cols].head(limit),
            width="stretch",
            hide_index=True,
            height=480,
        )
    elif mode == "지역별":
        region_counts = (
            view.groupby("지역", dropna=False)
            .size()
            .rename("건수")
            .sort_values(ascending=False)
            .reset_index()
        )
        left, right = st.columns([1, 1.4])
        with left:
            st.dataframe(region_counts, width="stretch", hide_index=True, height=400)
        with right:
            opts = region_counts["지역"].tolist() or ["미분류"]
            pick = st.selectbox("지역 상세", options=opts, key="mr_region_pick_v6")
            sub = view[view["지역"] == pick][show_cols]
            st.caption(f"{pick} · {len(sub):,}건")
            st.dataframe(sub.head(limit), width="stretch", hide_index=True, height=400)
    elif mode == "공급사별":
        cnt: Counter[str] = Counter()
        for s in view["공급사"].astype(str):
            for p in re.split(r"\s*[·|/]\s*", s):
                p = p.strip()
                if p:
                    cnt[p] += 1
        if not cnt:
            st.info("공급사 정보가 있는 행이 없습니다.")
        else:
            sc = (
                pd.DataFrame({"공급사": list(cnt.keys()), "건수": list(cnt.values())})
                .sort_values("건수", ascending=False)
                .head(50)
                .reset_index(drop=True)
            )
            a, b = st.columns([1, 1.4])
            with a:
                st.dataframe(sc, width="stretch", hide_index=True, height=400)
            with b:
                pick_s = st.selectbox(
                    "공급사 상세", options=sc["공급사"].tolist(), key="mr_sup_pick_v6"
                )
                sub = view[
                    view["공급사"].str.contains(
                        re.escape(pick_s), regex=True, na=False
                    )
                ][show_cols]
                st.caption(f"{pick_s} · {len(sub):,}건")
                st.dataframe(
                    sub.head(limit), width="stretch", hide_index=True, height=400
                )
    elif mode == "화성공장 DB":
        fac = (
            df[df["_has_factory"]]
            if "_has_factory" in df.columns
            else df.iloc[0:0]
        )
        st.caption(f"화성공장 관련 **{len(fac):,}**건")
        q2 = st.text_input("공장 DB 검색", key="mr_fac_q_v6")
        fac2 = fac
        qq = (q2 or "").strip()
        if qq and "_search" in fac2.columns:
            fac2 = fac[
                fac["_search"].str.contains(qq.casefold(), regex=False, na=False)
            ]
        st.dataframe(
            fac2[show_cols].head(limit),
            width="stretch",
            hide_index=True,
            height=440,
        )
    else:
        cx_counts = (
            view.groupby("산업단지", dropna=False)
            .size()
            .rename("건수")
            .sort_values(ascending=False)
            .reset_index()
        )
        left, right = st.columns([1, 1.4])
        with left:
            st.dataframe(cx_counts, width="stretch", hide_index=True, height=400)
        with right:
            opts_cx = cx_counts["산업단지"].tolist() or ["미분류"]
            pick_cx = st.selectbox(
                "산업단지 상세", options=opts_cx, key="mr_complex_pick_v6"
            )
            sub = view[view["산업단지"] == pick_cx][show_cols]
            st.caption(f"{pick_cx} · {len(sub):,}건")
            st.dataframe(sub.head(limit), width="stretch", hide_index=True, height=400)
    if latest_update_str:
        st.caption(f"대시보드 기준 시각: {latest_update_str}")


@st.fragment
def _mr_filter_and_results(
    df: pd.DataFrame,
    regions: list[str],
    cascade: dict,
    latest_update_str: str,
) -> None:
    """맥·데스크톱: fragment로 적용·보기 전환 시 Tab1~8 재실행 없음."""
    _mr_filter_and_results_body(df, regions, cascade, latest_update_str)


def _mr_filter_results(
    df: pd.DataFrame,
    regions: list[str],
    cascade: dict,
    latest_update_str: str,
) -> None:
    try:
        if _mr_is_touch_ui():
            _mr_filter_and_results_body(df, regions, cascade, latest_update_str)
        else:
            _mr_filter_and_results(df, regions, cascade, latest_update_str)
    except Exception as e:
        st.error(f"시장조사 필터 오류: {e}")
        st.exception(e)



@st.fragment
def _mr_loaded_panel(latest_update_str: str = "") -> None:
    """데이터 로드·지표·필터 — fragment로 셸(헤더·업로드) 먼저 그린 뒤 비동기 채움."""
    warm = st.session_state.get("_mr_session_bundle")
    need_spinner = not (
        isinstance(warm, dict) and warm.get("df") is not None and warm.get("sig")
    )
    if need_spinner:
        with st.spinner("시장조사 데이터 불러오는 중…"):
            df, raw_n, removed_n, cascade = _mr_load_tab_bundle()
    else:
        df, raw_n, removed_n, cascade = _mr_load_tab_bundle()

    if df.empty:
        st.info(
            "아직 목록이 비어 있습니다. 위에서 **새 시장조사 입력**으로 첫 건을 넣거나, "
            "Drive「업무/시장조사」엑셀을 동기화하세요."
        )
        return

    st.markdown("##### 조회 요약")
    n_all = len(df)
    if "대분류" in df.columns:
        n_survey = int((df["대분류"].astype(str) == "시장조사").sum())
        n_client = int((df["대분류"].astype(str) == "거래처").sum())
        n_fill = int((df["대분류"].astype(str) == "충전소").sum())
        n_sale = int((df["대분류"].astype(str) == "판매점").sum())
    else:
        n_survey = int((~df["_factory_only"]).sum()) if "_factory_only" in df.columns else n_all
        n_client = 0
        n_fill = 0
        n_sale = 0
    n_mail = int((df["메일주소"].astype(str).str.strip() != "").sum()) if "메일주소" in df.columns else 0
    n_merged_rows = int((df["병합건수"] > 1).sum()) if "병합건수" in df.columns else 0
    n_complex = int((df["산업단지"] != "미분류").sum()) if "산업단지" in df.columns else 0
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.markdown(_metric_box("전체 검색", f"{n_all:,}"), unsafe_allow_html=True)
    c2.markdown(_metric_box("시장조사", f"{n_survey:,}"), unsafe_allow_html=True)
    c3.markdown(_metric_box("거래처", f"{n_client:,}"), unsafe_allow_html=True)
    c4.markdown(_metric_box("충전소", f"{n_fill:,}"), unsafe_allow_html=True)
    c5.markdown(_metric_box("판매점", f"{n_sale:,}"), unsafe_allow_html=True)
    st.caption(
        f"산업단지 분류 {n_complex:,} · 원본→병합 {raw_n:,}→{n_all:,}"
        + (f" · 중복병합 {removed_n:,}건" if removed_n else "")
        + (f" · 병합 업체 {n_merged_rows:,}곳" if n_merged_rows else "")
        + (f" · 메일주소 {n_mail:,}곳" if n_mail else "")
        + " · 대분류에서 시장조사/거래처/충전소/판매점을 고르면 지역·산업단지·검색이 따라갑니다."
    )
    meta = _hp_gas_meta()
    if meta.get("updated_at"):
        st.caption(
            f"충전소·판매점 원본 갱신 {meta.get('updated_at')} · "
            f"충전소 {int(meta.get('충전소') or 0):,} · 판매점 {int(meta.get('판매점') or 0):,}"
        )
    if st.button("충전소·판매점 지금 갱신", key="mr_hp_gas_refresh"):
        try:
            with st.spinner("행정안전부 고압가스 인허가를 받는 중…"):
                info = refresh_hp_gas_directory()
            _invalidate_mr_loaded()
            st.session_state["mr_hp_gas_flash"] = (
                f"충전소 {info['충전소']:,} · 판매점 {info['판매점']:,}곳으로 갱신했습니다."
            )
            st.rerun(scope="fragment")
        except Exception as e:
            st.error(f"충전소·판매점 갱신 실패: {e}")
    flash = st.session_state.pop("mr_hp_gas_flash", "")
    if flash:
        st.success(flash)
    regions = sorted(
        [r for r in df["지역"].dropna().unique().tolist() if r],
        key=lambda x: (x == "미분류", x),
    )
    try:
        _mr_filter_results(df, regions, cascade, latest_update_str)
    except Exception as e:
        st.error(f"시장조사 필터 표시 실패: {e}")
        st.exception(e)


# 현장 지도 — 카카오맵 탭과 같은 V-World Leaflet. GPS는 이 페이지를 연 기기(아이패드).
MR_LIVE_MAP_DEFAULT_LAT = 37.1995
MR_LIVE_MAP_DEFAULT_LON = 126.8310
MR_LIVE_MAP_EXPANDER = "📍 현장 지도 (아이패드 위치)"
MR_VWORLD_BASE = "https://xdworld.vworld.kr/2d/Base/service/{z}/{x}/{y}.png"
MR_VWORLD_SAT = "https://xdworld.vworld.kr/2d/Satellite/service/{z}/{x}/{y}.jpeg"
MR_VWORLD_HYBRID = "https://xdworld.vworld.kr/2d/Hybrid/service/{z}/{x}/{y}.png"
MR_KAKAO_REST_KEY = "21a8c4d7312051598c2e05dba0b9c0c7"
MR_MAP_GEOCODE_FILE = os.path.join(MR_CACHE_DIR, "map_geocode.json")
MR_TAB6_GEOCODE_FILE = os.path.join("uploaded_cache", "kakao_geocode_cache.json")
MR_INDUSTRY_FILE = os.path.join("uploaded_cache", "industry.csv")
MR_ADDRESS_FILE = os.path.join("uploaded_cache", "address.csv")
MR_KAKAO_CLIENT_KINDS = {
    "직납처": "direct",
    "직거래": "direct",
    "직거래처": "direct",
    "충전소": "charger",
    "대납처": "proxy",
    "충전소(대납)": "proxy",
    "충전소대납": "proxy",
}
MR_KIND_COLOR = {
    "direct": "#7c3aed",
    "charger": "#0d9488",
    "proxy": "#db2777",
}
MR_KIND_TAG = {
    "direct": "직거래",
    "charger": "충전소",
    "proxy": "대납",
}
MR_DIRECT_LABELS = frozenset(MR_KAKAO_CLIENT_KINDS)
MR_DIRECT_COLOR = MR_KIND_COLOR["direct"]
MR_MAP_GEOCODE_BUDGET = 12
MR_MAP_SITE_LIMIT = 2500
# 카카오 좌표가 없어도 단지·지역으로 바로 찍기 (Cloud에서 API가 막히면 지도가 비던 문제)
MR_AREA_COORDS: dict[str, tuple[float, float]] = {
    "화성동탄도시첨단산업단지": (37.211, 127.089),
    "화성동탄일반산업단지": (37.167, 127.090),
    "화성발안일반산업단지": (37.132, 126.876),
    "화성바이오밸리일반산업단지": (37.168, 126.821),
    "화성전곡해양일반산업단지": (37.188, 126.646),
    "화성마도일반산업단지": (37.191, 126.746),
    "화성송산테크노파크일반산업단지": (37.220, 126.735),
    "송산그린시티 국가산업단지": (37.225, 126.720),
    "화성정남일반산업단지": (37.148, 126.968),
    "화성향남제약일반산업단지": (37.130, 126.905),
    "화성향남지방산업단지": (37.133, 126.920),
    "화성주곡일반산업단지": (37.090, 126.850),
    "화성화남일반산업단지": (37.050, 126.830),
    "장안제2첨단일반산업단지": (37.078, 126.880),
    "장안제1첨단일반산업단지": (37.085, 126.870),
    "반월국가산업단지": (37.319, 126.810),
    "시화국가산업단지": (37.342, 126.730),
    "남동국가산업단지": (37.389, 126.700),
    "포승국가산업단지": (36.960, 126.850),
    "아산국가산업단지": (36.950, 127.050),
    "평택일반산업단지": (37.020, 127.090),
    "안성일반산업단지": (37.010, 127.280),
    "용인테크노밸리일반산업단지": (37.240, 127.100),
    "동탄": (37.167, 127.090),
    "발안": (37.132, 126.876),
    "향남": (37.132, 126.918),
    "팔탄": (37.132, 126.876),
    "마도": (37.191, 126.746),
    "송산": (37.220, 126.735),
    "정남": (37.148, 126.968),
    "우정": (37.090, 126.700),
    "장안": (37.080, 126.875),
    "화성": (37.1995, 126.8310),
    "평택": (36.992, 127.113),
    "안성": (37.008, 127.279),
    "오산": (37.150, 127.077),
    "용인": (37.241, 127.177),
    "수원": (37.263, 127.028),
    "안산": (37.321, 126.830),
    "시흥": (37.380, 126.803),
    "인천": (37.456, 126.705),
    "서울": (37.5665, 126.9780),
    "아산": (36.790, 127.002),
    "천안": (36.815, 127.114),
}
MR_MAP_EXTRA_KEYS = (
    "조사일",
    "지역",
    "산업단지",
    "업종",
    "사용가스",
    "담당자",
    "연락처",
    "메일주소",
    "비고",
    "출처",
)


def _mr_survey_sites_for_map(
    df: pd.DataFrame, *, limit: int = MR_MAP_SITE_LIMIT
) -> tuple[list[dict], int]:
    """화성공장 DB 제외. 주소 있는 시장조사 업체만. (목록, 주소없음 건수)."""
    if df is None or getattr(df, "empty", True):
        return [], 0
    view = df
    fac = _mr_factory_row_mask(view)
    if fac is not None:
        view = view[~fac]
    if "대분류" in view.columns:
        view = view[~view["대분류"].astype(str).isin(list(MR_DIRECTORY_CATS))]
    out: list[dict] = []
    skipped_empty = 0
    for _, r in view.iterrows():
        name = _s(r.get("업체명"))
        addr = _s(r.get("주소"))
        if len(name) < 2:
            continue
        if not addr:
            skipped_empty += 1
            addr = _s(r.get("지역")) or _s(r.get("산업단지"))
            if not addr:
                continue
        extra = {k: _s(r.get(k)) for k in MR_MAP_EXTRA_KEYS}
        out.append(
            {
                "name": name,
                "addr": addr,
                "sup": _s(r.get("공급사")),
                "extra": extra,
            }
        )
        if len(out) >= limit:
            break
    return out, skipped_empty


def _mr_factory_row_mask(df: pd.DataFrame) -> pd.Series | None:
    """화성공장등록만 True. dtype이 bool이 아니어도 동작."""
    if df is None or getattr(df, "empty", True):
        return None
    fac = pd.Series(False, index=df.index)
    if "_factory_only" in df.columns:
        fac = df["_factory_only"].map(
            lambda x: x is True
            or x == 1
            or str(x).strip().lower() in ("true", "1", "yes")
        )
        fac = fac.fillna(False).astype(bool)
    if "출처" in df.columns:
        src = df["출처"].fillna("").astype(str).str.strip() == "화성공장등록"
        fac = fac | src.fillna(False)
    return fac


def _mr_approx_coords(addr: str, region: str = "", complex_name: str = "") -> tuple[float, float]:
    """카카오 없이 단지·지역·주소 키워드로 대략 좌표."""
    for key in (complex_name, region):
        k = _s(key)
        if k and k in MR_AREA_COORDS:
            return MR_AREA_COORDS[k]
    blob = f"{addr} {region} {complex_name}"
    for token, xy in sorted(MR_AREA_COORDS.items(), key=lambda kv: -len(kv[0])):
        if token and token in blob:
            return xy
    try:
        inferred = infer_region(addr, region)
        if inferred in MR_AREA_COORDS:
            return MR_AREA_COORDS[inferred]
    except Exception:
        pass
    return MR_LIVE_MAP_DEFAULT_LAT, MR_LIVE_MAP_DEFAULT_LON


def _mr_geocode_cache_key(name: str, addr: str) -> str:
    return f"{_s(name)}||{_s(addr)}"


def _mr_load_json_cache(path: str) -> dict:
    try:
        if not os.path.exists(path):
            return {}
        raw = json.loads(Path(path).read_text(encoding="utf-8"))
        return raw if isinstance(raw, dict) else {}
    except Exception:
        return {}


def _mr_load_geocode_cache() -> dict:
    """우리 캐시 + 카카오맵 탭 캐시(조회만)."""
    cache = {}
    cache.update(_mr_load_json_cache(MR_TAB6_GEOCODE_FILE))
    cache.update(_mr_load_json_cache(MR_MAP_GEOCODE_FILE))
    return cache


def _mr_hit_latlon(hit) -> tuple[float | None, float | None]:
    if not isinstance(hit, dict):
        return None, None
    try:
        lat, lon = float(hit["lat"]), float(hit["lon"])
    except (TypeError, ValueError, KeyError):
        return None, None
    if not (math.isfinite(lat) and math.isfinite(lon)):
        return None, None
    return lat, lon


def _mr_cache_lookup_latlon(cache: dict, name: str, addr: str) -> tuple[float | None, float | None]:
    if not cache:
        return None, None
    lat, lon = _mr_hit_latlon(cache.get(_mr_geocode_cache_key(name, addr)))
    if lat is not None:
        return lat, lon
    addr_n = re.sub(r"\s+", "", _s(addr))
    if len(addr_n) < 8:
        return None, None
    for k, v in cache.items():
        tail = k.split("||")[-1] if isinstance(k, str) else ""
        if re.sub(r"\s+", "", tail) == addr_n:
            lat, lon = _mr_hit_latlon(v)
            if lat is not None:
                return lat, lon
    return None, None


def _mr_save_geocode_cache(cache: dict) -> None:
    try:
        os.makedirs(MR_CACHE_DIR, exist_ok=True)
        Path(MR_MAP_GEOCODE_FILE).write_text(
            json.dumps(cache, ensure_ascii=False),
            encoding="utf-8",
        )
    except Exception:
        pass


def _mr_kakao_json(url: str, key: str, timeout: float = 2.0) -> dict:
    headers = {"Authorization": f"KakaoAK {key}"}
    try:
        import requests

        res = requests.get(url, headers=headers, timeout=timeout)
        if res.status_code != 200:
            return {}
        data = res.json()
        return data if isinstance(data, dict) else {}
    except Exception:
        pass
    req = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _mr_addr_looks_specific(addr: str) -> bool:
    """로·길·지번이 있으면 카카오 검색. '동탄'·단지명만 있으면 근사 좌표."""
    s = _s(addr)
    if not s:
        return False
    if re.search(r"(로|길)", s) and re.search(r"\d", s):
        return True
    if re.search(r"(동|리)\s*\d", s):
        return True
    if "번지" in s:
        return True
    if re.search(r"\d+-\d+", s):
        return True
    return False


def _mr_addr_has_sigun(addr: str) -> bool:
    """시·군·구가 있으면 카카오가 도시를 가릴 수 있음."""
    return bool(re.search(r"[가-힣]+(특별시|광역시|특별자치시|특별자치도|시|군|구)", _s(addr)))


MR_REGION_GEOCODE_PREFIX: dict[str, str] = {
    "화성": "경기도 화성시",
    "동탄": "경기도 화성시",
    "발안": "경기도 화성시",
    "향남": "경기도 화성시",
    "팔탄": "경기도 화성시",
    "평택": "경기도 평택시",
    "안성": "경기도 안성시",
    "오산": "경기도 오산시",
    "용인": "경기도 용인시",
    "수원": "경기도 수원시",
    "안산": "경기도 안산시",
    "시흥": "경기도 시흥시",
    "군포": "경기도 군포시",
    "의왕": "경기도 의왕시",
    "성남": "경기도 성남시",
    "부천": "경기도 부천시",
    "김포": "경기도 김포시",
    "안양": "경기도 안양시",
    "이천": "경기도 이천시",
    "여주": "경기도 여주시",
    "광주": "경기도 광주시",
    "경기광주": "경기도 광주시",
    "인천": "인천광역시",
    "서울": "서울특별시",
    "대전": "대전광역시",
    "아산": "충청남도 아산시",
    "천안": "충청남도 천안시",
    "당진": "충청남도 당진시",
    "충남": "충청남도",
    "충북": "충청북도",
    "진천": "충청북도 진천군",
    "음성": "충청북도 음성군",
}


def _mr_region_geocode_prefix(region: str) -> str:
    r = _s(region)
    if not r or r in ("미분류",):
        return ""
    if r in MR_REGION_GEOCODE_PREFIX:
        return MR_REGION_GEOCODE_PREFIX[r]
    if _mr_addr_has_sigun(r) or r.endswith("도"):
        return r
    return f"경기도 {r}"


def _mr_kakao_query_strings(addr: str, region: str = "") -> list[str]:
    """짧은 공단길에 시·군이 없으면 지역을 앞에 붙인다."""
    clean = re.sub(r"\(.*?\)|\[.*?\]", "", addr or "")
    clean = clean.split(",")[0].strip()
    clean = re.sub(r"\s*외\s*\d+.*$", "", clean).strip()
    out: list[str] = []

    def add(q: str) -> None:
        q = re.sub(r"\s+", " ", q).strip()
        if q and q not in out:
            out.append(q)

    if not clean:
        return out
    spaced = re.sub(r"(로|길|리)(\d)", r"\1 \2", clean)
    prefix = ""
    if not _mr_addr_has_sigun(clean):
        prefix = _mr_region_geocode_prefix(region)
    if prefix:
        add(f"{prefix} {spaced}")
        add(f"{prefix} {clean}")
    add(spaced)
    add(clean)
    return out


def _mr_kakao_geocode_one(
    name: str,
    addr: str,
    key: str = MR_KAKAO_REST_KEY,
    region: str = "",
) -> tuple[float | None, float | None]:
    """지번·도로명 주소 검색. 상호만으로 검색하지 않음(엉뚱한 곳이 찍힘)."""
    queries = _mr_kakao_query_strings(addr, region)
    kinds_and_qs: list[tuple[str, str]] = []
    for q in queries:
        kinds_and_qs.append(("address", q))
        kinds_and_qs.append(("keyword", q))
    if not queries and name:
        kinds_and_qs.append(("keyword", name))
    for kind, q in kinds_and_qs:
        if not q:
            continue
        path = "address" if kind == "address" else "keyword"
        url = (
            f"https://dapi.kakao.com/v2/local/search/{path}.json?"
            + urllib.parse.urlencode({"query": q})
        )
        try:
            data = _mr_kakao_json(url, key)
            docs = data.get("documents") or []
            if not docs:
                continue
            lat = float(docs[0]["y"])
            lon = float(docs[0]["x"])
            if math.isfinite(lat) and math.isfinite(lon):
                return lat, lon
        except (urllib.error.URLError, TimeoutError, ValueError, KeyError, TypeError):
            continue
        except Exception:
            continue
    return None, None


def _mr_spread_duplicate_coords(points: list[dict]) -> list[dict]:
    """근사 좌표만 살짝 벌림. 카카오 주소 좌표는 그대로 둔다."""
    groups: dict[tuple[float, float], list[int]] = {}
    for i, p in enumerate(points):
        if str(p.get("how") or "") != "approx":
            continue
        try:
            key = (round(float(p["lat"]), 5), round(float(p["lon"]), 5))
        except (KeyError, TypeError, ValueError):
            continue
        groups.setdefault(key, []).append(i)
    for idxs in groups.values():
        if len(idxs) < 2:
            continue
        n = len(idxs)
        for k, i in enumerate(idxs):
            ang = (2.0 * math.pi * k) / n
            dist = 0.00018 * (1.0 + k // 8)
            points[i]["lat"] = float(points[i]["lat"]) + dist * math.cos(ang)
            points[i]["lon"] = float(points[i]["lon"]) + dist * math.sin(ang)
    return points


def _mr_geocode_survey_sites(rows: list[dict], *, budget: int = MR_MAP_GEOCODE_BUDGET) -> tuple[list[dict], dict]:
    """캐시 → (선택) 카카오 → 단지/지역 근사. 좌표가 없어도 목록에는 남긴다."""
    info = {"cache_hits": 0, "api_hits": 0, "approx": 0, "no_coord": 0, "budget_left": 0}
    if not rows:
        return [], info
    cache = _mr_load_geocode_cache()
    ours = {
        k: v
        for k, v in _mr_load_json_cache(MR_MAP_GEOCODE_FILE).items()
        if isinstance(k, str) and not str(k).startswith("Z")
    }
    dirty = False
    left = int(budget)
    points: list[dict] = []
    for row in rows:
        name = _s(row.get("name"))
        addr = _s(row.get("addr"))
        extra = row.get("extra") or {}
        lat, lon = _mr_cache_lookup_latlon(cache, name, addr)
        how = "none"
        if lat is not None:
            info["cache_hits"] += 1
            how = "cache"
        if lat is None and left > 0 and _mr_addr_looks_specific(addr):
            lat, lon = _mr_kakao_geocode_one(
                name, addr, region=_s(extra.get("지역"))
            )
            left -= 1
            info["api_hits"] += 1
            if lat is not None:
                how = "kakao"
                ours[_mr_geocode_cache_key(name, addr)] = {"lat": lat, "lon": lon}
                cache[_mr_geocode_cache_key(name, addr)] = {"lat": lat, "lon": lon}
                dirty = True
        if lat is None:
            lat, lon = _mr_approx_coords(
                addr,
                _s(extra.get("지역")),
                _s(extra.get("산업단지")),
            )
            info["approx"] += 1
            how = "approx"
        points.append(
            {
                "name": name,
                "addr": addr,
                "sup": _s(row.get("sup")),
                "lat": lat,
                "lon": lon,
                "how": how,
                "kind": "survey",
                "extra": extra,
            }
        )
    info["budget_left"] = left
    if dirty:
        _mr_save_geocode_cache(ours)
    return _mr_spread_duplicate_coords(points), info


def _mr_read_csv_df(path: str) -> pd.DataFrame:
    if not path or not os.path.isfile(path):
        return pd.DataFrame()
    for enc in ("utf-8-sig", "cp949", "euc-kr", "utf-8"):
        try:
            df = pd.read_csv(path, encoding=enc, dtype=str)
            df.columns = df.columns.astype(str).str.strip()
            return df.fillna("")
        except Exception:
            continue
    return pd.DataFrame()


def _mr_direct_client_rows() -> list[dict]:
    """카카오맵 탭 industry.csv — 직거래·충전소·대납. 거래종료는 제외."""
    ind = _mr_read_csv_df(MR_INDUSTRY_FILE)
    addr_df = _mr_read_csv_df(MR_ADDRESS_FILE)
    addr_map: dict[str, str] = {}
    if not addr_df.empty:
        nc = next((c for c in addr_df.columns if "거래처" in c or "상호" in c), None)
        ac = next((c for c in addr_df.columns if "주소" in c or "소재" in c), None)
        if nc and ac:
            for _, r in addr_df.iterrows():
                k = _s(r.get(nc))
                if k:
                    addr_map[k] = _s(r.get(ac))
    if ind.empty:
        return []
    nc = next((c for c in ind.columns if "거래처" in c or "상호" in c), None)
    lc = next((c for c in ind.columns if "분류" in c or "업종" in c), None)
    sc = next((c for c in ind.columns if "담당" in c), None)
    if not nc or not lc:
        return []
    out: list[dict] = []
    seen: set[str] = set()
    for _, r in ind.iterrows():
        name = _s(r.get(nc)).strip()
        label = _s(r.get(lc)).strip()
        kind = MR_KAKAO_CLIENT_KINDS.get(label)
        if not name or not kind:
            continue
        if name in seen:
            continue
        seen.add(name)
        out.append(
            {
                "name": name,
                "addr": addr_map.get(name, ""),
                "staff": _s(r.get(sc)) if sc else "",
                "kind": kind,
                "label": label,
            }
        )
    return out


def _mr_cache_lookup_direct(cache: dict, name: str, addr: str) -> tuple[float | None, float | None]:
    lat, lon = _mr_cache_lookup_latlon(cache, name, addr)
    if lat is not None:
        return lat, lon
    if name.startswith("Z"):
        lat, lon = _mr_cache_lookup_latlon(cache, name[1:], addr)
        if lat is not None:
            return lat, lon
    else:
        lat, lon = _mr_cache_lookup_latlon(cache, "Z" + name, addr)
        if lat is not None:
            return lat, lon
    want = _s(name)
    for k, v in (cache or {}).items():
        if not isinstance(k, str) or "||" not in k:
            continue
        head = k.split("||", 1)[0].strip()
        if head == want or head == "Z" + want or (head.startswith("Z") and head[1:] == want):
            lat, lon = _mr_hit_latlon(v)
            if lat is not None:
                return lat, lon
    return None, None


def _mr_direct_sites_for_map() -> tuple[list[dict], dict]:
    """직거래·충전소·대납 핀. 카카오맵 탭 캐시 좌표만 사용(시청 근사 금지)."""
    info = {
        "shown": 0,
        "skipped": 0,
        "total": 0,
        "direct": 0,
        "charger": 0,
        "proxy": 0,
    }
    rows = _mr_direct_client_rows()
    info["total"] = len(rows)
    if not rows:
        return [], info
    cache = _mr_load_geocode_cache()
    points: list[dict] = []
    for row in rows:
        name = _s(row.get("name"))
        addr = _s(row.get("addr"))
        lat, lon = _mr_cache_lookup_direct(cache, name, addr)
        if lat is None:
            info["skipped"] += 1
            continue
        staff = _s(row.get("staff"))
        kind = _s(row.get("kind")) or "direct"
        label = _s(row.get("label")) or MR_KIND_TAG.get(kind, kind)
        tag = MR_KIND_TAG.get(kind, "거래처")
        points.append(
            {
                "name": name,
                "addr": addr,
                "sup": staff,
                "lat": lat,
                "lon": lon,
                "how": "cache",
                "kind": kind,
                "extra": {
                    "담당자": staff,
                    "출처": f"{tag}(카카오맵)",
                    "분류": label,
                },
            }
        )
        if kind in info:
            info[kind] += 1
    info["shown"] = len(points)
    return points, info


def _mr_hp_gas_sites_for_map() -> tuple[list[dict], dict]:
    """인허가 충전소·판매점. 탭을 열 때는 파일을 받지 않는다.

    좌표는 「지금 갱신」이 저장한 위도·경도를 쓰고, 없으면 주소 근사 위치만 쓴다.
    """
    info = {"hp_charger": 0, "hp_sale": 0, "skipped": 0}
    if not os.path.isfile(MR_HP_GAS_FILE):
        return [], info
    try:
        df = pd.read_csv(MR_HP_GAS_FILE, encoding="utf-8-sig")
    except Exception:
        try:
            df = pd.read_csv(MR_HP_GAS_FILE, encoding="utf-8")
        except Exception:
            return [], info
    if df is None or df.empty:
        return [], info
    points: list[dict] = []
    for _, r in df.iterrows():
        label = _s(r.get("대분류"))
        kind = "hp_charger" if label == "충전소" else "hp_sale" if label == "판매점" else ""
        name = _s(r.get("사업장명"))
        if not kind or len(name) < 2:
            continue
        addr = _s(r.get("도로명주소")) or _s(r.get("지번주소"))
        how = "license"
        try:
            lat = float(r.get("위도"))
            lon = float(r.get("경도"))
        except (TypeError, ValueError):
            lat, lon = _mr_approx_coords(addr, _s(r.get("시도")), _s(r.get("시군구")))
            how = "approx"
        if not (math.isfinite(lat) and math.isfinite(lon)):
            info["skipped"] += 1
            continue
        if not (33.0 <= lat <= 39.6 and 124.0 <= lon <= 132.2):
            info["skipped"] += 1
            continue
        points.append(
            {
                "name": name,
                "addr": _s(r.get("도로명주소")) or _s(r.get("지번주소")),
                "sup": "",
                "lat": lat,
                "lon": lon,
                "how": how,
                "kind": kind,
                "extra": {
                    "출처": "고압가스인허가",
                    "업종": _s(r.get("업태")),
                    "비고": _s(r.get("영업상태")),
                },
            }
        )
        info[kind] += 1
    return points, info


def _mr_live_map_html(sites: list | None = None) -> str:
    """아이패드 GPS + 시장조사 업체 마커(화성공장 DB 제외)."""
    sites_js = json.dumps(sites or [], ensure_ascii=False).replace("<", "\\u003c")
    return f"""<!DOCTYPE html>
<html><head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no"/>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css"/>
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<style>
  html, body {{ margin:0; padding:0; height:100%; background:#f8fafc; font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif; }}
  #bar {{ display:flex; flex-wrap:wrap; gap:6px; align-items:center; padding:8px 10px; background:#fff; border-bottom:1px solid #e2e8f0; }}
  #bar button {{
    border:0; border-radius:10px; padding:10px 12px; font-size:14px; font-weight:700;
    min-height:44px; cursor:pointer; -webkit-tap-highlight-color:transparent;
  }}
  #start {{ background:#2563eb; color:#fff; }}
  #start.on {{ background:#059669; }}
  #follow, #base, #sat {{ background:#e2e8f0; color:#0f172a; }}
  #follow.on, #base.on, #sat.on {{ background:#1e293b; color:#fff; }}
  #status {{ font-size:12px; color:#334155; flex:1 1 180px; line-height:1.35; }}
  #findWrap {{ position:relative; flex:1 1 200px; min-width:160px; }}
  #find {{
    width:100%; box-sizing:border-box; min-height:44px; border-radius:10px;
    border:1px solid #cbd5e1; padding:8px 10px; font-size:14px;
  }}
  #findList {{
    display:none; position:absolute; z-index:1200; left:0; right:0; top:46px;
    max-height:240px; overflow-y:auto; background:#fff;
    border:1px solid #e2e8f0; border-radius:10px; box-shadow:0 8px 20px rgba(15,23,42,.12);
  }}
  #findList button {{
    display:block; width:100%; text-align:left; background:#fff; border:0;
    border-bottom:1px solid #f1f5f9; padding:10px 12px; font-size:14px; font-weight:600;
    min-height:40px; cursor:pointer;
  }}
  #findList button:active {{ background:#eff6ff; }}
  #legend {{ padding:4px 10px 6px; font-size:12px; color:#475569; }}
  #legend i {{ display:inline-block; width:10px; height:10px; border-radius:50%; margin:0 4px 0 8px; }}
  #map {{ width:100%; height:740px; }}
  #pickedBox {{ display:none; padding:6px 10px 8px; background:#fff; border-top:1px solid #e2e8f0; }}
  #pickedLine {{ font-size:13px; color:#0f172a; line-height:1.35; }}
  #pickedLine b {{ margin-right:6px; }}
  #extraWrap {{ margin-top:2px; }}
  #extraWrap summary {{ font-size:13px; font-weight:700; color:#64748b; cursor:pointer; list-style:none; }}
  #extraBody {{ font-size:12px; color:#334155; padding-top:4px; }}
  #extraBody div {{ margin:2px 0; }}
  #extraBody span {{ display:inline-block; min-width:64px; color:#64748b; }}
</style>
</head>
<body>
<div id="bar">
  <button id="start" type="button">아이패드 위치 따라가기</button>
  <button id="follow" class="on" type="button">따라가기 ON</button>
  <button id="base" class="on" type="button">일반</button>
  <button id="sat" type="button">위성</button>
  <div id="findWrap">
    <input id="find" type="search" placeholder="업체명 통합검색" autocomplete="off"/>
    <div id="findList"></div>
  </div>
  <span id="status">아이패드에서 파란 버튼을 누른 뒤 위치 권한을 허용하세요.</span>
</div>
<div id="legend"><i style="background:#2563eb"></i>내 위치(아이패드) <i style="background:#ea580c"></i>시장조사 주소 <i style="background:#94a3b8"></i>시장조사 근사 <i style="background:#7c3aed"></i>직거래 <i style="background:#0d9488"></i>충전소 <i style="background:#db2777"></i>대납 <i style="background:#b45309"></i>인허가 충전소 <i style="background:#15803d"></i>판매점 · 점을 누르면 상세</div>
<div id="map"></div>
<div id="pickedBox">
  <div id="pickedLine"></div>
  <details id="extraWrap"><summary>…</summary><div id="extraBody"></div></details>
</div>
<script>
(function () {{
  var DEFAULT_LAT = {MR_LIVE_MAP_DEFAULT_LAT};
  var DEFAULT_LON = {MR_LIVE_MAP_DEFAULT_LON};
  var VWORLD_BASE = {json.dumps(MR_VWORLD_BASE)};
  var VWORLD_SAT = {json.dumps(MR_VWORLD_SAT)};
  var VWORLD_HYBRID = {json.dumps(MR_VWORLD_HYBRID)};
  var map = L.map("map", {{ zoomControl: true }}).setView([DEFAULT_LAT, DEFAULT_LON], 12);
  map.createPane("mrSites");
  map.getPane("mrSites").style.zIndex = 650;
  map.getPane("mrSites").style.pointerEvents = "auto";
  var baseLayer = L.tileLayer(VWORLD_BASE, {{ maxZoom: 19, attribution: "VWorld" }}).addTo(map);
  var satLayer = L.tileLayer(VWORLD_SAT, {{ maxZoom: 19, attribution: "VWorld" }});
  var hybLayer = L.tileLayer(VWORLD_HYBRID, {{ maxZoom: 19, attribution: "VWorld" }});
  var marker = null;
  var accCircle = null;
  var follow = true;
  var watchId = null;
  var last = null;
  var usingSat = false;
  var sites = {sites_js};

  function setStatus(t) {{
    var el = document.getElementById("status");
    if (el) el.textContent = t;
  }}
  function geoFrom(win) {{
    try {{
      if (win && win.navigator && win.navigator.geolocation) return win.navigator.geolocation;
    }} catch (e0) {{}}
    return null;
  }}
  function getGeo() {{
    return geoFrom(window.parent) || geoFrom(window);
  }}
  function updateMarker(lat, lon, acc) {{
    var ll = [lat, lon];
    if (!marker) {{
      marker = L.circleMarker(ll, {{
        radius: 9, color: "#ffffff", weight: 2,
        fillColor: "#2563eb", fillOpacity: 1,
        interactive: false, bubblingMouseEvents: false
      }}).addTo(map);
      accCircle = L.circle(ll, {{
        radius: acc || 30, color: "#2563eb", weight: 1, fillOpacity: 0.12,
        interactive: false, bubblingMouseEvents: false
      }}).addTo(map);
    }} else {{
      marker.setLatLng(ll);
      accCircle.setLatLng(ll);
      accCircle.setRadius(Math.max(8, acc || 30));
    }}
    if (follow) {{
      var z = Math.max(map.getZoom(), 16);
      map.setView(ll, z, {{ animate: true }});
    }}
    setStatus("아이패드 · " + lat.toFixed(6) + ", " + lon.toFixed(6) + " · ±" + Math.round(acc || 0) + "m");
  }}
  function onPos(p) {{
    if (!p || !p.coords) return;
    var lat = p.coords.latitude;
    var lon = p.coords.longitude;
    var acc = p.coords.accuracy;
    last = {{ lat: lat, lon: lon, acc: acc, t: Date.now() }};
    try {{ window.parent.__mrGps = last; }} catch (e1) {{}}
    updateMarker(lat, lon, acc);
  }}
  function onErr(err) {{
    var code = err && err.code;
    var msg = "위치 오류";
    if (code === 1) msg = "위치 권한이 거부됨. 아이패드 설정 → 개인정보 보호 → 위치 서비스 → Safari 를 켜세요.";
    else if (code === 2) msg = "위치를 찾을 수 없습니다. 야외·GPS가 켜져 있는지 확인하세요.";
    else if (code === 3) msg = "위치 요청 시간 초과. 다시 눌러 주세요.";
    setStatus(msg);
  }}
  function goToMe() {{
    follow = true;
    var fb = document.getElementById("follow");
    if (fb) {{
      fb.classList.add("on");
      fb.textContent = "따라가기 ON";
    }}
    if (!last || last.lat == null || last.lon == null) return;
    updateMarker(last.lat, last.lon, last.acc);
    map.setView([last.lat, last.lon], Math.max(map.getZoom(), 16), {{ animate: true }});
  }}
  function startWatch() {{
    var geo = getGeo();
    if (!geo) {{
      setStatus("이 브라우저에서 위치를 쓸 수 없습니다. HTTPS(클라우드)로 아이패드에서 여세요.");
      return;
    }}
    if (watchId != null) {{
      try {{ geo.clearWatch(watchId); }} catch (e2) {{}}
      watchId = null;
    }}
    setStatus("아이패드 위치 요청 중…");
    document.getElementById("start").classList.add("on");
    document.getElementById("start").textContent = "아이패드 위치 추적 중";
    watchId = geo.watchPosition(onPos, onErr, {{
      enableHighAccuracy: true,
      maximumAge: 800,
      timeout: 20000
    }});
  }}
  function startParentWatch() {{
    try {{
      var geo = geoFrom(window.parent);
      if (!geo) return false;
      if (window.parent.__mrGpsWatch != null) {{
        try {{ geo.clearWatch(window.parent.__mrGpsWatch); }} catch (e3) {{}}
      }}
      window.parent.__mrGpsWatch = geo.watchPosition(function (p) {{
        if (!p || !p.coords) return;
        window.parent.__mrGps = {{
          lat: p.coords.latitude,
          lon: p.coords.longitude,
          acc: p.coords.accuracy,
          t: Date.now()
        }};
      }}, function () {{}}, {{
        enableHighAccuracy: true,
        maximumAge: 800,
        timeout: 20000
      }});
      return true;
    }} catch (e4) {{
      return false;
    }}
  }}
  function placeParentStartBtn() {{
    try {{
      var pdoc = window.parent && window.parent.document;
      if (!pdoc || pdoc.getElementById("mr-live-gps-start")) return;
      var nodes = pdoc.querySelectorAll("summary, [data-testid='stExpander'] p, [data-testid='stExpander'] span, details summary");
      var host = null;
      for (var i = 0; i < nodes.length; i++) {{
        if ((nodes[i].textContent || "").indexOf("현장 지도") !== -1) {{ host = nodes[i]; break; }}
      }}
      if (!host) return;
      var btn = pdoc.createElement("button");
      btn.id = "mr-live-gps-start";
      btn.type = "button";
      btn.textContent = "아이패드 위치 켜기";
      btn.style.cssText = "margin-left:8px;padding:8px 12px;border-radius:8px;border:0;background:#2563eb;color:#fff;font-size:13px;font-weight:700;cursor:pointer;min-height:36px;";
      btn.addEventListener("click", function (ev) {{
        ev.preventDefault();
        ev.stopPropagation();
        startParentWatch();
        startWatch();
        goToMe();
        btn.textContent = "아이패드 위치 추적 중";
        btn.style.background = "#059669";
      }}, true);
      host.appendChild(btn);
    }} catch (e5) {{}}
  }}
  function pullParentGps() {{
    try {{
      var g = window.parent && window.parent.__mrGps;
      if (g && g.lat != null && (!last || (g.t && g.t > last.t))) {{
        last = g;
        updateMarker(g.lat, g.lon, g.acc);
      }}
    }} catch (e6) {{}}
  }}
  document.getElementById("start").addEventListener("click", function () {{
    startParentWatch();
    startWatch();
    goToMe();
  }});
  document.getElementById("follow").addEventListener("click", function () {{
    follow = !follow;
    this.classList.toggle("on", follow);
    this.textContent = follow ? "따라가기 ON" : "따라가기 OFF";
    if (follow && last) updateMarker(last.lat, last.lon, last.acc);
  }});
  function setSat(on) {{
    usingSat = on;
    document.getElementById("sat").classList.toggle("on", on);
    document.getElementById("base").classList.toggle("on", !on);
    if (on) {{
      if (map.hasLayer(baseLayer)) map.removeLayer(baseLayer);
      satLayer.addTo(map);
      hybLayer.addTo(map);
    }} else {{
      if (map.hasLayer(satLayer)) map.removeLayer(satLayer);
      if (map.hasLayer(hybLayer)) map.removeLayer(hybLayer);
      baseLayer.addTo(map);
    }}
  }}
  document.getElementById("base").addEventListener("click", function () {{ setSat(false); }});
  document.getElementById("sat").addEventListener("click", function () {{ setSat(true); }});
  function esc(s) {{
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {{
      return {{ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }}[c];
    }});
  }}
  function showSite(p, mk) {{
    follow = false;
    var fb = document.getElementById("follow");
    fb.classList.remove("on");
    fb.textContent = "따라가기 OFF";
    var KIND_TAG = {{direct:"직거래", charger:"충전소", proxy:"대납", hp_charger:"인허가 충전소", hp_sale:"판매점"}};
    var KIND_COLOR = {{direct:"#7c3aed", charger:"#0d9488", proxy:"#db2777", hp_charger:"#b45309", hp_sale:"#15803d"}};
    var tag = KIND_TAG[p.kind] || "시장조사";
    var role = KIND_COLOR[p.kind] ? "담당자" : "공급사";
    var html = "<b>" + esc(tag) + " · " + esc(p.name) + "</b><br/>주소: " + esc(p.addr) + "<br/>" + role + ": " + esc(p.sup || "-");
    if (mk) {{ mk.bindPopup(html).openPopup(); }}
    if (p.lat != null && p.lon != null) {{
      map.setView([p.lat, p.lon], Math.max(map.getZoom(), 15), {{ animate: true }});
    }}
    var line = esc(p.name);
    if (p.addr) line += " · " + esc(p.addr);
    if (p.sup) line += " · " + esc(p.sup);
    document.getElementById("pickedLine").innerHTML = "<b>" + line + "</b>";
    document.getElementById("pickedBox").style.display = "block";
    var extra = p.extra || {{}};
    var keys = ["조사일","지역","산업단지","업종","사용가스","담당자","연락처","메일주소","비고","출처"];
    var lines = [];
    keys.forEach(function (k) {{
      var v = extra[k];
      if (v) lines.push("<div><span>" + esc(k) + "</span> " + esc(v) + "</div>");
    }});
    document.getElementById("extraBody").innerHTML = lines.join("") || "<div>추가 항목 없음</div>";
  }}
  (sites || []).forEach(function (p, i) {{
    p.id = String(i);
    if (p.lat == null || p.lon == null) return;
    var KIND_COLOR = {{direct:"#7c3aed", charger:"#0d9488", proxy:"#db2777", hp_charger:"#b45309", hp_sale:"#15803d"}};
    var fill = KIND_COLOR[p.kind] || ((p.how === "approx") ? "#94a3b8" : "#ea580c");
    var rad = (p.kind === "hp_charger" || p.kind === "hp_sale") ? 6 : (KIND_COLOR[p.kind] ? 8 : 10);
    var m = L.circleMarker([p.lat, p.lon], {{
      radius: rad, color: "#ffffff", weight: 1.5, fillColor: fill, fillOpacity: 0.95,
      pane: "mrSites", bubblingMouseEvents: true
    }}).addTo(map);
    p._marker = m;
    m.on("click", function () {{ showSite(p, m); }});
  }});
  var findBox = document.getElementById("find");
  var findList = document.getElementById("findList");
  function renderFind() {{
    var q = String(findBox.value || "").trim().toLowerCase();
    findList.innerHTML = "";
    if (!q) {{
      findList.style.display = "none";
      return;
    }}
    var hits = (sites || []).filter(function (p) {{
      return p.lat != null && String(p.name || "").toLowerCase().indexOf(q) !== -1;
    }});
    if (!hits.length) {{
      findList.style.display = "none";
      return;
    }}
    hits.forEach(function (p) {{
      var btn = document.createElement("button");
      btn.type = "button";
      btn.textContent = p.name;
      btn.addEventListener("click", function () {{
        showSite(p, p._marker || null);
      }});
      findList.appendChild(btn);
    }});
    findList.style.display = "block";
  }}
  findBox.addEventListener("input", renderFind);
  var CLIENT_KINDS = {{direct:1, charger:1, proxy:1, hp_charger:1, hp_sale:1}};
  var withLL = (sites || []).filter(function (p) {{
    return p.lat != null && p.lon != null && !CLIENT_KINDS[p.kind];
  }});
  if (!withLL.length) {{
    withLL = (sites || []).filter(function (p) {{ return p.lat != null && p.lon != null; }});
  }}
  if (withLL.length) {{
    var b = L.latLngBounds(withLL.map(function (p) {{ return [p.lat, p.lon]; }}));
    if (b.isValid()) map.fitBounds(b.pad(0.14));
  }}
  setTimeout(function () {{ try {{ map.invalidateSize(); }} catch (e8) {{}} }}, 250);
  placeParentStartBtn();
  setInterval(pullParentGps, 400);
  window.addEventListener("pagehide", function () {{
    try {{
      var b = window.parent.document.getElementById("mr-live-gps-start");
      if (b && b.parentNode) b.parentNode.removeChild(b);
    }} catch (e7) {{}}
  }});
}})();
</script>
</body></html>"""


def _mr_render_live_map_section() -> None:
    """시장조사 전용 현장 지도. 다른 탭 HTML·상태와 공유하지 않음."""
    with st.expander(MR_LIVE_MAP_EXPANDER, expanded=_mr_is_touch_ui()):
        st.caption(
            "위치는 **이 화면을 연 아이패드(또는 휴대폰) GPS**입니다. "
            "**화성공장 DB는 제외**합니다. "
            "주황·회색은 시장조사, "
            "**보라=직거래 · 청록=충전소 · 분홍=대납**(카카오맵 탭), "
            "**황갈=인허가 충전소 · 초록=판매점**입니다. "
            "옆 **업체명 통합검색**에 단어를 넣으면 그 글자가 들어간 업체명이 스크롤로 나오고, "
            "누르면 그 위치로 이동합니다."
        )
        sites: list[dict] = []
        try:
            with st.spinner("시장조사·거래처 위치 표시 중…"):
                df, _, _, _ = _mr_load_tab_bundle()
                raw_sites, skipped_empty = _mr_survey_sites_for_map(df)
                sites, geo_info = _mr_geocode_survey_sites(raw_sites)
                direct_sites, direct_info = _mr_direct_sites_for_map()
                hp_sites, hp_info = _mr_hp_gas_sites_for_map()
                sites = list(sites) + list(direct_sites) + list(hp_sites)
            client_kinds = {"direct", "charger", "proxy"}
            survey_n = sum(1 for s in sites if s.get("kind") not in client_kinds)
            exact_n = sum(
                1
                for s in sites
                if s.get("kind") not in client_kinds and s.get("how") in ("cache", "kakao")
            )
            st.caption(
                f"시장조사 {survey_n:,}곳 · "
                f"직거래 {direct_info.get('direct', 0):,} · "
                f"충전소 {direct_info.get('charger', 0):,} · "
                f"대납 {direct_info.get('proxy', 0):,} "
                f"(좌표없음 {direct_info.get('skipped', 0):,}) · "
                f"인허가 충전소 {hp_info.get('hp_charger', 0):,} · "
                f"판매점 {hp_info.get('hp_sale', 0):,} "
                f"(좌표없음 {hp_info.get('skipped', 0):,}) · "
                f"화성공장 DB 제외 · 주소없음 {skipped_empty:,} · "
                f"카카오주소 {exact_n:,} · "
                f"근사위치 {geo_info.get('approx', 0):,} "
                f"(주황=시장조사, 회색=근사, 보라=직거래, 청록=충전소, 분홍=대납, "
                f"황갈=인허가 충전소, 초록=판매점)"
            )
            if not hp_info.get("hp_charger") and not hp_info.get("hp_sale"):
                st.caption("인허가 충전소·판매점은 **충전소·판매점 지금 갱신**을 누르면 지도에 올라갑니다.")
        except Exception as e:
            st.warning(f"시장조사 위치를 불러오지 못했습니다: {e}")
        try:
            import streamlit.components.v1 as components

            components.html(_mr_live_map_html(sites), height=860, scrolling=False)
        except Exception as e:
            st.error(f"현장 지도를 불러오지 못했습니다: {e}")


def render_market_research_tab(latest_update_str: str = "") -> None:
    """시장조사 탭 UI."""
    st.markdown(
        "<div class='sub-header dashboard-tab-panel-head'>🔎 시장조사</div>",
        unsafe_allow_html=True,
    )
    st.caption("엑셀·직접입력 후 아래에서 검색하고 **적용**을 누르세요.")
    _mr_render_live_map_section()

    with st.expander("📁 엑셀 업로드", expanded=False):
        st.caption(
            "Google Drive › Desktop › 업무 › 시장조사 · "
            "파일을 `uploaded_cache/market_research/uploads/`에 저장한 뒤 목록에 합칩니다. "
            "양식이 다르면 아래 **파싱 형식**을 지정하세요."
        )
        with st.form("mr_upload_form", clear_on_submit=True):
            up_files = st.file_uploader(
                "엑셀 파일 (.xlsx)",
                type=["xlsx", "xls"],
                accept_multiple_files=True,
                key="mr_upload_files",
                help="여러 개 선택 가능. Cloud에서도 업로드한 파일은 앱 캐시에 남습니다.",
            )
            kind_labels = [f"{k} — {d}" for k, d in MR_UPLOAD_KINDS]
            kind_pick = st.selectbox(
                "파싱 형식",
                options=list(range(len(MR_UPLOAD_KINDS))),
                format_func=lambda i: kind_labels[i],
                key="mr_upload_kind_form",
            )
            up_go = st.form_submit_button(
                "저장하고 목록에 반영", type="primary", width="stretch"
            )
        if up_go:
            if not up_files:
                st.warning("파일을 선택한 뒤 다시 눌러 주세요.")
            else:
                kind = MR_UPLOAD_KINDS[int(kind_pick)][0]
                saved_n = 0
                errors: list[str] = []
                for uf in up_files:
                    try:
                        ent = save_uploaded_excel(uf, kind=kind)
                        # 바로 파싱 스모크 (실패해도 파일은 저장됨)
                        path = Path(MR_UPLOAD_DIR) / ent["filename"]
                        n_rec = len(_parse_by_kind(path, ent["kind"]))
                        saved_n += 1
                        if n_rec == 0:
                            errors.append(
                                f"{ent['original_name']}: 저장됨 · 파싱 0건 "
                                f"(형식을 바꿔 다시 올려 보세요)"
                            )
                        else:
                            st.success(
                                f"업로드: **{ent['original_name']}** → "
                                f"{ent['kind']} · {n_rec:,}건"
                            )
                    except Exception as e:
                        errors.append(f"{getattr(uf, 'name', '?')}: {e}")
                if saved_n:
                    _invalidate_mr_loaded()
                    if errors:
                        for msg in errors:
                            st.warning(msg)
                    st.rerun()
                elif errors:
                    for msg in errors:
                        st.error(msg)

        uploads = _load_upload_manifest()
        if uploads:
            st.markdown(f"**업로드된 파일** ({len(uploads)}건)")
            for ent in uploads[:12]:
                c_a, c_b = st.columns([5, 1])
                with c_a:
                    sz = ent.get("size") or 0
                    st.caption(
                        f"`{ent.get('uploaded_at', '')}` · "
                        f"**{ent.get('original_name', ent.get('filename'))}** · "
                        f"{ent.get('kind', '자동')} · "
                        f"{round(sz / 1024, 1)} KB"
                    )
                with c_b:
                    if st.button(
                        "삭제",
                        key=f"mr_up_del_{ent.get('id')}",
                        width="stretch",
                    ):
                        delete_uploaded_excel(str(ent.get("id")))
                        _invalidate_mr_loaded()
                        st.rerun()
            st.caption(f"저장 폴더: `{MR_UPLOAD_DIR}`")

    with st.expander("✍️ 새 시장조사 입력", expanded=False):
        with st.form("mr_new_entry_form", clear_on_submit=True):
            r1c1, r1c2, r1c3, r1c4 = st.columns([1.3, 0.85, 0.9, 1.1])
            with r1c1:
                name_in = st.text_input("업체명 *", placeholder="예: ○○엔지니어링")
            with r1c2:
                survey_date_in = st.date_input(
                    "조사일",
                    value=date.today(),
                    format="YYYY/MM/DD",
                    help="시장조사한 날짜. 아래 전체 조회·검색에서 이 날짜로 찾을 수 있습니다.",
                )
            with r1c3:
                region_in = st.selectbox(
                    "지역",
                    options=[""] + _region_choices(),
                    format_func=lambda x: "(주소로 자동)" if x == "" else x,
                )
            with r1c4:
                complex_in = st.selectbox(
                    "산업단지",
                    options=[""] + _complex_choices(),
                    format_func=lambda x: "(주소로 자동)" if x == "" else x,
                )
            addr_in = st.text_input(
                "주소 / 위치",
                placeholder="예: 경기도 화성시 팔탄면 …",
            )
            r2c1, r2c2, r2c3 = st.columns(3)
            with r2c1:
                industry_in = st.text_input("업종 / 생산품목")
            with r2c2:
                gas_in = st.text_input("사용가스", placeholder="예: LCO2, LN2")
            with r2c3:
                supplier_in = st.text_input("현 공급사")
            r3c1, r3c2 = st.columns(2)
            with r3c1:
                person_in = st.text_input("담당자")
            with r3c2:
                phone_in = st.text_input("연락처")
            note_in = st.text_area("비고", height=70)
            saved = st.form_submit_button("💾 저장하고 목록에 반영", type="primary")
        if saved:
            try:
                ent = add_manual_entry(
                    {
                        "업체명": name_in,
                        "지역": region_in,
                        "산업단지": complex_in,
                        "주소": addr_in,
                        "업종": industry_in,
                        "사용가스": gas_in,
                        "공급사": supplier_in,
                        "담당자": person_in,
                        "연락처": phone_in,
                        "비고": note_in,
                        "조사일": survey_date_in,
                    }
                )
                _invalidate_mr_loaded()
                st.success(
                    f"저장됨: **{ent['업체명']}** ({ent.get('지역') or '미분류'})  "
                    f"· 조사일 {ent.get('조사일') or '-'} · "
                    f"{ent.get('산업단지') or '단지미분류'} · 출처「{MR_MANUAL_SOURCE}」"
                )
                st.rerun()
            except ValueError as e:
                st.error(str(e))
            except Exception as e:
                st.error(f"저장 실패: {e}")

        manual = load_manual_entries()
        if manual:
            st.markdown(f"**최근 직접입력** ({len(manual)}건)")
            show_n = min(8, len(manual))
            for ent in manual[:show_n]:
                c_a, c_b = st.columns([5, 1])
                with c_a:
                    st.caption(
                        f"`{ent.get('조사일') or ent.get('saved_at', '')}` · "
                        f"**{ent.get('업체명', '')}** · "
                        f"{ent.get('지역', '')} · "
                        f"{ent.get('공급사', '') or '-'}"
                    )
                with c_b:
                    if st.button(
                        "삭제",
                        key=f"mr_del_{ent.get('id')}",
                        width="stretch",
                    ):
                        delete_manual_entry(str(ent.get("id")))
                        _invalidate_mr_loaded()
                        st.rerun()
            st.caption(
                f"저장 위치: `{MR_MANUAL_FILE}` "
                "(맥이면 Drive「시장조사/직접입력_시장조사.json」에도 복사)"
            )

    st.divider()
    _mr_loaded_panel(latest_update_str)