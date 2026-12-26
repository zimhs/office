"""시장조사 종속 필터용 사전 인덱스."""
from __future__ import annotations

import re

import pandas as pd

MR_CATEGORIES = ("전체", "시장조사", "거래처", "충전소", "판매점")
MR_DIRECTORY_CATS = frozenset({"충전소", "판매점"})


def extract_suppliers(series, *, limit: int = 300) -> list[str]:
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


def _empty_pack() -> dict:
    return {"cxr": {}, "cxa": [], "sr": {}, "src": {}, "sa": []}


def _pack(sub: pd.DataFrame) -> dict:
    if sub is None or sub.empty:
        return _empty_pack()
    cxr: dict[str, list[str]] = {}
    for r, g in sub.groupby("지역", sort=False):
        vals = {str(c) for c in g["산업단지"].dropna().unique() if str(c) and str(c) != "미분류"}
        cxr[str(r)] = sorted(vals)
    cxa = sorted({str(c) for c in sub["산업단지"].dropna().unique() if str(c) and str(c) != "미분류"})
    sr: dict[str, list[str]] = {}
    for r, g in sub.groupby("지역", sort=False):
        sr[str(r)] = extract_suppliers(g["공급사"], limit=300)
    src: dict[str, list[str]] = {}
    classified = sub[sub["산업단지"].astype(str) != "미분류"]
    if not classified.empty:
        for (r, c), g in classified.groupby(["지역", "산업단지"], sort=False):
            src[str(r) + "|" + str(c)] = extract_suppliers(g["공급사"], limit=200)
    return {"cxr": cxr, "cxa": cxa, "sr": sr, "src": src, "sa": extract_suppliers(sub["공급사"], limit=300)}


def _split_category(df: pd.DataFrame, cat: str) -> pd.DataFrame:
    if df is None or getattr(df, "empty", True):
        return df
    if "대분류" not in df.columns:
        return df if cat == "시장조사" else df.iloc[0:0]
    return df[df["대분류"].astype(str) == cat]


def build_cascade_index(df: pd.DataFrame) -> dict:
    if df is None or getattr(df, "empty", True):
        empty = _empty_pack()
        return {"survey": empty, "all": empty, "union": empty, "cat": {}}
    has_cat = "대분류" in df.columns
    survey_rows = _split_category(df, "시장조사") if has_cat else df
    if "_factory_only" in survey_rows.columns:
        survey = survey_rows.loc[~survey_rows["_factory_only"]]
    else:
        survey = survey_rows
    if "_factory_only" in df.columns:
        union = df.loc[~df["_factory_only"]]
    else:
        union = df
    cats: dict[str, dict] = {}
    for cat in ("시장조사", "거래처", "충전소", "판매점"):
        sub = _split_category(df, cat) if has_cat else (survey_rows if cat == "시장조사" else df.iloc[0:0])
        if cat in {"시장조사", "거래처"} and "_factory_only" in sub.columns:
            cats[cat] = {
                "survey": _pack(sub.loc[~sub["_factory_only"]]),
                "all": _pack(sub),
            }
        else:
            packed = _pack(sub)
            cats[cat] = {"survey": packed, "all": packed}
    return {
        "survey": _pack(survey),
        "all": _pack(df),
        "union": _pack(union),
        "cat": cats,
    }


def _pack_for(index: dict, category: str, include_factory: bool) -> dict:
    if not isinstance(index, dict):
        return _empty_pack()
    cat = (category or "").strip()
    if cat in MR_DIRECTORY_CATS or cat in {"시장조사", "거래처"}:
        node = (index.get("cat") or {}).get(cat) or {}
        if cat in {"시장조사", "거래처"}:
            pack = node.get("all" if include_factory else "survey")
        else:
            pack = node.get("all") or node.get("survey")
        return pack if isinstance(pack, dict) else _empty_pack()
    if include_factory:
        return index.get("all") or _empty_pack()
    return index.get("union") or index.get("survey") or _empty_pack()


def region_opts(index: dict, *, include_factory: bool, category: str = "") -> list[str]:
    pack = _pack_for(index, category, include_factory)
    keys = [str(k) for k in (pack.get("cxr") or {}).keys() if str(k)]
    return sorted(keys, key=lambda x: (x == "미분류", x))


def complex_opts(
    index: dict,
    regions: list[str],
    *,
    include_factory: bool,
    category: str = "",
) -> list[str]:
    pack = _pack_for(index, category, include_factory)
    if not regions:
        return list(pack.get("cxa") or [])
    out: set[str] = set()
    for r in regions:
        out.update(pack.get("cxr", {}).get(r, []))
    return sorted(out)


def supplier_opts(
    index: dict,
    regions: list[str],
    complexes: list[str],
    *,
    include_factory: bool,
    category: str = "",
) -> list[str]:
    pack = _pack_for(index, category, include_factory)
    if complexes:
        out: set[str] = set()
        regs = regions or list((pack.get("cxr") or {}).keys())
        src = pack.get("src") or {}
        for r in regs:
            for c in complexes:
                out.update(src.get(str(r) + "|" + str(c), []))
        return sorted(out)
    if regions:
        out2: set[str] = set()
        sr = pack.get("sr") or {}
        for r in regions:
            out2.update(sr.get(r, []))
        return sorted(out2)
    return list(pack.get("sa") or [])
