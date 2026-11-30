"""업종 미분류 수동 지정 — 저장 후 미분류에서 빠짐."""
from __future__ import annotations

import os
from pathlib import Path

import pandas as pd

import app as dash_app


def test_merge_manual_industry_overrides_base():
    base = {"에이치엘비생명과학": "직납처"}
    manual = {"제이아이금속": "직납처", "에이치엘비생명과학": "충전소"}
    merged = dash_app._merge_industry_dict_with_manual(base, manual)
    assert merged["제이아이금속"] == "직납처"
    assert merged["에이치엘비생명과학"] == "충전소"  # manual wins


def test_save_manual_industry_removes_from_미분류(tmp_path, monkeypatch):
    cache = tmp_path / "uploaded_cache"
    cache.mkdir()
    monkeypatch.setattr(dash_app, "CACHE_DIR", str(cache))

    # seed industry.csv without target client
    pd.DataFrame(
        [{"거래처": "기존직납", "분류": "직납처", "영업담당자": "김혁수"}]
    ).to_csv(cache / "industry.csv", index=False, encoding="utf-8-sig")

    n = dash_app._save_manual_industry_assignments(
        {"신규미분류업체": "직납처"},
        staff_hints={"신규미분류업체": "김혁수"},
    )
    assert n >= 1

    manual = dash_app._load_manual_industry_map()
    assert manual["신규미분류업체"] == "직납처"

    ind = pd.read_csv(cache / "industry.csv", dtype=str)
    hit = ind[ind["거래처"].astype(str).str.strip() == "신규미분류업체"]
    assert len(hit) == 1
    assert hit.iloc[0]["분류"] == "직납처"

    # 미분류로 되돌리면 수동맵·industry 행에서 제거
    dash_app._save_manual_industry_assignments({"신규미분류업체": "미분류"})
    manual2 = dash_app._load_manual_industry_map()
    assert "신규미분류업체" not in manual2
    ind2 = pd.read_csv(cache / "industry.csv", dtype=str)
    assert "신규미분류업체" not in set(ind2["거래처"].astype(str).str.strip())


def test_industry_csv_still_maps_제이아이금속():
    path = Path(dash_app.CACHE_DIR) / "industry.csv"
    if not path.is_file():
        path = Path(__file__).resolve().parent / "uploaded_cache" / "industry.csv"
    assert path.is_file()
    with path.open("rb") as f:
        d = dash_app.load_industry_file(f.read())
    d = dash_app._merge_industry_dict_with_manual(d)
    assert d.get("제이아이금속") == "직납처"
