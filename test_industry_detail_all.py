"""업종 상세 파보기 — 업종(전체) 거래처 옵션."""
from __future__ import annotations

import pandas as pd

import app as dash_app


def test_industry_all_client_label_and_options():
    assert dash_app._industry_all_client_label("가스코아산") == "가스코아산(전체)"
    opts = dash_app._industry_detail_client_options(
        "가스코아산", ["가스코아산(ATS)", "가스코아산(대창)", "가스코아산(ATS)"]
    )
    assert opts[0] == "가스코아산(전체)"
    assert opts[1:] == ["가스코아산(ATS)", "가스코아산(대창)"]


def test_industry_detail_target_df_sums_all_when_전체():
    df = pd.DataFrame(
        {
            "거래처": ["가스코아산(ATS)", "가스코아산(대창)", "가스코아산(ATS)"],
            "품목명": ["N2 (kg, Bulk)", "O2 (kg, Bulk)", "N2 (kg, Bulk)"],
            "매출액": [100, 200, 50],
            "출고량": [10, 20, 5],
        }
    )
    all_df = dash_app._industry_detail_target_df(df, "가스코아산", "가스코아산(전체)")
    assert len(all_df) == 3
    one = dash_app._industry_detail_target_df(df, "가스코아산", "가스코아산(ATS)")
    assert list(one["거래처"].unique()) == ["가스코아산(ATS)"]
    assert float(one["매출액"].sum()) == 150.0


def test_industry_item_user_clients_depends_on_item():
    df = pd.DataFrame(
        {
            "거래처": ["직납A", "직납B", "직납A", "직납C"],
            "품목명": ["AR (kg, Bulk)", "N2 (kg, Bulk)", "AR (kg, Bulk)", "AR (kg, Bulk)"],
            "매출액": [1, 2, 3, 4],
        }
    )
    users = dash_app._industry_item_user_clients(df, "AR (kg, Bulk)")
    assert users == ["직납A", "직납C"]
    opts = dash_app._industry_item_user_options("직납처", users)
    assert opts[0] == "직납처(전체)"
    assert opts[1:] == ["직납A", "직납C"]


def test_industry_item_user_search_list_is_usage_desc():
    df = pd.DataFrame(
        {
            "거래처": ["적은곳", "많은곳", "많은곳", "중간곳"],
            "품목명": ["N2 (kg, Bulk)"] * 4,
            "출고량": [2, 40, 15, 10],
            "매출액": [9, 1, 1, 1],
        }
    )
    users = dash_app._industry_item_user_clients(df, "N2 (kg, Bulk)")
    assert users == ["많은곳", "중간곳", "적은곳"]
    opts = dash_app._industry_item_user_options("직납처", users)
    assert opts == ["직납처(전체)", "많은곳", "중간곳", "적은곳"]
    assert dash_app._industry_item_user_view(opts, "")[0] == "직납처(전체)"
    assert dash_app._industry_item_user_view(opts, "곳") == opts
    assert dash_app._industry_item_user_view(opts, "많은") == ["직납처(전체)", "많은곳"]


def test_industry_csv_maps_제이아이금속_to_직납처():
    """AR Bulk 직납처 누락 방지 — 제이아이금속은 업체대분류에 직납처로 있어야 한다."""
    from pathlib import Path

    path = Path(__file__).resolve().parent / "uploaded_cache" / "industry.csv"
    assert path.is_file(), f"missing {path}"
    with path.open("rb") as f:
        industry_dict = dash_app.load_industry_file(f.read())
    assert industry_dict.get("제이아이금속") == "직납처"

    # 직납처 범위에 제이아이금속 AR이 있으면 사용 거래처 목록에 포함
    df = pd.DataFrame(
        {
            "거래처": ["라쿨 주식회사(구.신정우)", "제이아이금속", "케이디피주식회사(구.한국다이아몬드)"],
            "품목명": ["AR (kg, Bulk)", "AR (kg, Bulk)", "N2 (kg, Bulk)"],
            "업종": ["직납처", "직납처", "직납처"],
        }
    )
    scope = df[df["업종"] == "직납처"]
    users = dash_app._industry_item_user_clients(scope, "AR (kg, Bulk)")
    assert "제이아이금속" in users
