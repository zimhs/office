"""GSS 매출입집계를 채권.csv 순서로 맞춘다."""
from pathlib import Path

import pandas as pd

import gss_debt_link as gss


def _raw_block():
    return pd.DataFrame(
        [
            ["제목", None, None, None, None],
            ["거래처", None, "구분", "1월", "2월"],
            ["가스코아산(대창)", None, "이월", 330000, 330000],
            ["01", None, "매출", None, None],
            ["가스코아산(대창)", None, None, 100, 200],
            ["02", None, "수금", None, None],
            ["가스코아산(대창)", None, None, 50, 80],
            ["01", None, None, None, None],
            ["가스코아산(대창)", None, "잔액", 280000, 280120],
            ["02", None, None, None, None],
            ["2026-12-14 오전 7:40:08", None, "총매출", None, None],
        ]
    )


def test_shift_sales_and_collection_then_drop_code_rows():
    cleaned = gss.clean_gss_debt_frame(_raw_block())
    assert list(cleaned["구분"]) == ["이월", "매출", "수금", "잔액"]
    assert set(cleaned["거래처"]) == {"가스코아산(대창)"}
    assert "Unnamed" not in "".join(map(str, cleaned.columns))
    sales = cleaned.loc[cleaned["구분"] == "매출", ["1월", "2월"]].iloc[0]
    assert int(sales["1월"]) == 100
    assert int(sales["2월"]) == 200
    paid = cleaned.loc[cleaned["구분"] == "수금", "1월"].iloc[0]
    assert int(paid) == 50
    assert "총매출" not in set(cleaned["구분"])
    assert not cleaned["거래처"].astype(str).str.fullmatch(r"\d{1,2}").any()


def test_sync_overwrites_debt_csv(tmp_path: Path | None = None):
    root = tmp_path or Path("/tmp/gss_debt_link")
    if root.exists():
        import shutil

        shutil.rmtree(root)
    work = root / "업무"
    work.mkdir(parents=True)
    dest = root / "uproad" / "채권.csv"
    dest.parent.mkdir(parents=True)
    dest.write_text("old\n", encoding="utf-8")
    src = work / "psal2600.xls"
    # xls 엔진 없이 csv로 같은 표를 준다.
    _raw_block().to_csv(src.with_suffix(".csv"), index=False, header=False, encoding="utf-8-sig")
    result = gss.prepare_debt_csv(dest=dest, source=src.with_suffix(".csv"))
    assert result["ok"]
    assert Path(result["dest"]) == dest
    text = dest.read_text(encoding="utf-8-sig")
    assert text.splitlines()[0].startswith("거래처,구분,1월,2월")
    assert "old" not in text
    assert "가스코아산(대창)" in text
    import shutil

    shutil.rmtree(root)


def test_work_file_name_does_not_mix_debt_and_sales():
    root = Path("/tmp/gss_work_names")
    if root.exists():
        import shutil

        shutil.rmtree(root)
    work = root / "업무"
    work.mkdir(parents=True)
    (work / "psal2600_1.xls").write_bytes(b"a")
    (work / "psal2600_1 오전.xls").write_bytes(b"bb")
    (work / "psal2100_11.xls").write_bytes(b"c")
    (work / "psal2100_1.xls").write_bytes(b"d")
    assert gss.find_work_file("psal2600_1", [work]).name == "psal2600_1.xls"
    assert gss.find_work_file("psal2100_11", [work]).name == "psal2100_11.xls"
    import shutil

    shutil.rmtree(root)


def test_sales_csv_uses_the_month_in_the_sheet(tmp_path: Path | None = None):
    root = tmp_path or Path("/tmp/gss_sales_csv")
    if root.exists():
        import shutil

        shutil.rmtree(root)
    src = root / "psal2100_11.csv"
    src.parent.mkdir(parents=True, exist_ok=True)
    src.write_text("거래처 매출내역\n일자 : 2026년 12월 1일 ~ 2026년 12월 14일\n", encoding="utf-8-sig")
    dest = root / "out"
    result = gss.prepare_sales_csv(dest_dir=dest, source=src)
    assert result["ok"]
    assert result["name"] == "202612.csv"
    assert (dest / "202612.csv").is_file()
    import shutil

    shutil.rmtree(root)


def test_address_xls_becomes_address_csv(tmp_path: Path | None = None):
    root = tmp_path or Path("/tmp/gss_address_csv")
    if root.exists():
        import shutil

        shutil.rmtree(root)
    src = root / "주소.xls.csv"
    src.parent.mkdir(parents=True, exist_ok=True)
    src.write_text(
        "거래처 현황,,\n"
        "코드,사업체명,주소\n"
        "00540,가스코아산(대창),경기도 시흥시 공단1대로 391\n",
        encoding="utf-8-sig",
    )
    dest = root / "uproad" / "주소.csv"
    result = gss.prepare_address_csv(dest=dest, source=src)
    assert result["ok"]
    assert result["name"] == "주소.csv"
    text = dest.read_text(encoding="utf-8-sig")
    assert "사업체명" in text
    assert "가스코아산(대창)" in text
    assert "경기도 시흥시 공단1대로 391" in text
    import shutil

    shutil.rmtree(root)


if __name__ == "__main__":
    test_shift_sales_and_collection_then_drop_code_rows()
    test_sync_overwrites_debt_csv()
    test_work_file_name_does_not_mix_debt_and_sales()
    test_sales_csv_uses_the_month_in_the_sheet()
    test_address_xls_becomes_address_csv()
    print("ok")
