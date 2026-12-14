"""탱크·기화기 스크린샷 행 정리."""
from equip_shot import (
    _clean_pressure,
    _clean_serial,
    dedupe_rows,
    rows_from_tokens,
)


def test_serial_fixes_common_ocr():
    assert _clean_serial("8080095") == "B080095"
    assert _clean_serial("B8080096") == "B080096"
    assert _clean_serial("2002-₩8-0079") == "2002-VN-0079"
    assert _clean_serial("BV-C-06-046") == "BY-C-06-046"
    assert _clean_serial("0S-200-405") == "DS-200-405"


def test_pressure_repairs_lost_decimal():
    assert _clean_pressure("231") == "2.3"
    assert _clean_pressure("294") == "2.94"
    assert _clean_pressure("1.?7") == "1.77"
    assert _clean_pressure("15") == "15"
    assert _clean_pressure("23") == "2.3"


def test_overlap_keeps_one_copy_and_real_neighbors():
    good = {
        "지사": "[광주]",
        "일련(제조)번호": "US-06-030",
        "형식": "대기식",
        "용량 (사양)": "200 Nm3/hr",
        "제조년월": "2006-02",
        "_src": "기화기2.png",
    }
    bad = {
        "지사": "[광주]",
        "일련(제조)번호": "US-06-080",
        "형식": "대기식",
        "용량 (사양)": "200 Nm3/hr",
        "제조년월": "2006-02",
        "_src": "기화기1.png",
    }
    twin_a = {
        "지사": "[울산]",
        "일련(제조)번호": "08110707",
        "형식": "대기식",
        "용량 (사양)": "500 Nm3/hr",
        "제조년월": "2008-12",
        "_src": "기화기2.png",
    }
    twin_b = {
        "지사": "[울산]",
        "일련(제조)번호": "08110709",
        "형식": "대기식",
        "용량 (사양)": "500 Nm3/hr",
        "제조년월": "2008-12",
        "_src": "기화기2.png",
    }
    rows = dedupe_rows([good, bad, twin_a, twin_b])
    serials = [row["일련(제조)번호"] for row in rows]
    assert serials.count("US-06-030") == 1
    assert "US-06-080" not in serials
    assert "08110707" in serials and "08110709" in serials


def test_tank_tokens_land_in_columns():
    tokens = [
        (0.02, 0.02, 0.04, "지사"),
        (0.12, 0.02, 0.12, "일련(제조)번호"),
        (0.31, 0.02, 0.04, "품목"),
        (0.38, 0.02, 0.04, "형식"),
        (0.44, 0.01, 0.07, "저장부피"),
        (0.53, 0.01, 0.07, "저장무게"),
        (0.62, 0.01, 0.07, "설계압력"),
        (0.71, 0.02, 0.07, "제조년월"),
        (0.83, 0.02, 0.07, "사용구분"),
        (0.95, 0.02, 0.04, "공유"),
        (0.006, 0.07, 0.056, "[마산]"),
        (0.080, 0.07, 0.12, "GICO-2022-043"),
        (0.30, 0.07, 0.03, "02"),
        (0.37, 0.07, 0.04, "입형"),
        (0.45, 0.07, 0.06, "3.900"),
        (0.54, 0.07, 0.05, "4,921"),
        (0.66, 0.07, 0.04, "1.76"),
        (0.71, 0.07, 0.07, "2022-05"),
        (0.80, 0.07, 0.08, "거래처 사용중"),
    ]
    rows = rows_from_tokens(tokens, "tank")
    assert len(rows) == 1
    row = rows[0]
    assert row["지사"] == "[아산]"
    assert row["일련(제조)번호"] == "GICO-2022-043"
    assert row["품목"] == "O2"
    assert row["형식"] == "입형"
    assert row["저장부피 (L)"] == "3,900"
    assert row["설계압력 (MPa)"] == "1.76"
    assert row["사용구분"] == "거래처 사용중"


if __name__ == "__main__":
    test_serial_fixes_common_ocr()
    test_pressure_repairs_lost_decimal()
    test_overlap_keeps_one_copy_and_real_neighbors()
    test_tank_tokens_land_in_columns()
    print("ok")
