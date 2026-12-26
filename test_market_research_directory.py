"""시장조사 탭 — 대분류(시장조사/거래처/충전소/판매점) 종속 검색."""
from __future__ import annotations

import unittest

import pandas as pd

import market_research_cascade as mr_cascade
import market_research_tab as mr


def _row(
    name: str,
    *,
    cat: str = "시장조사",
    region: str = "화성",
    complex_name: str = "화성발안일반산업단지",
    addr: str = "경기도 화성시 팔탄면 발안로 1",
    gas: str = "LN2",
    note: str = "방문",
    factory: bool = False,
    survey_date: str = "2026-09-16",
) -> dict:
    search = " ".join([cat, name, addr, complex_name, gas, note, survey_date]).casefold()
    return {
        "대분류": cat,
        "업체명": name,
        "주소": addr,
        "지역": region,
        "산업단지": complex_name,
        "업종": "제조",
        "사용가스": gas,
        "공급사": "신일가스" if cat == "시장조사" else "",
        "담당자": "",
        "연락처": "",
        "비고": note,
        "출처": "고압가스인허가" if cat in mr.MR_DIRECTORY_CATS else "지역시장조사",
        "시트": cat,
        "조사일": survey_date,
        "_factory_only": factory,
        "_search": search,
    }


class MarketResearchDirectoryTest(unittest.TestCase):
    def test_kind_mapping(self):
        self.assertEqual(mr._hp_gas_kind("산업용용기충전"), "충전소")
        self.assertEqual(mr._hp_gas_kind("판매점"), "판매점")
        self.assertEqual(mr._hp_gas_kind("충전소"), "충전소")
        self.assertEqual(mr._hp_gas_kind(""), "")

    def test_filter_category_and_search(self):
        df = pd.DataFrame(
            [
                _row("조사가스"),
                _row("대승산업가스", cat="충전소", region="안성", complex_name="안성일반산업단지", addr="경기도 안성시 서운면 안성맞춤대로 114", gas="", note="제조 충전", survey_date=""),
                _row("한미가스", cat="판매점", region="안성", complex_name="미분류", addr="경기도 안성시 안성맞춤대로 1226", gas="", note="판매", survey_date=""),
                _row("공장만", factory=True),
            ]
        )
        all_rows = mr._filter_frame(
            df, regions=(), complexes=(), suppliers=(), query="", include_factory=False
        )
        self.assertEqual(set(all_rows["업체명"]), {"조사가스", "대승산업가스", "한미가스"})

        only_fill = mr._filter_frame(
            df,
            regions=(),
            complexes=(),
            suppliers=(),
            query="",
            include_factory=False,
            categories=("충전소",),
        )
        self.assertEqual(list(only_fill["업체명"]), ["대승산업가스"])

        by_region = mr._filter_frame(
            df,
            regions=("안성",),
            complexes=(),
            suppliers=(),
            query="",
            include_factory=False,
            categories=("충전소", "판매점"),
        )
        self.assertEqual(set(by_region["업체명"]), {"대승산업가스", "한미가스"})

        by_q = mr._filter_frame(
            df,
            regions=(),
            complexes=(),
            suppliers=(),
            query="안성 충전",
            include_factory=False,
        )
        self.assertEqual(list(by_q["업체명"]), ["대승산업가스"])

    def test_date_filter_keeps_directory_when_all(self):
        df = pd.DataFrame(
            [
                _row("조사가스", survey_date="2026-09-16"),
                _row("옛조사", survey_date="2026-08-01"),
                _row("대승산업가스", cat="충전소", survey_date=""),
            ]
        )
        view = mr._filter_frame(
            df,
            regions=(),
            complexes=(),
            suppliers=(),
            query="",
            include_factory=False,
            date_from="2026-09-01",
            date_to="2026-09-30",
        )
        self.assertEqual(set(view["업체명"]), {"조사가스", "대승산업가스"})

        only_survey = mr._filter_frame(
            df,
            regions=(),
            complexes=(),
            suppliers=(),
            query="",
            include_factory=False,
            date_from="2026-09-01",
            date_to="2026-09-30",
            categories=("시장조사",),
        )
        self.assertEqual(list(only_survey["업체명"]), ["조사가스"])

    def test_cascade_depends_on_category(self):
        df = pd.DataFrame(
            [
                _row("조사가스", region="화성", complex_name="화성발안일반산업단지"),
                _row(
                    "대승산업가스",
                    cat="충전소",
                    region="안성",
                    complex_name="안성일반산업단지",
                    addr="경기도 안성시 서운면",
                ),
                _row(
                    "부산판매",
                    cat="판매점",
                    region="부산",
                    complex_name="미분류",
                    addr="부산광역시 강서구",
                ),
            ]
        )
        idx = mr_cascade.build_cascade_index(df)
        self.assertEqual(mr_cascade.region_opts(idx, include_factory=False, category="시장조사"), ["화성"])
        self.assertEqual(mr_cascade.region_opts(idx, include_factory=False, category="충전소"), ["안성"])
        self.assertIn("부산", mr_cascade.region_opts(idx, include_factory=False, category="판매점"))
        all_regs = mr_cascade.region_opts(idx, include_factory=False, category="전체")
        self.assertEqual(set(all_regs), {"화성", "안성", "부산"})
        self.assertEqual(
            mr_cascade.complex_opts(idx, ["안성"], include_factory=False, category="충전소"),
            ["안성일반산업단지"],
        )
        self.assertEqual(
            mr_cascade.complex_opts(idx, ["화성"], include_factory=False, category="충전소"),
            [],
        )

    def test_map_skips_directory_rows(self):
        df = pd.DataFrame(
            [
                _row("조사가스"),
                _row("대승산업가스", cat="충전소"),
                _row("한미가스", cat="판매점"),
            ]
        )
        sites, skipped = mr._mr_survey_sites_for_map(df)
        self.assertEqual([s["name"] for s in sites], ["조사가스"])
        self.assertEqual(skipped, 0)

    def test_ui_has_category_first(self):
        src = open(mr.__file__, encoding="utf-8").read()
        self.assertIn('key="mr_w_cat"', src)
        self.assertIn("st.radio(", src)
        self.assertIn('"대분류"', src)
        self.assertLess(src.index('key="mr_w_cat"'), src.index('key="mr_w_region"'))
        self.assertIn("hp_gas_directory.csv", src)
        self.assertIn('key="mr_hp_gas_refresh"', src)
        self.assertIn("대분류 → 지역 → 산업단지 → 공급사 순으로 고른 뒤 **적용**을 누르세요.", src)
        self.assertIn("거래처", mr.MR_CATEGORIES)
        self.assertIn("메일주소", mr._MR_SHOW_COLS)

    def test_email_column_and_dashboard_client_category(self):
        import os
        import tempfile
        from unittest.mock import patch

        df = pd.DataFrame(
            [
                _row("지엠레이저", region="충남", addr="충남 당진시 송악읍 순성로 822-49"),
                _row("조사가스"),
                _row("한미가스", cat="판매점", region="안성", complex_name="미분류"),
            ]
        )
        with tempfile.TemporaryDirectory() as tmp:
            mail_path = os.path.join(tmp, "found_emails.csv")
            addr_path = os.path.join(tmp, "address.csv")
            sales_dir = os.path.join(tmp, "sales")
            os.makedirs(sales_dir)
            with open(mail_path, "w", encoding="utf-8-sig") as f:
                f.write("업체명,메일주소\n지엠레이저,aehui0222@naver.com\n")
            with open(addr_path, "w", encoding="utf-8-sig") as f:
                f.write("코드,사업체명,상호\n00498,지엠레이저,(주)지엠레이저\n")
            with open(os.path.join(sales_dir, "202612.csv"), "w", encoding="utf-8-sig") as f:
                f.write("거래처,품목명\n지엠레이저,N2\n한미가스,산소\n")
            with patch.object(mr, "MR_FOUND_EMAIL_FILE", mail_path), patch.object(
                mr, "MR_ADDRESS_FILE", addr_path
            ), patch.object(mr, "MR_SALES_DIR", sales_dir):
                out = mr.enrich_market_research_contacts(df)
        gm = out[out["업체명"] == "지엠레이저"].iloc[0]
        self.assertEqual(gm["대분류"], "거래처")
        self.assertEqual(gm["메일주소"], "aehui0222@naver.com")
        survey = out[out["업체명"] == "조사가스"].iloc[0]
        self.assertEqual(survey["대분류"], "시장조사")
        self.assertEqual(survey["메일주소"], "")
        sale = out[out["업체명"] == "한미가스"].iloc[0]
        self.assertEqual(sale["대분류"], "판매점")
        only_client = mr._filter_frame(
            out,
            regions=(),
            complexes=(),
            suppliers=(),
            query="",
            include_factory=False,
            categories=("거래처",),
        )
        self.assertEqual(list(only_client["업체명"]), ["지엠레이저"])
        idx = mr_cascade.build_cascade_index(out)
        self.assertEqual(
            mr_cascade.region_opts(idx, include_factory=False, category="거래처"),
            ["충남"],
        )

    def test_hp_gas_refresh_keeps_open_industrial_and_sales(self):
        import os
        import tempfile

        raw = (
            "사업장명,상세영업상태명,업태구분명,제조구분명,도로명주소,지번주소,인허가일자\n"
            "한국산업가스,영업중,제조,충전,경기도 화성시 팔탄면 1,경기도 화성시 팔탄면 1,2020-01-02\n"
            "서울CNG충전소,영업중,제조,충전,서울특별시 은평구 수색로 1,,2019-01-01\n"
            "극동도시가스,영업중,제조,충전,서울특별시 강남구 테헤란로 1,,2018-01-01\n"
            "안산소방서,영업중,제조,충전,경기도 안산시 단원구 1,,2017-01-01\n"
            "한미가스,영업중,판매,일반,경기도 안성시 안성맞춤대로 1226,,2016-01-01\n"
            "폐업가스,폐업,판매,일반,경기도 화성시 2,,2015-01-01\n"
        ).encode("cp949")
        frame = mr._hp_gas_directory_from_source(raw)
        self.assertEqual(list(frame["대분류"]), ["충전소", "판매점"])
        self.assertEqual(list(frame["사업장명"]), ["한국산업가스", "한미가스"])
        self.assertEqual(frame.iloc[0]["시도"], "경기도")
        self.assertEqual(frame.iloc[0]["시군구"], "화성시")
        with tempfile.TemporaryDirectory() as tmp:
            old_file = mr.MR_HP_GAS_FILE
            old_meta = mr.MR_HP_GAS_META
            old_dir = mr.MR_CACHE_DIR
            try:
                mr.MR_CACHE_DIR = tmp
                mr.MR_HP_GAS_FILE = os.path.join(tmp, "hp_gas_directory.csv")
                mr.MR_HP_GAS_META = os.path.join(tmp, "hp_gas_directory.meta.json")
                info = mr.refresh_hp_gas_directory(fetch=lambda: raw)
            finally:
                mr.MR_CACHE_DIR = old_dir
                mr.MR_HP_GAS_FILE = old_file
                mr.MR_HP_GAS_META = old_meta
        self.assertEqual(info["충전소"], 1)
        self.assertEqual(info["판매점"], 1)
        self.assertEqual(info["전체"], 2)

    def test_hp_gas_tm_lands_in_seoul_and_map_reads_it(self):
        import os
        import tempfile

        lat, lon = mr._hp_tm5174_to_wgs84(198615.744403, 452351.438382)
        self.assertAlmostEqual(lat, 37.574, places=2)
        self.assertAlmostEqual(lon, 126.985, places=2)
        raw = (
            "사업장명,상세영업상태명,업태구분명,제조구분명,도로명주소,지번주소,인허가일자,좌표정보(X),좌표정보(Y)\n"
            "한국산업가스,영업중,제조,충전,서울특별시 종로구 인사동길 35-4,,2002-09-06,198615.744403,452351.438382\n"
        ).encode("cp949")
        frame = mr._hp_gas_directory_from_source(raw)
        self.assertAlmostEqual(float(frame.iloc[0]["위도"]), 37.574, places=2)
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "hp_gas_directory.csv")
            frame.to_csv(path, index=False, encoding="utf-8-sig")
            old = mr.MR_HP_GAS_FILE
            try:
                mr.MR_HP_GAS_FILE = path
                sites, info = mr._mr_hp_gas_sites_for_map()
            finally:
                mr.MR_HP_GAS_FILE = old
        self.assertEqual(info["hp_charger"], 1)
        self.assertEqual(sites[0]["name"], "한국산업가스")
        self.assertEqual(sites[0]["kind"], "hp_charger")

    def test_directory_row_without_coords_is_still_searchable(self):
        import os
        import tempfile
        from unittest.mock import patch

        listed = (
            "대분류,사업장명,도로명주소,지번주소,시도,시군구,업태,제조구분,영업상태,인허가일자\n"
            "충전소,신진가스텍(주),대구광역시 서구 와룡로 430 (이현동),,대구광역시,서구,제조,충전,영업중,1982-06-22\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "hp_gas_directory.csv")
            with open(path, "w", encoding="utf-8-sig") as f:
                f.write(listed)
            old = mr.MR_HP_GAS_FILE
            try:
                mr.MR_HP_GAS_FILE = path
                with patch.object(mr, "_hp_gas_fetch_source", side_effect=AssertionError("탭 열기에서 받지 않음")):
                    sites, info = mr._mr_hp_gas_sites_for_map()
            finally:
                mr.MR_HP_GAS_FILE = old
        names = [s["name"] for s in sites]
        self.assertIn("신진가스텍(주)", names)
        self.assertEqual(info["hp_charger"], 1)
        self.assertTrue(33.0 <= sites[0]["lat"] <= 39.6)


if __name__ == "__main__":
    unittest.main()