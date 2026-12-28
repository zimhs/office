"""거래처 분석 주요 지표 — 주소록·사람인 공개 매출 파싱."""
from __future__ import annotations

import ast
import unittest


def _load_helpers():
    with open("app.py", encoding="utf-8") as f:
        src = f.read()
    tree = ast.parse(src)
    wanted = (
        "_normalize_client_name_for_address",
        "_fmt_public_won",
        "_parse_saramin_company_metrics",
        "_loc_tokens_for_match",
        "_biz_no_digits",
    )
    nodes = [
        n for n in tree.body
        if isinstance(n, ast.FunctionDef) and n.name in wanted
    ]
    names = {n.name for n in nodes}
    if set(wanted) != names:
        raise AssertionError(f"missing helpers: {set(wanted) - names}")
    import re
    import unicodedata

    ns = {"re": re, "unicodedata": unicodedata}
    exec(compile(ast.Module(body=nodes, type_ignores=[]), "app.py", "exec"), ns)
    ns["_src"] = src
    return ns


class Tab2CompanyIndicatorsTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.h = _load_helpers()

    def test_card_shows_indicator_rows(self):
        src = self.h["_src"]
        tab2 = src[src.index("with tab2:") : src.index("with tab3:")]
        self.assertIn("주요 지표", tab2)
        self.assertIn("국민연금 가입자", tab2)
        self.assertIn("고용보험 인원", tab2)
        self.assertIn("fetch_company_indicators(", tab2)
        self.assertIn("lookup_address_book_company(", tab2)

    def test_other_tabs_do_not_call_indicators(self):
        src = self.h["_src"]
        before = src[: src.index("with tab2:")]
        after = src[src.index("with tab3:") :]
        self.assertNotIn("_ind = fetch_company_indicators(", before)
        self.assertNotIn("fetch_company_indicators(", after)
        self.assertNotIn("lookup_address_book_company(", after)

    def test_won_format(self):
        self.assertEqual(self.h["_fmt_public_won"]("1434990000"), "14억 3,499만 원")
        self.assertEqual(self.h["_biz_no_digits"]("375-86-03507"), "3758603507")

    def test_saramin_poem_metrics(self):
        text = (
            "7 명 출처: 국민연금 사원수 14억 3,499만원 매출액 "
            "대표자명 이강희 주소 경기 시흥시 마유로10번길 41, 728호 지도보기 "
            "출처 : NICE평가정보 , 국민연금"
        )
        parsed = self.h["_parse_saramin_company_metrics"](text)
        self.assertEqual(parsed["revenue"], "14억 3,499만원")
        self.assertEqual(parsed["ceo"], "이강희")
        self.assertIn("시흥시", parsed["address"])
        self.assertTrue(parsed["nice"])

    def test_address_tokens_keep_city(self):
        tokens = self.h["_loc_tokens_for_match"]("경기도 시흥시 마유로10번길 41")
        self.assertIn("시흥시", tokens)


if __name__ == "__main__":
    unittest.main()
