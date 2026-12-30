"""품목·단가 분석 단가표: 밝은 품목명 칸에 어두운 글자를 쓴다."""
from __future__ import annotations

import unittest


class Tab3PriceItemContrastTest(unittest.TestCase):
    def test_price_item_name_uses_dark_text_on_light_cell(self):
        with open("app.py", encoding="utf-8") as f:
            src = f.read()
        fn = src.split("def render_tab3_dataframe_table(", 1)[1].split("\ndef ", 1)[0]
        price = fn.split('if table_kind == "price":', 1)[1].split("else:", 1)[0]
        self.assertIn('if col.name == "품목명"', price)
        self.assertIn("background-color:#FAFAFA", price)
        self.assertIn("color:#0F172A", price)


if __name__ == "__main__":
    unittest.main()
