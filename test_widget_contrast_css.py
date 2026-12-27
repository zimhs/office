"""다크 테마: 라디오·필 박스 안 글자 대비 (모든 탭 공통 CSS)."""
from __future__ import annotations

import unittest


class WidgetContrastCssTest(unittest.TestCase):
    def _shared_css(self) -> str:
        with open("app.py", encoding="utf-8") as f:
            src = f.read()
        return src.split("def inject_custom_css():", 1)[1].split(
            "def parse_date_series_robust", 1
        )[0]

    def test_radiogroup_is_not_white_on_dark_theme(self):
        css = self._shared_css()
        self.assertNotIn("background: white;", css)
        self.assertIn('[data-testid="stRadioGroup"]', css)
        self.assertIn("background: #1E293B !important;", css)
        self.assertIn("border: 1px solid #64748B !important;", css)

    def test_radio_option_text_is_light(self):
        css = self._shared_css()
        self.assertIn('[data-testid="stRadioOption"]', css)
        self.assertIn("color: #F8FAFC !important;", css)
        self.assertIn('[data-testid="stRadioOption"][data-selected="true"]', css)
        self.assertIn("color: #FFFFFF !important;", css)
        self.assertIn(
            '[data-testid="stTabs"] [role="tabpanel"]:not([hidden]) [data-testid="stRadioOption"] p',
            css,
        )

    def test_pills_and_captions_share_contrast(self):
        css = self._shared_css()
        self.assertIn('[data-testid="stButtonGroup"]', css)
        self.assertIn('[data-testid="stCaptionContainer"]', css)
        self.assertIn('[data-testid="stCheckbox"]', css)
        self.assertIn("background: #0369A1 !important;", css)


if __name__ == "__main__":
    unittest.main()
