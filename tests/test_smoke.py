"""Unit tests for Html2Pdf & PPTX Portable (no browser required)."""

from __future__ import annotations

import io
import pathlib
import sys
import unittest
import zipfile

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src" / "html2pdf_pptx"))

from app import _inspect_html_quick  # noqa: E402
from cdp_engine import _parse_css_rgba, _parse_linear_gradient  # noqa: E402
from i18n import LANG_META, STRINGS  # noqa: E402
from pptx_builder import ShapeItem, SlideSpec, TextParagraph, TextRun, build_pptx_bytes  # noqa: E402


class TestHtml2PdfPortable(unittest.TestCase):
    def test_i18n_key_parity(self) -> None:
        self.assertEqual(set(STRINGS.keys()), {"en", "fa", "ar"})
        self.assertEqual(set(LANG_META.keys()), {"en", "fa", "ar"})
        en_keys = set(STRINGS["en"].keys())
        for lang in ("fa", "ar"):
            self.assertEqual(set(STRINGS[lang].keys()), en_keys)
            for k, v in STRINGS[lang].items():
                self.assertTrue(v.strip(), f"Empty translation for {lang}.{k}")
    def test_inspect_html_quick_counts_only_slide_elements(self) -> None:
        sample = ROOT / "examples" / "sample_slides.html"
        slides, title = _inspect_html_quick(sample)
        self.assertEqual(slides, 3)
        self.assertIn("Html2Pdf", title)

    def test_css_color_and_gradient_parsers(self) -> None:
        hx, alpha = _parse_css_rgba("rgba(16, 43, 58, 0.5)")
        self.assertEqual(hx, "102B3A")
        self.assertEqual(alpha, 50000)

        stops, angle = _parse_linear_gradient("linear-gradient(120deg, rgb(16, 43, 58) 0%, rgb(29, 120, 128) 100%)")
        self.assertIsNotNone(stops)
        self.assertEqual(angle, 120.0)
        self.assertEqual(stops[0], (0, "102B3A"))
        self.assertEqual(stops[1], (100000, "1D7880"))

    def test_build_pptx_bytes_produces_valid_ooxml_zip(self) -> None:
        slide = SlideSpec(
            bg_color="F7F7F3",
            shapes=[
                ShapeItem(
                    x_in=1.0,
                    y_in=1.0,
                    w_in=8.0,
                    h_in=2.0,
                    geom="roundRect",
                    corner_adj=12000,
                    fill_color="FFFFFF",
                    line_color="C69A50",
                    paragraphs=[
                        TextParagraph(
                            runs=[TextRun(text="سلام تست", font_size_pt=20, bold=True, color="102B3A")],
                            align="r",
                            rtl=True,
                        )
                    ],
                )
            ],
            notes="Speaker note test",
        )
        raw = build_pptx_bytes([slide], title="Unit Test Deck")
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
            names = set(zf.namelist())
            self.assertIn("[Content_Types].xml", names)
            self.assertIn("ppt/presentation.xml", names)
            self.assertIn("ppt/slides/slide1.xml", names)
            self.assertIn("ppt/notesSlides/notesSlide1.xml", names)
            self.assertIn("سلام تست", zf.read("ppt/slides/slide1.xml").decode("utf-8"))

    def test_gui_init_all_languages(self) -> None:
        from app import Html2PdfApp

        for lang in ("en", "fa", "ar"):
            app = Html2PdfApp(lang=lang)
            app.root.update_idletasks()
            self.assertIn("pptx-hybrid", app._format_cards)
            app._show_about()
            app._last_about_dlg.update_idletasks()
            app._last_about_dlg.destroy()
            app.root.destroy()


if __name__ == "__main__":
    unittest.main()
