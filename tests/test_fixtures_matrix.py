"""End-to-end verification matrix across all 11 mandatory HTML fixtures."""

from __future__ import annotations

import io
import pathlib
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

from pypdf import PdfReader

ROOT = pathlib.Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "tests" / "fixtures"
sys.path.insert(0, str(ROOT / "src" / "html2pdf_pptx"))

from cdp_engine import ConvertOptions, convert_html_detailed  # noqa: E402
from preflight import preflight_html_file  # noqa: E402


class TestFixturesMatrix(unittest.TestCase):
    def test_fixtures_01_to_07_and_09_hybrid_and_pdf(self) -> None:
        names = [
            "01_simple_presentation.html",
            "02_modern_css_glassmorphism.html",
            "03_pure_persian_arabic_rtl.html",
            "04_mixed_rtl_ltr_bidi.html",
            "05_unsupported_css_fallback.html",
            "06_tables_ltr_rtl.html",
            "07_inline_svg_simple_and_complex.html",
            "09_hyperlinks_and_speaker_notes.html",
        ]
        with tempfile.TemporaryDirectory() as td:
            out_dir = pathlib.Path(td)
            for fname in names:
                src = FIXTURES / fname
                self.assertTrue(src.is_file(), f"Missing fixture: {src}")

                out_pptx = out_dir / f"{src.stem}.pptx"
                res_p = convert_html_detailed(
                    ConvertOptions(input_path=src, output_path=out_pptx, output_format="pptx-hybrid", validate=True)
                )
                self.assertTrue(out_pptx.is_file())
                self.assertGreaterEqual(res_p.page_count, 1)
                with zipfile.ZipFile(io.BytesIO(out_pptx.read_bytes()), "r") as zf:
                    for zn in zf.namelist():
                        if zn.endswith(".xml") or zn.endswith(".rels"):
                            ET.fromstring(zf.read(zn))

                out_pdf = out_dir / f"{src.stem}.pdf"
                res_pdf = convert_html_detailed(
                    ConvertOptions(input_path=src, output_path=out_pdf, output_format="pdf", render_type="vector")
                )
                self.assertTrue(out_pdf.is_file())
                self.assertEqual(len(PdfReader(str(out_pdf)).pages), res_pdf.page_count)

    def test_fixture_08_broken_image_preflight(self) -> None:
        src = FIXTURES / "08_images_objectfit_and_broken.html"
        rpt = preflight_html_file(src)
        self.assertFalse(rpt.passed)
        self.assertTrue(any("nonexistent_image_404.png" in im["src"] for im in rpt.broken_images))

    def test_fixture_10_overflow_and_auto_fit(self) -> None:
        src = FIXTURES / "10_intentional_overflow.html"
        rpt = preflight_html_file(src)
        self.assertFalse(rpt.passed)
        self.assertTrue(any(w.category == "overflow" and w.severity == "error" for w in rpt.warnings))

        with tempfile.TemporaryDirectory() as td:
            out_pptx = pathlib.Path(td) / "autofit.pptx"
            res = convert_html_detailed(
                ConvertOptions(input_path=src, output_path=out_pptx, output_format="pptx-hybrid", auto_fit=True, validate=True)
            )
            self.assertTrue(out_pptx.is_file())
            self.assertIsNotNone(res.preflight_report)
            self.assertTrue(len(res.preflight_report.auto_fit_adjustments) >= 1)

    def test_fixture_11_document_a4_at_page(self) -> None:
        src = FIXTURES / "11_document_a4_at_page.html"
        with tempfile.TemporaryDirectory() as td:
            out_pdf = pathlib.Path(td) / "a4_doc.pdf"
            res = convert_html_detailed(ConvertOptions(input_path=src, output_path=out_pdf, output_format="pdf"))
            self.assertEqual(res.detected_mode, "document")
            self.assertEqual(res.page_count, 2)
            self.assertEqual(len(PdfReader(str(out_pdf)).pages), 2)


if __name__ == "__main__":
    unittest.main()
