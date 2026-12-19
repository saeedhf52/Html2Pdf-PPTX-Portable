"""Automated 15-scenario RTL benchmark suite across PDF Vector, PPTX Exact, Editable, and Hybrid."""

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
sys.path.insert(0, str(ROOT / "src" / "html2pdf_pptx"))

from cdp_engine import ConvertOptions, convert_html_detailed  # noqa: E402

BENCHMARK_HTML = ROOT / "tests" / "rtl_benchmark" / "rtl_15_scenarios.html"


def _read_and_validate_pptx(tc: unittest.TestCase, path: pathlib.Path, expected_slides: int) -> dict[str, str]:
    raw = path.read_bytes()
    xml_map: dict[str, str] = {}
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
        slides = [n for n in zf.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")]
        tc.assertEqual(len(slides), expected_slides, f"Expected {expected_slides} slides in {path.name}")
        for name in zf.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                data = zf.read(name)
                ET.fromstring(data)  # strict XML parse check
                xml_map[name] = data.decode("utf-8", errors="ignore")
    return xml_map


class TestRtlBenchmarkSuite(unittest.TestCase):
    def test_rtl_15_scenarios_across_all_four_modes(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            out_dir = pathlib.Path(td)

            # 1. Vector PDF
            pdf_out = out_dir / "rtl15.pdf"
            res_pdf = convert_html_detailed(
                ConvertOptions(input_path=BENCHMARK_HTML, output_path=pdf_out, output_format="pdf", render_type="vector")
            )
            self.assertEqual(res_pdf.page_count, 15)
            reader = PdfReader(str(pdf_out))
            self.assertEqual(len(reader.pages), 15)
            self.assertTrue(all((pg.extract_text() or "").strip() for pg in reader.pages))

            # 2. PPTX Exact
            exact_out = out_dir / "rtl15_exact.pptx"
            res_ex = convert_html_detailed(
                ConvertOptions(input_path=BENCHMARK_HTML, output_path=exact_out, output_format="pptx-exact", scale=1.5)
            )
            self.assertEqual(res_ex.page_count, 15)
            ex_xml = _read_and_validate_pptx(self, exact_out, 15)
            self.assertTrue(any("hyperlink" in v for k, v in ex_xml.items() if k.endswith(".rels")))
            self.assertTrue(any(k.startswith("ppt/notesSlides/") for k in ex_xml))

            # 3. PPTX Editable
            edit_out = out_dir / "rtl15_editable.pptx"
            res_ed = convert_html_detailed(
                ConvertOptions(
                    input_path=BENCHMARK_HTML,
                    output_path=edit_out,
                    output_format="pptx-editable",
                    font_fallback="Tahoma",
                    offline_strict=True,
                )
            )
            self.assertEqual(res_ed.page_count, 15)
            ed_xml = _read_and_validate_pptx(self, edit_out, 15)
            self._assert_ooxml_rtl_assertions(ed_xml)

            # 4. PPTX Hybrid + Fidelity Validation
            hyb_out = out_dir / "rtl15_hybrid.pptx"
            res_hyb = convert_html_detailed(
                ConvertOptions(
                    input_path=BENCHMARK_HTML,
                    output_path=hyb_out,
                    output_format="pptx-hybrid",
                    font_fallback="Tahoma",
                    offline_strict=True,
                    validate=True,
                )
            )
            self.assertEqual(res_hyb.page_count, 15)
            hyb_xml = _read_and_validate_pptx(self, hyb_out, 15)
            self._assert_ooxml_rtl_assertions(hyb_xml)
            self.assertIsNotNone(res_hyb.fidelity_report)
            self.assertGreater(res_hyb.fidelity_report["scores"]["structural_editability_score"], 75.0)
            self.assertIsNone(res_hyb.fidelity_report["scores"]["pixel_similarity_score"])

    def _assert_ooxml_rtl_assertions(self, xml_map: dict[str, str]) -> None:
        all_slides = "\n".join(v for k, v in xml_map.items() if k.startswith("ppt/slides/slide") and k.endswith(".xml"))
        all_rels = "\n".join(v for k, v in xml_map.items() if k.startswith("ppt/slides/_rels/"))

        # Structural RTL & font bindings
        self.assertIn('rtl="1"', all_slides)
        self.assertIn("<a:cs typeface=", all_slides)
        self.assertIn("<a:latin typeface=", all_slides)

        # Scenario tokens preserved cleanly across Unicode
        for expected in (
            "متن خالص فارسی",
            "نص عربي خالص",
            "Html2Pdf",
            "۰۱۲۳۴۵۶۷۸۹",
            "٠١٢٣٤٥٦٧٨٩",
            "1.2.0",
            "Hybrid",
            "Colored Bold English",
            "inner-42",
        ):
            self.assertIn(expected, all_slides, f"Missing expected benchmark token: {expected}")

        # Scenario 9: clickable external hyperlink relationship
        self.assertIn("https://github.com/saeedhf52/Html2Pdf-PPTX-Portable", all_rels)

        # Scenario 12: native RTL DrawingML table
        self.assertIn("<a:tbl>", all_slides)
        self.assertIn('<a:tblPr firstRow="1" bandRow="1" rtl="1"/>', all_slides)


if __name__ == "__main__":
    unittest.main()
