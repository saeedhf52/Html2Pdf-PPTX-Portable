"""Phase 5 & 6 tests: Corporate .pptx template injection and Fidelity Audit reports."""

from __future__ import annotations

import io
import json
import pathlib
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src" / "html2pdf_pptx"))

from cdp_engine import ConvertOptions, convert_html_detailed  # noqa: E402
from fidelity import compute_fidelity_report, format_fidelity_summary, load_fidelity_report  # noqa: E402
from pptx_builder import (  # noqa: E402
    ShapeItem,
    SlideSpec,
    TextParagraph,
    TextRun,
    build_pptx_bytes,
    build_pptx_from_slides_or_template,
)
from preflight import PreflightReport, PreflightWarning  # noqa: E402
from render_model import (  # noqa: E402
    BBox,
    CapabilityClass,
    RenderDocument,
    RenderFallbackImage,
    RenderSlide,
    RenderText,
    RenderTextParagraph,
    RenderTextRun,
)
from template_loader import TemplateValidationError, inspect_pptx_template  # noqa: E402


def _make_synthetic_corporate_template(path: pathlib.Path) -> None:
    """Create a valid .pptx template with a custom branded slideMaster footer."""
    base = build_pptx_bytes(
        [SlideSpec(bg_color="FFFFFF", shapes=[ShapeItem(x_in=1, y_in=1, w_in=5, h_in=1, name="SamplePlaceholder")])],
        slide_w_in=13.333333,
        slide_h_in=7.5,
        title="Corp Template",
    )
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base), "r") as zin, zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/slideMasters/slideMaster1.xml":
                xml_str = data.decode("utf-8").replace(
                    "</p:spTree>",
                    '<p:sp><p:nvSpPr><p:cNvPr id="99" name="CORP_FOOTER_LOGO"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                    '<p:spPr><a:xfrm><a:off x="0" y="6400000"/><a:ext cx="12192000" cy="400000"/></a:xfrm>'
                    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="102B3A"/></a:solidFill></p:spPr>'
                    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1000"/><a:t>ACME CORP CONFIDENTIAL</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>',
                )
                data = xml_str.encode("utf-8")
            zout.writestr(item.filename, data)
    path.write_bytes(out.getvalue())


class TestTemplateAndFidelity(unittest.TestCase):
    def test_corporate_template_injection_preserves_master(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tpl_path = pathlib.Path(td) / "corporate.pptx"
            _make_synthetic_corporate_template(tpl_path)

            info = inspect_pptx_template(tpl_path)
            self.assertAlmostEqual(info.slide_w_in, 13.333333, places=2)
            self.assertAlmostEqual(info.slide_h_in, 7.5, places=2)

            slides = [
                SlideSpec(
                    shapes=[
                        ShapeItem(
                            x_in=1, y_in=1, w_in=8, h_in=1.5,
                            paragraphs=[TextParagraph(runs=[TextRun(text="Generated Slide Content")], align="l", rtl=False)],
                        )
                    ],
                    notes="Template injected note",
                )
            ]
            out_bytes, warns = build_pptx_from_slides_or_template(slides, template_path=tpl_path)
            self.assertEqual(warns, [])

            with zipfile.ZipFile(io.BytesIO(out_bytes), "r") as zf:
                for name in zf.namelist():
                    if name.endswith(".xml") or name.endswith(".rels"):
                        ET.fromstring(zf.read(name))
                master_xml = zf.read("ppt/slideMasters/slideMaster1.xml").decode("utf-8")
                self.assertIn("ACME CORP CONFIDENTIAL", master_xml)
                slide_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
                self.assertIn("Generated Slide Content", slide_xml)
                self.assertIn("ppt/notesSlides/notesSlide1.xml", zf.namelist())

    def test_corrupt_template_falls_back_with_warning(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            bad = pathlib.Path(td) / "corrupt.pptx"
            bad.write_bytes(b"not a zip archive at all")
            with self.assertRaises(TemplateValidationError):
                inspect_pptx_template(bad)

            slides = [SlideSpec(bg_color="FFFFFF")]
            out_bytes, warns = build_pptx_from_slides_or_template(slides, template_path=bad)
            self.assertTrue(len(out_bytes) > 0)
            self.assertTrue(any("fallback" in w.lower() for w in warns))

    def test_fidelity_report_schema_and_honesty_policy(self) -> None:
        rslide = RenderSlide(
            index=0, width_px=1536, height_px=864, needs_backdrop=True,
            backdrop_reasons=["backdrop-filter effect"], strategy="hybrid-backdrop",
            nodes=[
                RenderFallbackImage(
                    node_id="bd", bbox=BBox(0, 0, 1536, 864),
                    capability=CapabilityClass.BACKDROP_LAYER,
                    fallback_reason="backdrop-filter effect", is_backdrop=True,
                ),
                RenderText(
                    node_id="t1", bbox=BBox(100, 100, 400, 60),
                    paragraphs=[RenderTextParagraph(runs=[RenderTextRun(text="Hello")])],
                ),
                RenderFallbackImage(
                    node_id="f1", bbox=BBox(600, 100, 200, 120),
                    capability=CapabilityClass.RASTER_FALLBACK,
                    fallback_reason="css filter effect", selector_hint="div.badge",
                ),
            ],
        )
        doc = RenderDocument(title="Test", slide_w_in=13.333333, slide_h_in=7.5, slides=[rslide])
        pf = PreflightReport(input_file="a.html", mode="slides", total_slides=1, selected_slides=[1])
        pf.warnings.append(PreflightWarning(slide=1, category="overflow", severity="error", message="overflow 40px"))

        rpt = compute_fidelity_report(
            input_file="a.html", output_file="a.pptx", output_format="pptx-hybrid",
            detected_mode="slides", page_count=1, output_size_bytes=12345,
            render_doc=doc, preflight=pf,
        )
        self.assertFalse(rpt["validation_passed"])
        self.assertIsNone(rpt["scores"]["pixel_similarity_score"])
        self.assertEqual(rpt["scores"]["structural_editability_score"], 50.0)
        self.assertEqual(rpt["element_coverage"]["text_native"], 1)
        self.assertEqual(rpt["element_coverage"]["raster_fallback"], 1)
        self.assertEqual(rpt["element_coverage"]["backdrop_layer"], 1)
        self.assertIn("Structural Editability Score: 50.0%", format_fidelity_summary(rpt))

    def test_convert_html_detailed_writes_fidelity_json(self) -> None:
        sample = ROOT / "examples" / "sample_slides.html"
        with tempfile.TemporaryDirectory() as td:
            out_pptx = pathlib.Path(td) / "out_hybrid.pptx"
            rpt_path = pathlib.Path(td) / "out_hybrid.fidelity.json"
            res = convert_html_detailed(
                ConvertOptions(
                    input_path=sample,
                    output_path=out_pptx,
                    output_format="pptx-hybrid",
                    validate=True,
                    report_path=rpt_path,
                )
            )
            self.assertTrue(out_pptx.is_file())
            self.assertTrue(rpt_path.is_file())
            loaded = load_fidelity_report(rpt_path)
            self.assertEqual(loaded["page_count"], res.page_count)
            self.assertEqual(loaded["output_format"], "pptx-hybrid")
            self.assertIsNone(loaded["scores"]["pixel_similarity_score"])
            self.assertIsInstance(json.dumps(loaded), str)


if __name__ == "__main__":
    unittest.main()
