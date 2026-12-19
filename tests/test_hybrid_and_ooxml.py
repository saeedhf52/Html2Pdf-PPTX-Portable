"""Phase 4 tests: Hybrid PPTX engine, native OOXML tables, svgBlip, and Strategy B backdrop separation."""

from __future__ import annotations

import io
import pathlib
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src" / "html2pdf_pptx"))

from cdp_engine import CdpSession, find_browser  # noqa: E402
from hybrid_engine import build_render_document, extract_render_slide_via_cdp  # noqa: E402
from pptx_builder import (  # noqa: E402
    SlideSpec,
    SvgItem,
    TableCellItem,
    TableItem,
    TextParagraph,
    TextRun,
    build_pptx_bytes,
    build_pptx_from_render_document,
)
from render_model import CapabilityClass, RenderSVG, RenderTable, RenderText  # noqa: E402

_TINY_PNG = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
    b"\x08\x06\x00\x00\x00\x1f\x15c4\x00\x00\x00\rIDATx\x9cc`\x00\x00\x00"
    b"\x02\x00\x01H\xaf\xa4q\x00\x00\x00\x00IEND\xaeB`\x82"
)


def _assert_valid_ooxml_zip(tc: unittest.TestCase, pptx_bytes: bytes) -> dict[str, bytes]:
    files: dict[str, bytes] = {}
    with zipfile.ZipFile(io.BytesIO(pptx_bytes), "r") as zf:
        for name in zf.namelist():
            data = zf.read(name)
            files[name] = data
            if name.endswith(".xml") or name.endswith(".rels"):
                ET.fromstring(data)  # raises ParseError on any malformed XML
    tc.assertIn("[Content_Types].xml", files)
    tc.assertIn("ppt/presentation.xml", files)
    return files


class TestHybridAndOOXML(unittest.TestCase):
    def test_ooxml_table_rtl_and_merged_cells(self) -> None:
        tbl = TableItem(
            x_in=1.0, y_in=1.5, w_in=10.0, h_in=3.0,
            rtl=True,
            col_widths_in=[3.0, 3.5, 3.5],
            row_heights_in=[0.8, 1.1, 1.1],
            rows=[
                [
                    TableCellItem(paragraphs=[TextParagraph(runs=[TextRun(text="عنوان ادغام‌شده")], align="ctr", rtl=True)], colspan=2, is_header=True, fill_color="102B3A"),
                    TableCellItem(paragraphs=[TextParagraph(runs=[TextRun(text="مقدار")], align="ctr", rtl=True)], is_header=True, fill_color="102B3A"),
                ],
                [
                    TableCellItem(paragraphs=[TextParagraph(runs=[TextRun(text="گروه الف")], rtl=True)], rowspan=2),
                    TableCellItem(paragraphs=[TextParagraph(runs=[TextRun(text="درآمد")], rtl=True)]),
                    TableCellItem(paragraphs=[TextParagraph(runs=[TextRun(text="۱۲۰")], rtl=True)]),
                ],
                [
                    TableCellItem(paragraphs=[TextParagraph(runs=[TextRun(text="سود")], rtl=True)]),
                    TableCellItem(paragraphs=[TextParagraph(runs=[TextRun(text="۴۵")], rtl=True)]),
                ],
            ],
        )
        raw = build_pptx_bytes([SlideSpec(bg_color="FFFFFF", tables=[tbl])], title="Table Test")
        files = _assert_valid_ooxml_zip(self, raw)
        sld = files["ppt/slides/slide1.xml"].decode("utf-8")
        self.assertIn("<a:tbl>", sld)
        self.assertIn('rtl="1"', sld)
        self.assertIn('gridSpan="2"', sld)
        self.assertIn('hMerge="1"', sld)
        self.assertIn('rowSpan="2"', sld)
        self.assertIn('vMerge="1"', sld)

    def test_ooxml_svg_blip_with_png_fallback(self) -> None:
        svg_xml = b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10" fill="#1D7880"/></svg>'
        svg_item = SvgItem(x_in=2.0, y_in=2.0, w_in=2.0, h_in=2.0, svg_bytes=svg_xml, png_bytes=_TINY_PNG)
        raw = build_pptx_bytes([SlideSpec(bg_color="FFFFFF", svgs=[svg_item])], title="SVG Test")
        files = _assert_valid_ooxml_zip(self, raw)
        ct = files["[Content_Types].xml"].decode("utf-8")
        sld = files["ppt/slides/slide1.xml"].decode("utf-8")
        self.assertIn('Extension="svg"', ct)
        self.assertIn("image/svg+xml", ct)
        self.assertIn("asvg:svgBlip", sld)
        self.assertTrue(any(k.endswith(".svg") for k in files))
        self.assertTrue(any(k.endswith(".png") for k in files))

    def test_hybrid_strategy_b_backdrop_tables_svg_and_canvas(self) -> None:
        html = """<!doctype html><html dir="rtl" lang="fa"><head><meta charset="utf-8"><style>
        html, body { margin:0; width:1536px; height:864px; overflow:hidden; font-family: Tahoma, Arial, sans-serif; }
        .slide { width:1536px; height:864px; position:relative; box-sizing:border-box; padding:48px;
          background: radial-gradient(circle at 20% 20%, #1d7880, #0d222e 70%); color:#fff; }
        .glass { background: rgba(255,255,255,0.12); backdrop-filter: blur(12px); border:1px solid rgba(255,255,255,0.2);
          border-radius:16px; padding:24px; width:640px; }
        table { border-collapse:collapse; width:640px; margin-top:24px; background:rgba(255,255,255,0.95); color:#102B3A; }
        th, td { border:1px solid #cbd5e1; padding:10px; }
        </style></head><body>
        <section class="slide active" data-notes="یادداشت هیبرید">
          <div class="glass">
            <h1>معماری ترکیبی Hybrid</h1>
            <p>متن قابل ویرایش روی پس‌زمینه شیشه‌ای با <span dir="ltr">backdrop-filter</span>.</p>
          </div>
          <table dir="rtl">
            <tr><th>شاخص</th><th>مقدار</th></tr>
            <tr><td>دقت</td><td>بالا</td></tr>
          </table>
          <svg id="simple-icon" width="60" height="60" viewBox="0 0 60 60" style="position:absolute;left:100px;top:60px;">
            <circle cx="30" cy="30" r="26" fill="#C69A50"/>
          </svg>
          <svg id="complex-icon" width="80" height="80" viewBox="0 0 80 80" style="position:absolute;left:200px;top:60px;">
            <defs><filter id="b"><feGaussianBlur stdDeviation="3"/></filter></defs>
            <rect x="10" y="10" width="60" height="60" fill="#1D7880" filter="url(#b)"/>
          </svg>
          <canvas id="chart" width="240" height="120" style="position:absolute;left:100px;top:460px;"></canvas>
          <div data-export="raster" style="position:absolute;left:400px;top:460px;width:160px;height:60px;background:#C69A50;color:#fff;padding:12px;">نشان رستر</div>
        </section>
        <script>
          const c = document.getElementById('chart').getContext('2d');
          c.fillStyle = '#29b6bf'; c.fillRect(10, 40, 50, 70); c.fillRect(80, 20, 50, 90);
        </script>
        </body></html>"""
        browser = find_browser()
        with tempfile.TemporaryDirectory() as td:
            p = pathlib.Path(td) / "hybrid.html"
            p.write_text(html, encoding="utf-8")
            with CdpSession(browser) as cdp:
                cdp.call("Emulation.setDeviceMetricsOverride", {"width": 1536, "height": 864, "deviceScaleFactor": 2.0, "mobile": False})
                cdp._events.clear()
                cdp.call("Page.navigate", {"url": p.as_uri()})
                cdp.wait_for_event("Page.loadEventFired", timeout=20.0)
                rslide = extract_render_slide_via_cdp(cdp, 0, 13.333333, 7.5, 1536, 864, mode="hybrid")
                self.assertTrue(rslide.needs_backdrop)
                self.assertIsNotNone(rslide.backdrop_png)
                self.assertEqual(rslide.strategy, "hybrid-backdrop")
                self.assertTrue(any(isinstance(n, RenderText) for n in rslide.nodes))
                self.assertTrue(any(isinstance(n, RenderTable) and n.rtl for n in rslide.nodes))
                self.assertTrue(any(isinstance(n, RenderSVG) for n in rslide.nodes))
                self.assertTrue(any(n.capability == CapabilityClass.RASTER_FALLBACK and "complex svg" in (n.fallback_reason or "") for n in rslide.nodes))
                self.assertTrue(any(n.fallback_reason == "explicit data-export=raster" for n in rslide.nodes))

                doc = build_render_document("Hybrid Test", 13.333333, 7.5, [rslide])
                pptx_bytes, warns = build_pptx_from_render_document(doc)
                self.assertEqual(warns, [])
                files = _assert_valid_ooxml_zip(self, pptx_bytes)
                sld = files["ppt/slides/slide1.xml"].decode("utf-8")
                self.assertIn("معماری ترکیبی", sld)
                self.assertIn("<a:tbl>", sld)
                self.assertIn("asvg:svgBlip", sld)
                self.assertIn("ppt/notesSlides/notesSlide1.xml", files)


if __name__ == "__main__":
    unittest.main()
