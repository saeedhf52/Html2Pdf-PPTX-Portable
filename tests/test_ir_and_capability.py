"""Phase 2 tests: CapabilityAnalyzer, RenderNode IR, and selector-decoupled extraction."""

from __future__ import annotations

import pathlib
import sys
import tempfile
import unittest

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src" / "html2pdf_pptx"))

from capability_analyzer import CapabilityAnalyzer  # noqa: E402
from cdp_engine import CdpSession, find_browser  # noqa: E402
from dom_extractor import EXTRACT_SLIDE_JS, build_render_slide  # noqa: E402
from render_model import CapabilityClass, RenderShape, RenderTable, RenderText  # noqa: E402


class TestCapabilityAndIR(unittest.TestCase):
    def setUp(self) -> None:
        self.analyzer = CapabilityAnalyzer()

    def test_explicit_data_export_overrides(self) -> None:
        cap, reason = self.analyzer.classify_element({"kind": "box", "exportHint": "raster"})
        self.assertEqual(cap, CapabilityClass.RASTER_FALLBACK)
        self.assertIn("raster", reason or "")

        cap, reason = self.analyzer.classify_element({"kind": "table", "exportHint": "native", "filter": "blur(2px)"})
        self.assertEqual(cap, CapabilityClass.TABLE_NATIVE)
        self.assertIsNone(reason)

    def test_css_effects_classification(self) -> None:
        self.assertEqual(
            self.analyzer.classify_element({"kind": "box", "backdropFilter": "blur(12px)", "hasTextDescendants": True})[0],
            CapabilityClass.BACKDROP_LAYER,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "box", "backdropFilter": "blur(12px)", "hasTextDescendants": False})[0],
            CapabilityClass.RASTER_FALLBACK,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "box", "filter": "drop-shadow(0 4px 8px black)"})[0],
            CapabilityClass.RASTER_FALLBACK,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "box", "mixBlendMode": "multiply"})[0],
            CapabilityClass.RASTER_FALLBACK,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "box", "clipPath": "polygon(0 0, 100% 0, 80% 100%)"})[0],
            CapabilityClass.RASTER_FALLBACK,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "box", "transform": "matrix3d(1,0,0,0,0,1,0,0,0,0,1,0,0,0,0,1)"})[0],
            CapabilityClass.RASTER_FALLBACK,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "box", "bgImage": "radial-gradient(circle, red, blue)", "hasTextDescendants": True})[0],
            CapabilityClass.BACKDROP_LAYER,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "text", "backgroundClip": "text"})[0],
            CapabilityClass.RASTER_FALLBACK,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "text", "textStrokeWidth": 1.5})[0],
            CapabilityClass.RASTER_FALLBACK,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "canvas"})[0],
            CapabilityClass.RASTER_FALLBACK,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "svg", "elementCount": 8})[0],
            CapabilityClass.SVG_NATIVE,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "svg", "hasFilter": True, "elementCount": 8})[0],
            CapabilityClass.RASTER_FALLBACK,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "img"})[0],
            CapabilityClass.IMAGE_NATIVE,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "table"})[0],
            CapabilityClass.TABLE_NATIVE,
        )
        self.assertEqual(
            self.analyzer.classify_element({"kind": "box", "bgColor": "rgb(255,255,255)"})[0],
            CapabilityClass.SHAPE_NATIVE,
        )

    def test_selector_decoupled_dom_extraction(self) -> None:
        html = """<!doctype html>
        <html lang="en"><head><meta charset="utf-8"><style>
        body { margin:0; width:1536px; height:864px; background:#f4f7f8; font-family: Arial, sans-serif; }
        .totally-custom-panel { position:absolute; left:80px; top:60px; width:500px; height:200px; background:#102B3A; border-radius:14px; padding:24px; color:#fff; }
        .arbitrary-heading { font-size:32px; font-weight:700; margin:0 0 12px 0; }
        .my-data-grid { position:absolute; left:80px; top:320px; width:600px; border-collapse:collapse; background:#fff; }
        .my-data-grid td, .my-data-grid th { border:1px solid #ccc; padding:8px; }
        </style></head><body>
        <section class="slide active" data-notes="Custom note payload">
          <div class="totally-custom-panel">
            <h1 class="arbitrary-heading">Zero Hardcoded Selectors</h1>
            <p>Extracted cleanly via computed CSS.</p>
          </div>
          <table class="my-data-grid">
            <tr><th>Metric</th><th>Value</th></tr>
            <tr><td>Latency</td><td>12ms</td></tr>
          </table>
        </section></body></html>"""
        browser = find_browser()
        with tempfile.TemporaryDirectory() as td:
            p = pathlib.Path(td) / "custom.html"
            p.write_text(html, encoding="utf-8")
            with CdpSession(browser) as cdp:
                cdp.call("Emulation.setDeviceMetricsOverride", {"width": 1536, "height": 864, "deviceScaleFactor": 1, "mobile": False})
                cdp._events.clear()
                cdp.call("Page.navigate", {"url": p.as_uri()})
                cdp.wait_for_event("Page.loadEventFired", timeout=20.0)
                raw = cdp.eval_js(EXTRACT_SLIDE_JS)
                self.assertIsInstance(raw, dict)
                self.assertEqual(raw.get("notes"), "Custom note payload")
                rslide = build_render_slide(
                    cdp, raw, 0, self.analyzer, 13.333333, 7.5, 1536, 864, mode="editable", capture_images=False
                )
                texts = [n for n in rslide.nodes if isinstance(n, RenderText)]
                shapes = [n for n in rslide.nodes if isinstance(n, RenderShape)]
                tables = [n for n in rslide.nodes if isinstance(n, RenderTable)]
                self.assertGreaterEqual(len(texts), 2)
                self.assertGreaterEqual(len(shapes), 1)
                self.assertEqual(len(tables), 1)
                joined = " ".join(r.text for t in texts for pr in t.paragraphs for r in pr.runs)
                self.assertIn("Zero Hardcoded Selectors", joined)


if __name__ == "__main__":
    unittest.main()
