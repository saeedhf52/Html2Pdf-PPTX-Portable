"""Phase 3 tests: slide selection, preflight overflow/assets, auto-fit, and strict offline mode."""

from __future__ import annotations

import pathlib
import sys
import tempfile
import unittest

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src" / "html2pdf_pptx"))

from cdp_engine import CdpSession, find_browser  # noqa: E402
from preflight import (  # noqa: E402
    apply_auto_fit,
    parse_slide_selection,
    preflight_html_file,
    run_preflight_on_slide,
)


class TestPreflightAndOffline(unittest.TestCase):
    def test_parse_slide_selection(self) -> None:
        self.assertEqual(parse_slide_selection(None, 5), [0, 1, 2, 3, 4])
        self.assertEqual(parse_slide_selection("", 5), [0, 1, 2, 3, 4])
        self.assertEqual(parse_slide_selection("1,3-5,3", 9), [0, 2, 3, 4])
        self.assertEqual(parse_slide_selection("1,3-6,9", 10), [0, 2, 3, 4, 5, 8])
        with self.assertRaises(ValueError):
            parse_slide_selection("0", 5)
        with self.assertRaises(ValueError):
            parse_slide_selection("6", 5)
        with self.assertRaises(ValueError):
            parse_slide_selection("4-2", 5)
        with self.assertRaises(ValueError):
            parse_slide_selection("abc", 5)

    def test_preflight_overflow_and_auto_fit(self) -> None:
        html = """<!doctype html><html><head><meta charset="utf-8"><style>
        html, body { margin:0; width:1536px; height:864px; overflow:hidden; }
        .slide { width:1536px; height:864px; box-sizing:border-box; padding:40px; }
        .tall { height:980px; background:#eee; }
        </style></head><body>
        <section class="slide active"><div class="tall">Intentional vertical overflow</div></section>
        </body></html>"""
        browser = find_browser()
        with tempfile.TemporaryDirectory() as td:
            p = pathlib.Path(td) / "overflow.html"
            p.write_text(html, encoding="utf-8")
            with CdpSession(browser) as cdp:
                cdp.call("Emulation.setDeviceMetricsOverride", {"width": 1536, "height": 864, "deviceScaleFactor": 1, "mobile": False})
                cdp._events.clear()
                cdp.call("Page.navigate", {"url": p.as_uri()})
                cdp.wait_for_event("Page.loadEventFired", timeout=20.0)
                diag = run_preflight_on_slide(cdp, 0, overflow_tol_px=2)
                self.assertTrue(any(o["axis"] == "vertical" and o["overflowPx"] > 100 for o in diag["overflows"]))
                fit = apply_auto_fit(cdp, 0, overflow_tol_px=2, min_scale=0.72)
                self.assertIsNotNone(fit)
                self.assertLess(fit["applied_scale"], 0.95)
                self.assertLessEqual(fit["after_overflow_y_px"], 5)

    def test_preflight_broken_image_and_strict_offline(self) -> None:
        html = """<!doctype html><html><head><meta charset="utf-8"><style>
        body { margin:0; width:1536px; height:864px; }
        .slide { width:1536px; height:864px; }
        </style></head><body>
        <section class="slide active">
          <h1>Offline Test</h1>
          <img src="missing_local_file.png" alt="missing" />
          <img src="https://example.invalid/blocked-banner.png" alt="remote" />
          <img src="data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7" alt="ok" />
        </section>
        <section class="slide"><h1>Slide 2</h1></section>
        </body></html>"""
        with tempfile.TemporaryDirectory() as td:
            p = pathlib.Path(td) / "offline.html"
            p.write_text(html, encoding="utf-8")
            report = preflight_html_file(p, offline_strict=True, slides_spec="1")
            self.assertEqual(report.selected_slides, [1])
            self.assertFalse(report.passed)
            self.assertTrue(any("missing_local_file.png" in im["src"] for im in report.broken_images))
            self.assertTrue(any("example.invalid" in u for u in report.blocked_urls))


if __name__ == "__main__":
    unittest.main()
