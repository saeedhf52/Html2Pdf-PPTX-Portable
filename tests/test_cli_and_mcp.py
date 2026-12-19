"""Phase 7 tests: Power CLI (--json, exit codes, --batch, .md) and stdio MCP server."""

from __future__ import annotations

import json
import os
import pathlib
import subprocess
import sys
import tempfile
import unittest

ROOT = pathlib.Path(__file__).resolve().parents[1]
APP_PY = ROOT / "src" / "html2pdf_pptx" / "app.py"
MCP_PY = ROOT / "src" / "html2pdf_pptx" / "mcp_server.py"


class TestCliAndMcp(unittest.TestCase):
    def _run_app(self, *args: str) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            [sys.executable, str(APP_PY), *args],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=60,
        )

    def test_cli_json_and_exit_codes(self) -> None:
        sample = ROOT / "examples" / "sample_slides.html"
        with tempfile.TemporaryDirectory() as td:
            out_pptx = pathlib.Path(td) / "cli_out.pptx"
            proc = self._run_app(str(sample), "-o", str(out_pptx), "--format", "pptx-hybrid", "--validate", "--json", "--cli")
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            data = json.loads(proc.stdout)
            self.assertEqual(data["status"], "ok")
            self.assertEqual(data["output_format"], "pptx-hybrid")
            self.assertEqual(data["page_count"], 3)
            self.assertTrue(out_pptx.is_file())
            self.assertTrue(pathlib.Path(data["report_path"]).is_file())

            # Exit code 2 on missing input file
            proc_missing = self._run_app(str(pathlib.Path(td) / "nope.html"), "--json", "--cli")
            self.assertEqual(proc_missing.returncode, 2)

            # Exit code 2 on invalid slide range
            proc_bad_slides = self._run_app(str(sample), "-o", str(out_pptx), "--slides", "99", "--json", "--cli")
            self.assertEqual(proc_bad_slides.returncode, 2)

            # Exit code 3 on overflow fixture with --strict
            ov_html = pathlib.Path(td) / "ov.html"
            ov_html.write_text(
                '<!doctype html><html><head><style>body{margin:0}.slide{width:1536px;height:864px}.b{height:980px}</style></head>'
                '<body><section class="slide active"><div class="b">Overflow</div></section>'
                '<section class="slide"><p>Ok</p></section></body></html>',
                encoding="utf-8",
            )
            proc_strict = self._run_app(str(ov_html), "--preflight-only", "--strict", "--json", "--cli")
            self.assertEqual(proc_strict.returncode, 3, msg=proc_strict.stdout)

    def test_cli_markdown_and_batch(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            in_dir = pathlib.Path(td) / "in"
            out_dir = pathlib.Path(td) / "out"
            in_dir.mkdir()
            (in_dir / "deck.md").write_text(
                "# اسلاید اول\n\nتست مارک‌داون فارسی\n\n---\n\n## اسلاید دوم\n\n| ستون ۱ | ستون ۲ |\n|---|---|\n| الف | ب |\n",
                encoding="utf-8",
            )
            (in_dir / "doc.html").write_text(
                "<!doctype html><html><body><h1>Batch Doc</h1><p>Hello</p></body></html>",
                encoding="utf-8",
            )
            proc = self._run_app(str(in_dir), "-o", str(out_dir), "--batch", "--format", "pdf", "--json", "--cli")
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            data = json.loads(proc.stdout)
            self.assertEqual(data["count"], 2)
            self.assertTrue((out_dir / "deck.pdf").is_file())
            self.assertTrue((out_dir / "doc.pdf").is_file())

    def test_mcp_stdio_protocol_smoke(self) -> None:
        sample = ROOT / "examples" / "sample_slides.html"
        env = dict(os.environ)
        env["PYTHONPATH"] = str(ROOT / "src" / "html2pdf_pptx")
        with tempfile.TemporaryDirectory() as td:
            out_pptx = pathlib.Path(td) / "mcp_out.pptx"
            reqs = [
                {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2024-11-05"}},
                {"jsonrpc": "2.0", "method": "notifications/initialized"},
                {"jsonrpc": "2.0", "id": 2, "method": "tools/list"},
                {"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": "preflight_html", "arguments": {"html_path": str(sample)}}},
                {
                    "jsonrpc": "2.0",
                    "id": 4,
                    "method": "tools/call",
                    "params": {
                        "name": "convert_html",
                        "arguments": {"html_path": str(sample), "output_path": str(out_pptx), "format": "pptx-hybrid", "validate": True},
                    },
                },
                {
                    "jsonrpc": "2.0",
                    "id": 5,
                    "method": "tools/call",
                    "params": {"name": "inspect_fidelity", "arguments": {"report_path": str(out_pptx.with_suffix(".fidelity.json"))}},
                },
            ]
            stdin_payload = "\n".join(json.dumps(r) for r in reqs) + "\n"
            proc = subprocess.run(
                [sys.executable, str(MCP_PY)],
                input=stdin_payload,
                capture_output=True,
                text=True,
                encoding="utf-8",
                env=env,
                timeout=60,
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            lines = [ln.strip() for ln in proc.stdout.splitlines() if ln.strip()]
            resps = {json.loads(ln)["id"]: json.loads(ln) for ln in lines}

            self.assertIn(1, resps)
            self.assertEqual(resps[1]["result"]["serverInfo"]["name"], "html2pdf-pptx-portable")

            tool_names = {t["name"] for t in resps[2]["result"]["tools"]}
            self.assertEqual(tool_names, {"preflight_html", "convert_html", "inspect_fidelity"})

            self.assertFalse(resps[3]["result"]["isError"])
            pf_json = json.loads(resps[3]["result"]["content"][0]["text"])
            self.assertEqual(pf_json["total_slides"], 3)

            self.assertFalse(resps[4]["result"]["isError"])
            self.assertTrue(out_pptx.is_file())

            self.assertFalse(resps[5]["result"]["isError"])
            fid_json = json.loads(resps[5]["result"]["content"][0]["text"])
            self.assertIn("structural_editability_score", fid_json["scores"])


if __name__ == "__main__":
    unittest.main()
