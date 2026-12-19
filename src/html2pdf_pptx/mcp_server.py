"""Lightweight zero-dependency stdio MCP (Model Context Protocol) server for Html2Pdf & PPTX Portable.

Exposes three focused local tools for AI coding agents (Antigravity, Claude Code, Cursor, Gemini CLI):
  - preflight_html
  - convert_html
  - inspect_fidelity
"""

from __future__ import annotations

import json
import pathlib
import sys
from typing import Any

from cdp_engine import ConvertOptions, convert_html_detailed
from fidelity import format_fidelity_summary, load_fidelity_report
from preflight import preflight_html_file

SERVER_NAME = "html2pdf-pptx-portable"
SERVER_VERSION = "1.2.0"

TOOLS_SPEC: list[dict[str, Any]] = [
    {
        "name": "preflight_html",
        "description": "Inspect an HTML presentation or document for vertical/horizontal overflow, broken images, failed web fonts, and blocked external URLs before exporting.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "html_path": {"type": "string", "description": "Absolute or relative path to the input HTML file."},
                "slide_size": {"type": "string", "enum": ["16:9", "16:10", "4:3"], "default": "16:9"},
                "offline_strict": {"type": "boolean", "default": False},
            },
            "required": ["html_path"],
        },
    },
    {
        "name": "convert_html",
        "description": "Convert a local HTML file to Vector PDF, 2x Screenshot PDF, PPTX Exact, PPTX Editable, or flagship PPTX Hybrid (with optional preflight auto-fit, template injection, strict offline mode, and fidelity report).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "html_path": {"type": "string", "description": "Path to input HTML file."},
                "output_path": {"type": "string", "description": "Optional output file path (.pdf or .pptx)."},
                "format": {
                    "type": "string",
                    "enum": ["pdf", "pptx-exact", "pptx-editable", "pptx-hybrid"],
                    "default": "pptx-hybrid",
                },
                "mode": {"type": "string", "enum": ["auto", "slides", "document"], "default": "auto"},
                "template": {"type": "string", "description": "Optional path to corporate .pptx template."},
                "auto_fit": {"type": "boolean", "default": False},
                "offline_strict": {"type": "boolean", "default": False},
                "validate": {"type": "boolean", "default": True},
                "slides": {"type": "string", "description": "Optional 1-based slide subset, e.g. '1,3-6,9'."},
                "font_fallback": {"type": "string", "description": "Optional local RTL fallback font family name."},
            },
            "required": ["html_path"],
        },
    },
    {
        "name": "inspect_fidelity",
        "description": "Load a generated *.fidelity.json audit report and return structured editability metrics and actionable warnings for self-correction.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "report_path": {"type": "string", "description": "Path to the *.fidelity.json file."},
            },
            "required": ["report_path"],
        },
    },
]


def _handle_tool_call(name: str, args: dict[str, Any]) -> tuple[dict[str, Any], bool]:
    try:
        if name == "preflight_html":
            html_path = pathlib.Path(str(args["html_path"]))
            slide_size = str(args.get("slide_size") or "16:9")
            offline_strict = bool(args.get("offline_strict", False))
            rpt = preflight_html_file(html_path, slide_ratio=slide_size, offline_strict=offline_strict)
            return rpt.to_dict(), False

        if name == "convert_html":
            html_path = pathlib.Path(str(args["html_path"])).resolve()
            fmt = str(args.get("format") or "pptx-hybrid")
            default_ext = ".pptx" if fmt.startswith("pptx") else ".pdf"
            out_arg = str(args.get("output_path") or "").strip()
            out_path = pathlib.Path(out_arg).resolve() if out_arg else html_path.with_suffix(default_ext)
            tpl_arg = str(args.get("template") or "").strip()
            opts = ConvertOptions(
                input_path=html_path,
                output_path=out_path,
                output_format=fmt,
                mode=str(args.get("mode") or "auto"),
                template_path=pathlib.Path(tpl_arg) if tpl_arg else None,
                auto_fit=bool(args.get("auto_fit", False)),
                offline_strict=bool(args.get("offline_strict", False)),
                validate=bool(args.get("validate", True)),
                slides=str(args.get("slides") or "").strip() or None,
                font_fallback=str(args.get("font_fallback") or "").strip() or None,
            )
            res = convert_html_detailed(opts)
            payload = {
                "output_path": str(res.output_path),
                "page_count": res.page_count,
                "detected_mode": res.detected_mode,
                "report_path": str(res.report_path) if res.report_path else None,
                "warnings": res.warnings,
                "summary": format_fidelity_summary(res.fidelity_report) if res.fidelity_report else None,
                "fidelity": res.fidelity_report,
            }
            return payload, False

        if name == "inspect_fidelity":
            rpt_path = pathlib.Path(str(args["report_path"]))
            data = load_fidelity_report(rpt_path)
            return {
                "validation_passed": data.get("validation_passed"),
                "output_format": data.get("output_format"),
                "scores": data.get("scores"),
                "element_coverage": data.get("element_coverage"),
                "warnings": data.get("warnings"),
                "summary": format_fidelity_summary(data),
            }, False

        return {"error": f"Unknown tool: {name}"}, True
    except Exception as exc:
        return {"error": str(exc)}, True


def _write_message(msg: dict[str, Any], use_content_length: bool) -> None:
    raw = json.dumps(msg, ensure_ascii=False).encode("utf-8")
    if use_content_length:
        header = f"Content-Length: {len(raw)}\r\n\r\n".encode("ascii")
        sys.stdout.buffer.write(header + raw)
    else:
        sys.stdout.buffer.write(raw + b"\n")
    sys.stdout.buffer.flush()


def _read_message() -> tuple[dict[str, Any] | None, bool]:
    """Read one JSON-RPC message (supports both Content-Length framing and newline-delimited JSON)."""
    line = sys.stdin.buffer.readline()
    if not line:
        return None, False
    stripped = line.strip()
    if not stripped:
        return _read_message()

    if stripped.lower().startswith(b"content-length:"):
        length = int(stripped.split(b":", 1)[1].strip())
        while True:
            hdr = sys.stdin.buffer.readline()
            if not hdr or hdr in (b"\r\n", b"\n"):
                break
        body = sys.stdin.buffer.read(length)
        return json.loads(body.decode("utf-8")), True

    return json.loads(stripped.decode("utf-8")), False


def handle_rpc_request(req: dict[str, Any]) -> dict[str, Any] | None:
    method = req.get("method")
    req_id = req.get("id")
    params = req.get("params") or {}

    if method == "notifications/initialized":
        return None
    if method == "initialize":
        proto = params.get("protocolVersion") or "2024-11-05"
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": {
                "protocolVersion": proto,
                "capabilities": {"tools": {}},
                "serverInfo": {"name": SERVER_NAME, "version": SERVER_VERSION},
            },
        }
    if method == "ping":
        return {"jsonrpc": "2.0", "id": req_id, "result": {}}
    if method == "tools/list":
        return {"jsonrpc": "2.0", "id": req_id, "result": {"tools": TOOLS_SPEC}}
    if method == "tools/call":
        tname = str(params.get("name") or "")
        targs = params.get("arguments") or {}
        payload, is_err = _handle_tool_call(tname, targs)
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": {
                "content": [{"type": "text", "text": json.dumps(payload, ensure_ascii=False, indent=2)}],
                "isError": is_err,
            },
        }
    if req_id is None:
        return None
    return {
        "jsonrpc": "2.0",
        "id": req_id,
        "error": {"code": -32601, "message": f"Method not found: {method}"},
    }


def main() -> int:
    while True:
        try:
            msg, use_cl = _read_message()
        except Exception as exc:
            _write_message({"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": str(exc)}}, False)
            continue
        if msg is None:
            break
        resp = handle_rpc_request(msg)
        if resp is not None:
            _write_message(resp, use_cl)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
