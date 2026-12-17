"""Lightweight CDP-based HTML-to-PDF engine using pre-installed Chrome or Edge."""

from __future__ import annotations

import base64
import ctypes
import io
import json
import os
import pathlib
import re
import shutil
import struct
import subprocess
import tempfile
import time
from dataclasses import dataclass
from typing import Callable

from pypdf import PdfReader, PdfWriter
from websockets.sync.client import connect as ws_connect

from pptx_builder import (
    ImageItem,
    ShapeItem,
    SlideSpec,
    TextParagraph,
    TextRun,
    build_pptx_bytes,
)

PAPER_SIZES_IN = {
    "a4": (8.27, 11.69),
    "letter": (8.5, 11.0),
    "a3": (11.69, 16.54),
}

SLIDE_RATIOS_IN = {
    "16:9": (16.0, 9.0),
    "16:10": (16.0, 10.0),
    "4:3": (12.0, 9.0),
}

PPTX_SLIDE_SIZES_IN = {
    "16:9": (13.333333, 7.5),
    "16:10": (13.333333, 8.333333),
    "4:3": (10.0, 7.5),
}

MARGINS_IN = {
    "default": (0.4, 0.4, 0.4, 0.4),
    "minimal": (0.2, 0.2, 0.2, 0.2),
    "none": (0.0, 0.0, 0.0, 0.0),
}


@dataclass
class ConvertOptions:
    input_path: pathlib.Path
    output_path: pathlib.Path
    output_format: str = "pdf"  # pdf | pptx-exact | pptx-editable
    mode: str = "auto"  # auto | slides | document
    render_type: str = "vector"  # vector | screenshot (for PDF slides)
    slide_ratio: str = "16:9"  # 16:9 | 16:10 | 4:3
    full_bleed: bool = True
    hide_controls: bool = True
    paper: str = "css"  # css | a4 | letter | a3
    landscape: bool = False
    margin: str = "css"  # css | default | minimal | none
    scale: float = 2.0  # device_scale_factor for screenshot / pptx-exact
    browser_path: str | None = None
    wait_ms: int = 200


def find_browser(custom_path: str | None = None) -> str:
    """Locate an installed Chromium-based browser (Chrome, Edge, or Brave)."""
    if custom_path:
        p = pathlib.Path(custom_path)
        if p.is_file():
            return str(p)
        raise FileNotFoundError(f"Browser executable not found: {custom_path}")

    candidates = [
        os.path.join(os.environ.get("PROGRAMFILES", r"C:\Program Files"), "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"), "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"), "Microsoft", "Edge", "Application", "msedge.exe"),
        os.path.join(os.environ.get("PROGRAMFILES", r"C:\Program Files"), "Microsoft", "Edge", "Application", "msedge.exe"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Edge", "Application", "msedge.exe"),
        os.path.join(os.environ.get("PROGRAMFILES", r"C:\Program Files"), "BraveSoftware", "Brave-Browser", "Application", "brave.exe"),
    ]
    for path in candidates:
        if path and os.path.isfile(path):
            return path

    for name in ("chrome", "msedge", "chrome.exe", "msedge.exe", "chromium"):
        found = shutil.which(name)
        if found:
            return found

    raise FileNotFoundError(
        "No Chromium browser (Google Chrome or Microsoft Edge) was found. "
        "Please select chrome.exe or msedge.exe manually."
    )


class CdpSession:
    """Minimal synchronous Chrome DevTools Protocol client."""

    def __init__(self, browser_exe: str):
        self.browser_exe = browser_exe
        self._temp_dir = tempfile.TemporaryDirectory(prefix="html2pdf_prof_")
        self._proc: subprocess.Popen | None = None
        self._ws = None
        self._next_id = 1
        self._session_id: str | None = None
        self._target_id: str | None = None
        self._events: list[dict] = []

    def __enter__(self) -> "CdpSession":
        args = [
            self.browser_exe,
            "--headless=new",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-extensions",
            "--disable-background-networking",
            "--disable-sync",
            "--disable-translate",
            "--metrics-recording-only",
            "--allow-file-access-from-files",
            "--remote-debugging-port=0",
            f"--user-data-dir={self._temp_dir.name}",
            "about:blank",
        ]
        creationflags = 0x08000000 if os.name == "nt" else 0  # CREATE_NO_WINDOW
        self._proc = subprocess.Popen(
            args,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=creationflags,
        )

        port_file = pathlib.Path(self._temp_dir.name) / "DevToolsActivePort"
        deadline = time.monotonic() + 15.0
        ws_url = None
        while time.monotonic() < deadline:
            if self._proc.poll() is not None:
                raise RuntimeError(f"Browser exited prematurely with code {self._proc.returncode}")
            if port_file.exists():
                lines = port_file.read_text(encoding="utf-8", errors="ignore").splitlines()
                if len(lines) >= 2 and lines[0].strip().isdigit():
                    port = lines[0].strip()
                    ws_path = lines[1].strip()
                    ws_url = f"ws://127.0.0.1:{port}{ws_path}"
                    break
            time.sleep(0.05)

        if not ws_url:
            raise TimeoutError("Timed out waiting for headless browser DevToolsActivePort.")

        self._ws = ws_connect(ws_url, max_size=128 * 1024 * 1024, open_timeout=10)
        res = self.call_browser("Target.createTarget", {"url": "about:blank"})
        self._target_id = res["targetId"]
        attach = self.call_browser("Target.attachToTarget", {"targetId": self._target_id, "flatten": True})
        self._session_id = attach["sessionId"]
        self.call("Page.enable")
        self.call("Runtime.enable")
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        try:
            if self._ws is not None:
                try:
                    self.call_browser("Browser.close")
                except Exception:
                    pass
                self._ws.close()
        except Exception:
            pass
        if self._proc is not None and self._proc.poll() is None:
            try:
                self._proc.terminate()
                self._proc.wait(timeout=3)
            except Exception:
                try:
                    self._proc.kill()
                except Exception:
                    pass
        try:
            self._temp_dir.cleanup()
        except Exception:
            pass

    def _send_and_wait(self, method: str, params: dict | None = None, session_id: str | None = None, timeout: float = 60.0) -> dict:
        msg_id = self._next_id
        self._next_id += 1
        payload: dict = {"id": msg_id, "method": method, "params": params or {}}
        if session_id:
            payload["sessionId"] = session_id
        self._ws.send(json.dumps(payload))

        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            raw = self._ws.recv(timeout=max(0.1, deadline - time.monotonic()))
            data = json.loads(raw)
            if data.get("id") == msg_id:
                if "error" in data:
                    raise RuntimeError(f"CDP error on {method}: {data['error']}")
                return data.get("result", {})
            if "method" in data and data.get("sessionId") == self._session_id:
                self._events.append(data)
        raise TimeoutError(f"CDP call timed out: {method}")

    def call_browser(self, method: str, params: dict | None = None, timeout: float = 30.0) -> dict:
        return self._send_and_wait(method, params, session_id=None, timeout=timeout)

    def call(self, method: str, params: dict | None = None, timeout: float = 60.0) -> dict:
        return self._send_and_wait(method, params, session_id=self._session_id, timeout=timeout)

    def wait_for_event(self, event_name: str, timeout: float = 30.0) -> dict:
        for i, ev in enumerate(self._events):
            if ev.get("method") == event_name:
                self._events.pop(i)
                return ev.get("params", {})
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            raw = self._ws.recv(timeout=max(0.1, deadline - time.monotonic()))
            data = json.loads(raw)
            if "method" in data and data.get("sessionId") == self._session_id:
                if data.get("method") == event_name:
                    return data.get("params", {})
                self._events.append(data)
        raise TimeoutError(f"Timed out waiting for CDP event: {event_name}")

    def eval_js(self, expr: str, await_promise: bool = False, timeout: float = 30.0):
        res = self.call(
            "Runtime.evaluate",
            {
                "expression": expr,
                "returnByValue": True,
                "awaitPromise": await_promise,
            },
            timeout=timeout,
        )
        if "exceptionDetails" in res:
            desc = res["exceptionDetails"].get("text", "JS exception")
            raise RuntimeError(f"JavaScript error: {desc}")
        return res.get("result", {}).get("value")


def jpeg_bytes_to_single_page_pdf(jpg_bytes: bytes, page_w_pt: float, page_h_pt: float) -> bytes:
    """Wrap JPEG bytes directly into a single-page PDF using /DCTDecode (instant, zero pixel loop)."""
    if jpg_bytes[:2] != b"\xff\xd8":
        raise ValueError("Invalid JPEG data")

    pos = 2
    width = height = 0
    components = 3
    while pos + 4 <= len(jpg_bytes):
        if jpg_bytes[pos] != 0xFF:
            pos += 1
            continue
        marker = jpg_bytes[pos + 1]
        pos += 2
        if marker in (0xD8, 0xD9, 0x00) or (0xD0 <= marker <= 0xD7):
            continue
        if pos + 2 > len(jpg_bytes):
            break
        seg_len = struct.unpack(">H", jpg_bytes[pos : pos + 2])[0]
        if marker in (0xC0, 0xC1, 0xC2):  # SOF0, SOF1, SOF2
            height, width, components = struct.unpack(">HHB", jpg_bytes[pos + 3 : pos + 8])
            break
        pos += seg_len

    if width <= 0 or height <= 0:
        raise ValueError("Could not read JPEG dimensions")

    color_space = "/DeviceGray" if components == 1 else "/DeviceRGB"
    content = f"q {page_w_pt:.4f} 0 0 {page_h_pt:.4f} 0 0 cm /Im0 Do Q\n".encode("ascii")

    objs: list[bytes] = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        (
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {page_w_pt:.4f} {page_h_pt:.4f}] "
            f"/Resources << /XObject << /Im0 4 0 R >> >> /Contents 5 0 R >>"
        ).encode("ascii"),
        (
            f"<< /Type /XObject /Subtype /Image /Width {width} /Height {height} "
            f"/ColorSpace {color_space} /BitsPerComponent 8 /Filter /DCTDecode /Length {len(jpg_bytes)} >>\nstream\n"
        ).encode("ascii")
        + jpg_bytes
        + b"\nendstream",
        f"<< /Length {len(content)} >>\nstream\n".encode("ascii") + content + b"\nendstream",
    ]

    out = io.BytesIO()
    out.write(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = [0]
    for i, body in enumerate(objs, start=1):
        offsets.append(out.tell())
        out.write(f"{i} 0 obj\n".encode("ascii"))
        out.write(body)
        out.write(b"\nendobj\n")
    xref_pos = out.tell()
    out.write(f"xref\n0 {len(objs) + 1}\n".encode("ascii"))
    out.write(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        out.write(f"{off:010d} 00000 n \n".encode("ascii"))
    out.write(
        f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    return out.getvalue()


def _wait_assets(cdp: CdpSession, extra_wait_ms: int = 200) -> None:
    cdp.eval_js(
        """(async () => {
            try { await document.fonts.ready; } catch (e) {}
            const imgs = [...document.images];
            await Promise.all(imgs.map(img => {
                if (img.complete) return Promise.resolve();
                return new Promise(res => {
                    img.addEventListener('load', res, { once: true });
                    img.addEventListener('error', res, { once: true });
                    setTimeout(res, 8000);
                });
            }));
            await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
            return true;
        })()""",
        await_promise=True,
        timeout=30.0,
    )
    if extra_wait_ms > 0:
        time.sleep(extra_wait_ms / 1000.0)


def _parse_css_rgba(val: str | None) -> tuple[str | None, int]:
    """Parse CSS rgb()/rgba() string into (RRGGBB, alpha_0_100000)."""
    if not val:
        return None, 100000
    m = re.match(r"rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([0-9.]+))?\s*\)", val.strip())
    if not m:
        return None, 100000
    r, g, b = int(m.group(1)), int(m.group(2)), int(m.group(3))
    a = float(m.group(4)) if m.group(4) is not None else 1.0
    if a <= 0.005:
        return None, 0
    hx = f"{min(255, r):02X}{min(255, g):02X}{min(255, b):02X}"
    return hx, int(round(min(1.0, max(0.0, a)) * 100000))


def _parse_linear_gradient(bg_img: str | None) -> tuple[list[tuple[int, str]] | None, float]:
    """Parse CSS linear-gradient(...) into ([(pos_0_100000, hex), ...], angle_deg)."""
    if not bg_img or "linear-gradient" not in bg_img:
        return None, 115.0
    start = bg_img.find("linear-gradient(")
    if start < 0:
        return None, 115.0
    inner = bg_img[start + len("linear-gradient(") :]
    depth = 1
    end_idx = len(inner)
    for i, ch in enumerate(inner):
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth == 0:
                end_idx = i
                break
    inner = inner[:end_idx]

    angle = 180.0
    deg_m = re.match(r"\s*([0-9.]+)deg\s*,", inner)
    if deg_m:
        angle = float(deg_m.group(1))
        inner = inner[deg_m.end() :]

    stops_raw: list[tuple[str, float | None]] = []
    for m in re.finditer(r"(rgba?\([^)]+\))\s*([0-9.]+%)?", inner):
        hx, alpha = _parse_css_rgba(m.group(1))
        if hx and alpha > 0:
            pct = float(m.group(2).rstrip("%")) if m.group(2) else None
            stops_raw.append((hx, pct))

    if len(stops_raw) < 2:
        return None, angle
    stops: list[tuple[int, str]] = []
    n = len(stops_raw)
    for i, (hx, pct) in enumerate(stops_raw):
        p = int(round((pct / 100.0 if pct is not None else i / (n - 1)) * 100000))
        stops.append((p, hx))
    return stops, angle


def _corner_adj_from_px(radius_px: float, w_px: float, h_px: float) -> int | None:
    if radius_px <= 0.5 or w_px <= 0 or h_px <= 0:
        return None
    short_side = min(w_px, h_px)
    return int(round(min(50000, max(0, (radius_px / short_side) * 100000))))


def _inject_slide_css(cdp: CdpSession, w_in: float, h_in: float, hide_controls: bool, full_bleed: bool) -> None:
    css_parts = [
        f"@page {{ size: {w_in}in {h_in}in; margin: 0; }}",
        ".slide.active { animation: none !important; transition: none !important; }",
    ]
    if hide_controls:
        css_parts.append(
            ".controls, #progress, .keyboard-hint, .nav-controls, .slide-controls { display: none !important; }"
        )
    if full_bleed:
        css_parts.append(
            "html, body { width: 100% !important; height: 100% !important; margin: 0 !important; padding: 0 !important; overflow: hidden !important; }"
            "#presentation { width: 100vw !important; height: 100vh !important; padding: 0 !important; margin: 0 !important; background: transparent !important; }"
            ".slide { width: 100vw !important; height: 100vh !important; border-radius: 0 !important; box-shadow: none !important; }"
        )
    css_json = json.dumps("\n".join(css_parts))
    cdp.eval_js(
        f"""(() => {{
            const st = document.createElement('style');
            st.id = '__html2pdf_style__';
            st.textContent = {css_json};
            document.head.appendChild(st);
        }})()"""
    )
    cdp.eval_js("new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))", await_promise=True)


def _step_to_slide(cdp: CdpSession, idx: int) -> None:
    if idx <= 0:
        return
    cdp.eval_js(
        f"""(() => {{
            const slides = [...document.querySelectorAll('.slide')];
            const nextBtn = document.getElementById('next') || document.querySelector('.next,[aria-label*="next" i],[aria-label*="بعدی"]');
            if (nextBtn) nextBtn.click();
            if (slides[{idx}] && slides[{idx}].classList.contains('active')) return true;
            slides.forEach((s, i) => {{
                const active = i === {idx};
                s.classList.toggle('active', active);
                s.hidden = !active;
                s.setAttribute('aria-hidden', active ? 'false' : 'true');
            }});
            return true;
        }})()"""
    )
    cdp.eval_js("new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))", await_promise=True)
    time.sleep(0.06)


def _extract_slide_notes_and_links(cdp: CdpSession, vp_w: int, vp_h: int) -> tuple[str, list[dict]]:
    data = cdp.eval_js(
        f"""(() => {{
            const slide = document.querySelector('.slide.active') || document.querySelector('.slide') || document.body;
            const lines = [];
            slide.querySelectorAll('h1,h2,h3,.takeaway,.callout p').forEach(el => {{
                const t = (el.innerText || '').trim();
                if (t && !lines.includes(t)) lines.push(t);
            }});
            const links = [];
            slide.querySelectorAll('a[href]').forEach(a => {{
                const href = a.href || '';
                if (!href || href.startsWith('javascript:')) return;
                const r = a.getBoundingClientRect();
                if (r.width > 1 && r.height > 1 && r.right > 0 && r.bottom > 0 && r.left < {vp_w} && r.top < {vp_h}) {{
                    links.push({{ href, x: r.left, y: r.top, w: r.width, h: r.height }});
                }}
            }});
            return {{ notes: lines.join('\\n'), links }};
        }})()"""
    )
    if not isinstance(data, dict):
        return "", []
    return str(data.get("notes") or ""), list(data.get("links") or [])


def _extract_editable_slide(cdp: CdpSession, ppt_w_in: float, ppt_h_in: float, vp_w: int, vp_h: int) -> SlideSpec:
    """Extract DOM layout, boxes, cropped images, and RTL/LTR text runs into an editable SlideSpec."""
    raw = cdp.eval_js(
        f"""(() => {{
            const slide = document.querySelector('.slide.active') || document.querySelector('.slide') || document.body;
            const sr = slide.getBoundingClientRect();
            const sc = getComputedStyle(slide);
            const bef = getComputedStyle(slide, '::before');

            function rectObj(el) {{
                const r = el.getBoundingClientRect();
                return {{ x: r.left, y: r.top, w: r.width, h: r.height }};
            }}

            function cropImageToDataUrl(img, boxRect, filterStr) {{
                try {{
                    const cw = Math.max(1, Math.round(boxRect.w * 2));
                    const ch = Math.max(1, Math.round(boxRect.h * 2));
                    const canvas = document.createElement('canvas');
                    canvas.width = cw;
                    canvas.height = ch;
                    const ctx = canvas.getContext('2d');
                    if (filterStr && filterStr !== 'none') ctx.filter = filterStr;
                    const nw = img.naturalWidth || cw;
                    const nh = img.naturalHeight || ch;
                    const fit = getComputedStyle(img).objectFit || 'fill';
                    let sx = 0, sy = 0, sw = nw, sh = nh;
                    if (fit === 'cover') {{
                        const imgRatio = nw / nh;
                        const boxRatio = cw / ch;
                        if (imgRatio > boxRatio) {{
                            sw = nh * boxRatio;
                            sx = (nw - sw) / 2;
                        }} else {{
                            sh = nw / boxRatio;
                            sy = (nh - sh) / 2;
                        }}
                    }}
                    ctx.drawImage(img, sx, sy, sw, sh, 0, 0, cw, ch);
                    return canvas.toDataURL('image/jpeg', 0.93);
                }} catch (e) {{
                    return null;
                }}
            }}

            const result = {{
                slideRect: {{ x: sr.left, y: sr.top, w: sr.width, h: sr.height }},
                slideBgColor: sc.backgroundColor,
                slideBgImage: sc.backgroundImage,
                beforeBar: (bef && bef.content !== 'none' && parseFloat(bef.width) > 0) ? {{
                    w: parseFloat(bef.width),
                    bgColor: bef.backgroundColor,
                    bgImage: bef.backgroundImage
                }} : null,
                boxes: [],
                images: [],
                texts: [],
                bullets: []
            }};

            // Collect box containers (exclude .photo/.cover-photo since images are placed directly)
            const boxSelectors = '.card,.feature,.metric,.phase,.callout,.takeaway,.label,.stage-step,.number,figcaption';
            slide.querySelectorAll(boxSelectors).forEach(el => {{
                const cs = getComputedStyle(el);
                if (cs.display === 'none' || cs.visibility === 'hidden') return;
                const r = el.getBoundingClientRect();
                if (r.width <= 1 || r.height <= 1) return;
                result.boxes.push({{
                    x: r.left, y: r.top, w: r.width, h: r.height,
                    bgColor: cs.backgroundColor,
                    bgImage: cs.backgroundImage,
                    borderTopColor: cs.borderTopColor,
                    borderTopWidth: parseFloat(cs.borderTopWidth) || 0,
                    borderRightColor: cs.borderRightColor,
                    borderRightWidth: parseFloat(cs.borderRightWidth) || 0,
                    borderBottomColor: cs.borderBottomColor,
                    borderBottomWidth: parseFloat(cs.borderBottomWidth) || 0,
                    borderLeftColor: cs.borderLeftColor,
                    borderLeftWidth: parseFloat(cs.borderLeftWidth) || 0,
                    radius: parseFloat(cs.borderTopLeftRadius) || 0,
                    isCircle: (parseFloat(cs.borderTopLeftRadius) || 0) >= Math.min(r.width, r.height) / 2 - 1,
                    tag: el.className || el.tagName
                }});
            }});

            // Cover meta top divider line
            const meta = slide.querySelector('.meta');
            if (meta) {{
                const mcs = getComputedStyle(meta);
                const mr = meta.getBoundingClientRect();
                if (parseFloat(mcs.borderTopWidth) > 0 && mr.width > 10) {{
                    result.boxes.push({{
                        x: mr.left, y: mr.top, w: mr.width, h: 1.5,
                        bgColor: mcs.borderTopColor, bgImage: 'none',
                        borderTopWidth: 0, borderRightWidth: 0, borderBottomWidth: 0, borderLeftWidth: 0,
                        radius: 0, isCircle: false, tag: 'meta-line'
                    }});
                }}
            }}

            // Collect image bounding boxes (captured cleanly via CDP clip to avoid canvas tainting)
            slide.querySelectorAll('img').forEach(img => {{
                const cs = getComputedStyle(img);
                if (cs.display === 'none' || cs.visibility === 'hidden') return;
                const parent = img.closest('.photo, .cover-photo') || img.parentElement;
                const pcs = parent ? getComputedStyle(parent) : cs;
                const pr = (parent && (parent.classList.contains('photo') || parent.classList.contains('cover-photo')))
                    ? parent.getBoundingClientRect() : img.getBoundingClientRect();
                if (pr.width <= 2 || pr.height <= 2) return;
                result.images.push({{
                    x: pr.left, y: pr.top, w: pr.width, h: pr.height,
                    radius: parseFloat(pcs.borderTopLeftRadius) || 0
                }});
            }});

            // Collect bullet dots
            slide.querySelectorAll('.bullets li').forEach(li => {{
                const cs = getComputedStyle(li);
                if (cs.display === 'none') return;
                const r = li.getBoundingClientRect();
                const bfs = getComputedStyle(li, '::before');
                const sz = parseFloat(bfs.width) || 8;
                result.bullets.push({{
                    x: r.right - sz,
                    y: r.top + (parseFloat(cs.fontSize) || 15) * 0.72,
                    w: sz,
                    h: sz,
                    color: bfs.backgroundColor || 'rgb(198,154,80)'
                }});
            }});

            // Collect leaf text elements cleanly without duplicates
            const textCandidates = [...slide.querySelectorAll(
                'h1,h2,h3,p,li,.bismillah,.subtitle,.kicker,.slide-no,.number,.days,.quote-mark,.label,.feature b,.feature span,.metric b,.metric span,.meta div,.takeaway,.cover-caption,figcaption'
            )];
            const chosen = new Set();
            const finalTextEls = textCandidates.filter(el => {{
                if (el.closest('.controls, #progress, .keyboard-hint')) return false;
                const cs = getComputedStyle(el);
                if (cs.display === 'none' || cs.visibility === 'hidden') return false;
                const r = el.getBoundingClientRect();
                if (r.width <= 1 || r.height <= 1) return false;
                // Skip if an ancestor is already chosen (e.g. p inside takeaway? no, takeaway has direct text)
                let p = el.parentElement;
                while (p && p !== slide) {{
                    if (chosen.has(p)) return false;
                    p = p.parentElement;
                }}
                // If this element contains block child candidates (e.g. .callout contains p), skip outer
                if (el.classList.contains('callout') && el.querySelector('p')) return false;
                if (!(el.innerText || '').trim()) return false;
                chosen.add(el);
                return true;
            }});

            function extractRuns(node, inheritStyle, runs) {{
                if (node.nodeType === Node.TEXT_NODE) {{
                    const txt = node.nodeValue.replace(/\\s+/g, ' ');
                    if (txt) runs.push({{ text: txt, ...inheritStyle }});
                    return;
                }}
                if (node.nodeType !== Node.ELEMENT_NODE) return;
                const tag = node.tagName.toLowerCase();
                if (tag === 'br') {{
                    runs.push({{ text: '\\n', ...inheritStyle }});
                    return;
                }}
                const cs = getComputedStyle(node);
                if (cs.display === 'none') return;
                const st = {{
                    fontSize: parseFloat(cs.fontSize) || inheritStyle.fontSize,
                    bold: (parseInt(cs.fontWeight, 10) || 400) >= 600 || tag === 'strong' || tag === 'b',
                    italic: cs.fontStyle === 'italic' || tag === 'em',
                    color: cs.color || inheritStyle.color,
                    href: tag === 'a' ? (node.href || null) : inheritStyle.href,
                    fontFamily: (cs.fontFamily || 'Vazirmatn').split(',')[0].replace(/['"]/g, '').trim()
                }};
                for (const ch of node.childNodes) extractRuns(ch, st, runs);
            }}

            finalTextEls.forEach(el => {{
                const r = el.getBoundingClientRect();
                const cs = getComputedStyle(el);
                const pl = parseFloat(cs.paddingLeft) || 0;
                const pr = parseFloat(cs.paddingRight) || 0;
                const pt = parseFloat(cs.paddingTop) || 0;
                const pb = parseFloat(cs.paddingBottom) || 0;
                const runs = [];
                const baseStyle = {{
                    fontSize: parseFloat(cs.fontSize) || 15,
                    bold: (parseInt(cs.fontWeight, 10) || 400) >= 600,
                    italic: cs.fontStyle === 'italic',
                    color: cs.color || 'rgb(29,45,53)',
                    href: null,
                    fontFamily: (cs.fontFamily || 'Vazirmatn').split(',')[0].replace(/['"]/g, '').trim()
                }};
                for (const ch of el.childNodes) extractRuns(ch, baseStyle, runs);
                // Trim leading/trailing whitespace across runs
                if (runs.length) {{
                    runs[0].text = runs[0].text.replace(/^\\s+/, '');
                    runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\\s+$/, '');
                }}
                const nonEmpty = runs.filter(x => x.text.length > 0);
                if (!nonEmpty.length) return;

                let align = 'r';
                if (cs.textAlign === 'center') align = 'ctr';
                else if (cs.textAlign === 'left') align = 'l';
                else if (cs.textAlign === 'right') align = 'r';
                else if (cs.direction === 'ltr') align = 'l';

                const isCenterBox = el.classList.contains('number') || el.classList.contains('label');
                if (isCenterBox) align = 'ctr';

                const fullTxt = nonEmpty.map(x => x.text).join('');
                const arCount = (fullTxt.match(/[\u0600-\u06FF]/g) || []).length;
                const latCount = (fullTxt.match(/[A-Za-z]/g) || []).length;
                const isRtlPara = cs.direction !== 'ltr' && (arCount >= latCount || arCount > latCount * 0.4);

                result.texts.push({{
                    x: isCenterBox ? r.left : (r.left + pl),
                    y: isCenterBox ? r.top : (r.top + pt),
                    w: Math.max(8, isCenterBox ? r.width : (r.width - pl - pr)),
                    h: Math.max(8, isCenterBox ? r.height : (r.height - pt - pb)),
                    align,
                    rtl: isRtlPara,
                    valign: isCenterBox ? 'ctr' : 't',
                    runs: nonEmpty
                }});
            }});

            return result;
        }})()"""
    )

    sx = ppt_w_in / vp_w
    sy = ppt_h_in / vp_h
    font_scale = ppt_w_in / (vp_w / 96.0)

    def to_in_x(px: float) -> float:
        return px * sx

    def to_in_y(px: float) -> float:
        return px * sy

    spec = SlideSpec()
    bg_stops, bg_ang = _parse_linear_gradient(raw.get("slideBgImage"))
    if bg_stops:
        spec.bg_grad_stops = bg_stops
        spec.bg_grad_angle_deg = bg_ang
    else:
        bg_hex, _ = _parse_css_rgba(raw.get("slideBgColor"))
        spec.bg_color = bg_hex or "F7F7F3"

    # Images (capture each image box cleanly via CDP clip while hiding figcaption overlays)
    imgs_raw = raw.get("images", [])
    if imgs_raw:
        cdp.eval_js("document.querySelectorAll('.slide.active figcaption').forEach(e => e.style.visibility = 'hidden')")
        cdp.eval_js("new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))", await_promise=True)
        try:
            for im in imgs_raw:
                shot = cdp.call(
                    "Page.captureScreenshot",
                    {
                        "format": "jpeg",
                        "quality": 94,
                        "fromSurface": True,
                        "clip": {
                            "x": float(im["x"]),
                            "y": float(im["y"]),
                            "width": float(im["w"]),
                            "height": float(im["h"]),
                            "scale": 2.0,
                        },
                    },
                    timeout=30.0,
                )
                img_bytes = base64.b64decode(shot["data"])
                adj = _corner_adj_from_px(im.get("radius", 0), im["w"], im["h"])
                spec.images.append(
                    ImageItem(
                        x_in=to_in_x(im["x"]),
                        y_in=to_in_y(im["y"]),
                        w_in=to_in_x(im["w"]),
                        h_in=to_in_y(im["h"]),
                        data=img_bytes,
                        ext="jpeg",
                        corner_adj=adj,
                    )
                )
        finally:
            cdp.eval_js("document.querySelectorAll('.slide.active figcaption').forEach(e => e.style.visibility = '')")

    # Background/card boxes
    for bx in raw.get("boxes", []):
        bw = bx["w"]
        bh = bx["h"]
        grad_stops, grad_ang = _parse_linear_gradient(bx.get("bgImage"))
        fill_hex, fill_alpha = _parse_css_rgba(bx.get("bgColor"))

        # Pick uniform border if any
        line_hex = None
        line_w_px = 0.0
        line_alpha = 100000
        if bx.get("borderTopWidth", 0) > 0 and bx.get("borderBottomWidth", 0) > 0:
            line_hex, line_alpha = _parse_css_rgba(bx.get("borderTopColor"))
            line_w_px = bx["borderTopWidth"]

        geom = "ellipse" if bx.get("isCircle") else ("roundRect" if bx.get("radius", 0) > 0.5 else "rect")
        adj = _corner_adj_from_px(bx.get("radius", 0), bw, bh) if geom == "roundRect" else None

        if grad_stops or (fill_hex and fill_alpha > 0) or (line_hex and line_alpha > 0):
            spec.shapes.append(
                ShapeItem(
                    x_in=to_in_x(bx["x"]),
                    y_in=to_in_y(bx["y"]),
                    w_in=to_in_x(bw),
                    h_in=to_in_y(bh),
                    geom=geom,
                    corner_adj=adj,
                    fill_color=fill_hex if not grad_stops else None,
                    fill_alpha=fill_alpha,
                    grad_stops=grad_stops,
                    grad_angle_deg=grad_ang,
                    line_color=line_hex if line_alpha > 0 else None,
                    line_width_pt=max(0.75, line_w_px * 0.75) if line_hex else 0.0,
                    line_alpha=line_alpha,
                    name=str(bx.get("tag", "Box"))[:40],
                )
            )

        # Accent border-right (callout / takeaway)
        rw = bx.get("borderRightWidth", 0)
        if rw >= 2.0 and bx.get("borderLeftWidth", 0) < rw:
            rhx, ralp = _parse_css_rgba(bx.get("borderRightColor"))
            if rhx and ralp > 0:
                spec.shapes.append(
                    ShapeItem(
                        x_in=to_in_x(bx["x"] + bw - rw),
                        y_in=to_in_y(bx["y"] + 2),
                        w_in=to_in_x(rw),
                        h_in=to_in_y(max(2, bh - 4)),
                        geom="rect",
                        fill_color=rhx,
                        fill_alpha=ralp,
                        name="AccentRight",
                    )
                )

        # Accent border-top (timeline phase)
        tw = bx.get("borderTopWidth", 0)
        if tw >= 2.5 and bx.get("borderBottomWidth", 0) < tw:
            thx, talp = _parse_css_rgba(bx.get("borderTopColor"))
            if thx and talp > 0:
                spec.shapes.append(
                    ShapeItem(
                        x_in=to_in_x(bx["x"] + 2),
                        y_in=to_in_y(bx["y"]),
                        w_in=to_in_x(max(2, bw - 4)),
                        h_in=to_in_y(tw),
                        geom="rect",
                        fill_color=thx,
                        fill_alpha=talp,
                        name="AccentTop",
                    )
                )

    # Right slide accent bar (.slide::before)
    bef = raw.get("beforeBar")
    if bef and bef.get("w", 0) > 0:
        bstops, bang = _parse_linear_gradient(bef.get("bgImage"))
        bcol, balp = _parse_css_rgba(bef.get("bgColor"))
        spec.shapes.append(
            ShapeItem(
                x_in=to_in_x(vp_w - bef["w"]),
                y_in=0.0,
                w_in=to_in_x(bef["w"]),
                h_in=ppt_h_in,
                geom="rect",
                fill_color=bcol if not bstops else None,
                fill_alpha=balp,
                grad_stops=bstops,
                grad_angle_deg=bang,
                name="SlideAccentBar",
            )
        )

    # Bullet gold dots
    for bd in raw.get("bullets", []):
        bcol, _ = _parse_css_rgba(bd.get("color"))
        spec.shapes.append(
            ShapeItem(
                x_in=to_in_x(bd["x"]),
                y_in=to_in_y(bd["y"]),
                w_in=to_in_x(bd["w"]),
                h_in=to_in_y(bd["h"]),
                geom="ellipse",
                fill_color=bcol or "C69A50",
                name="BulletDot",
            )
        )

    # Editable textboxes
    for tx in raw.get("texts", []):
        runs: list[TextRun] = []
        for r in tx.get("runs", []):
            chx, _ = _parse_css_rgba(r.get("color"))
            fname = r.get("fontFamily") or "Vazirmatn"
            if fname.lower() in ("georgia", "serif"):
                fname = "Georgia"
            else:
                fname = "Vazirmatn"
            runs.append(
                TextRun(
                    text=r["text"],
                    font_name=fname,
                    font_size_pt=max(7.0, r["fontSize"] * 0.75 * font_scale),
                    bold=bool(r.get("bold")),
                    italic=bool(r.get("italic")),
                    color=chx or "1D2D35",
                    hyperlink=r.get("href"),
                )
            )
        if not runs:
            continue
        # Slight horizontal expansion (+2% or +0.06in) prevents accidental word-wrap differences in PowerPoint
        pad_x = 0.06
        x_in = max(0.0, to_in_x(tx["x"]) - pad_x / 2)
        w_in = to_in_x(tx["w"]) + pad_x
        spec.shapes.append(
            ShapeItem(
                x_in=x_in,
                y_in=to_in_y(tx["y"]),
                w_in=w_in,
                h_in=to_in_y(tx["h"]) + 0.04,
                geom="rect",
                paragraphs=[TextParagraph(runs=runs, align=tx.get("align", "r"), rtl=bool(tx.get("rtl", True)))],
                margin_in=(0.0, 0.0, 0.0, 0.0),
                valign=tx.get("valign", "t"),
                name="TextBox",
            )
        )

    return spec


def convert_html(
    opts: ConvertOptions,
    progress_cb: Callable[[int, int, str], None] | None = None,
) -> tuple[pathlib.Path, int, str]:
    """Convert an HTML file (slides or document) to PDF or PowerPoint (.pptx).

    Returns (output_path, page_count, detected_mode).
    """
    input_path = opts.input_path.resolve()
    if not input_path.is_file():
        raise FileNotFoundError(f"Input HTML file not found: {input_path}")

    output_path = opts.output_path.resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    browser_exe = find_browser(opts.browser_path)
    file_uri = input_path.as_uri()
    is_pptx = opts.output_format in ("pptx-exact", "pptx-editable")

    def notify(cur: int, total: int, msg: str) -> None:
        if progress_cb:
            progress_cb(cur, total, msg)

    notify(0, 1, "Launching headless browser...")

    with CdpSession(browser_exe) as cdp:
        w_in, h_in = SLIDE_RATIOS_IN.get(opts.slide_ratio, (16.0, 9.0))
        vp_w = int(round(w_in * 96))
        vp_h = int(round(h_in * 96))
        cdp.call(
            "Emulation.setDeviceMetricsOverride",
            {"width": vp_w, "height": vp_h, "deviceScaleFactor": opts.scale, "mobile": False},
        )
        cdp.call("Emulation.setEmulatedMedia", {"media": "screen"})

        notify(0, 1, f"Loading {input_path.name}...")
        cdp._events.clear()
        cdp.call("Page.navigate", {"url": file_uri})
        cdp.wait_for_event("Page.loadEventFired", timeout=30.0)
        _wait_assets(cdp, opts.wait_ms)

        slide_count = cdp.eval_js("document.querySelectorAll('.slide').length") or 0
        detected_mode = opts.mode
        if detected_mode == "auto":
            detected_mode = "slides" if slide_count >= 2 else "document"

        if is_pptx:
            ppt_w_in, ppt_h_in = PPTX_SLIDE_SIZES_IN.get(opts.slide_ratio, (13.333333, 7.5))
            pptx_slides: list[SlideSpec] = []

            if detected_mode == "slides" and slide_count >= 1:
                _inject_slide_css(cdp, w_in, h_in, opts.hide_controls, opts.full_bleed)
                for idx in range(slide_count):
                    notify(idx + 1, slide_count, f"Exporting PPTX slide {idx + 1} / {slide_count}...")
                    _step_to_slide(cdp, idx)

                    if opts.output_format == "pptx-editable":
                        spec = _extract_editable_slide(cdp, ppt_w_in, ppt_h_in, vp_w, vp_h)
                        notes, _ = _extract_slide_notes_and_links(cdp, vp_w, vp_h)
                        spec.notes = notes
                    else:
                        shot = cdp.call(
                            "Page.captureScreenshot",
                            {"format": "jpeg", "quality": 95, "fromSurface": True},
                            timeout=60.0,
                        )
                        jpg_data = base64.b64decode(shot["data"])
                        notes, links = _extract_slide_notes_and_links(cdp, vp_w, vp_h)
                        shapes: list[ShapeItem] = []
                        sx = ppt_w_in / vp_w
                        sy = ppt_h_in / vp_h
                        for lk in links:
                            shapes.append(
                                ShapeItem(
                                    x_in=lk["x"] * sx,
                                    y_in=lk["y"] * sy,
                                    w_in=lk["w"] * sx,
                                    h_in=lk["h"] * sy,
                                    geom="rect",
                                    hyperlink=lk["href"],
                                    name="LinkHotspot",
                                )
                            )
                        spec = SlideSpec(
                            images=[ImageItem(x_in=0.0, y_in=0.0, w_in=ppt_w_in, h_in=ppt_h_in, data=jpg_data, ext="jpeg", name="SlideImage")],
                            shapes=shapes,
                            notes=notes,
                        )
                    pptx_slides.append(spec)
            else:
                # Document -> PPTX viewport slices
                doc_h = int(cdp.eval_js("Math.max(document.body.scrollHeight, document.documentElement.scrollHeight)") or vp_h)
                pages_n = max(1, (doc_h + vp_h - 1) // vp_h)
                for i in range(pages_n):
                    notify(i + 1, pages_n, f"Capturing page {i + 1} / {pages_n} for PPTX...")
                    cdp.eval_js(f"window.scrollTo(0, {i * vp_h})")
                    time.sleep(0.08)
                    shot = cdp.call(
                        "Page.captureScreenshot",
                        {"format": "jpeg", "quality": 94, "fromSurface": True},
                        timeout=60.0,
                    )
                    jpg_data = base64.b64decode(shot["data"])
                    pptx_slides.append(
                        SlideSpec(
                            images=[ImageItem(x_in=0.0, y_in=0.0, w_in=ppt_w_in, h_in=ppt_h_in, data=jpg_data, ext="jpeg", name=f"Page{i+1}")]
                        )
                    )

            title = str(cdp.eval_js("document.title") or input_path.stem)
            pptx_bytes = build_pptx_bytes(pptx_slides, slide_w_in=ppt_w_in, slide_h_in=ppt_h_in, title=title)
            with open(output_path, "wb") as f:
                f.write(pptx_bytes)
            page_count = len(pptx_slides)

        elif detected_mode == "slides" and slide_count >= 1:
            _inject_slide_css(cdp, w_in, h_in, opts.hide_controls, opts.full_bleed)

            writer = PdfWriter()
            for idx in range(slide_count):
                notify(idx + 1, slide_count, f"Rendering slide {idx + 1} / {slide_count}...")
                _step_to_slide(cdp, idx)

                if opts.render_type == "screenshot":
                    shot = cdp.call(
                        "Page.captureScreenshot",
                        {"format": "jpeg", "quality": 96, "fromSurface": True},
                        timeout=60.0,
                    )
                    jpg_data = base64.b64decode(shot["data"])
                    single_pdf = jpeg_bytes_to_single_page_pdf(jpg_data, w_in * 72.0, h_in * 72.0)
                else:
                    pdf_res = cdp.call(
                        "Page.printToPDF",
                        {
                            "paperWidth": w_in,
                            "paperHeight": h_in,
                            "marginTop": 0.0,
                            "marginRight": 0.0,
                            "marginBottom": 0.0,
                            "marginLeft": 0.0,
                            "printBackground": True,
                            "preferCSSPageSize": False,
                        },
                        timeout=60.0,
                    )
                    single_pdf = base64.b64decode(pdf_res["data"])

                reader = PdfReader(io.BytesIO(single_pdf))
                if len(reader.pages) > 0:
                    writer.add_page(reader.pages[0])

            title = cdp.eval_js("document.title") or input_path.stem
            writer.add_metadata({"/Title": str(title), "/Producer": "Html2Pdf & PPTX Portable"})
            try:
                writer.compress_identical_objects(remove_identicals=True, remove_orphans=True)
            except Exception:
                pass
            with open(output_path, "wb") as f:
                writer.write(f)
            page_count = len(writer.pages)

        else:
            # Document -> PDF mode
            notify(1, 1, "Rendering document to PDF...")
            cdp.call("Emulation.setEmulatedMedia", {"media": "print"})
            cdp.eval_js("new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))", await_promise=True)

            use_css_page = opts.paper == "css"
            pw, ph = PAPER_SIZES_IN.get(opts.paper, (8.27, 11.69))
            if opts.margin == "css":
                mt, mr, mb, ml = MARGINS_IN["default"]
            else:
                mt, mr, mb, ml = MARGINS_IN.get(opts.margin, MARGINS_IN["default"])

            pdf_params = {
                "landscape": opts.landscape,
                "printBackground": True,
                "preferCSSPageSize": use_css_page,
                "paperWidth": pw,
                "paperHeight": ph,
            }
            if opts.margin != "css":
                pdf_params.update(
                    {
                        "marginTop": mt,
                        "marginRight": mr,
                        "marginBottom": mb,
                        "marginLeft": ml,
                    }
                )

            pdf_res = cdp.call("Page.printToPDF", pdf_params, timeout=90.0)
            pdf_bytes = base64.b64decode(pdf_res["data"])
            with open(output_path, "wb") as f:
                f.write(pdf_bytes)
            page_count = len(PdfReader(io.BytesIO(pdf_bytes)).pages)

    notify(page_count, page_count, "Done!")
    return output_path, page_count, detected_mode


convert_html_to_pdf = convert_html
