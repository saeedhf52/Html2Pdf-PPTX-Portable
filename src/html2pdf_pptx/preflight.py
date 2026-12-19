"""Preflight diagnostics, overflow detection, auto-fit recovery, and slide-range selection."""

from __future__ import annotations

import json
import pathlib
from dataclasses import asdict, dataclass, field
from typing import Any


def parse_slide_selection(spec: str | None, total_slides: int) -> list[int]:
    """Parse 1-based slide selection string (e.g. '1,3-6,9') into sorted unique 0-based indices."""
    if total_slides <= 0:
        return []
    if not spec or not spec.strip():
        return list(range(total_slides))

    selected: set[int] = set()
    parts = [p.strip() for p in spec.split(",")]
    for part in parts:
        if not part:
            raise ValueError(f"Empty token in slide range specification: {spec!r}")
        if "-" in part:
            bounds = part.split("-")
            if len(bounds) != 2 or not bounds[0].strip().isdigit() or not bounds[1].strip().isdigit():
                raise ValueError(f"Invalid slide range token: {part!r} (expected e.g. '2-5')")
            start = int(bounds[0].strip())
            end = int(bounds[1].strip())
            if start < 1 or end < 1 or start > end:
                raise ValueError(f"Invalid slide range bounds: {part!r}")
            if end > total_slides:
                raise ValueError(f"Slide number {end} exceeds total slides ({total_slides})")
            for num in range(start, end + 1):
                selected.add(num - 1)
        else:
            if not part.isdigit():
                raise ValueError(f"Invalid slide number: {part!r}")
            num = int(part)
            if num < 1 or num > total_slides:
                raise ValueError(f"Slide number {num} is out of range (1..{total_slides})")
            selected.add(num - 1)

    if not selected:
        raise ValueError(f"Slide selection produced no slides: {spec!r}")
    return sorted(selected)


@dataclass
class PreflightWarning:
    """Single actionable preflight diagnostic item."""

    slide: int  # 1-based slide number (0 for document-wide)
    category: str  # overflow | broken_image | failed_font | blocked_url | auto_fit
    severity: str  # error | warning | info
    message: str
    selector_hint: str = ""
    details: dict = field(default_factory=dict)

    def to_dict(self) -> dict:
        return asdict(self)


@dataclass
class PreflightReport:
    """Structured preflight report consumed by CLI, GUI, fidelity audit, and AI agents."""

    input_file: str
    mode: str
    total_slides: int
    selected_slides: list[int]  # 1-based slide numbers
    overflow_tolerance_px: int = 2
    warnings: list[PreflightWarning] = field(default_factory=list)
    broken_images: list[dict] = field(default_factory=list)
    failed_fonts: list[dict] = field(default_factory=list)
    blocked_urls: list[str] = field(default_factory=list)
    auto_fit_adjustments: list[dict] = field(default_factory=list)

    @property
    def passed(self) -> bool:
        return not any(w.severity == "error" for w in self.warnings)

    def to_dict(self) -> dict:
        return {
            "input_file": self.input_file,
            "mode": self.mode,
            "total_slides": self.total_slides,
            "selected_slides": self.selected_slides,
            "overflow_tolerance_px": self.overflow_tolerance_px,
            "passed": self.passed,
            "error_count": sum(1 for w in self.warnings if w.severity == "error"),
            "warning_count": sum(1 for w in self.warnings if w.severity == "warning"),
            "warnings": [w.to_dict() for w in self.warnings],
            "broken_images": self.broken_images,
            "failed_fonts": self.failed_fonts,
            "blocked_urls": self.blocked_urls,
            "auto_fit_adjustments": self.auto_fit_adjustments,
        }


def run_preflight_on_slide(cdp: Any, slide_idx: int, overflow_tol_px: int = 2) -> dict:
    """Inspect the active slide for overflow, broken images, and failed declared fonts."""
    raw = cdp.eval_js(
        f"""(() => {{
            const tol = {int(overflow_tol_px)};
            const slide = document.querySelector('.slide.active') || document.querySelector('.slide') || document.body;
            function hint(el) {{
                const tag = (el.tagName || 'node').toLowerCase();
                if (el.id) return tag + '#' + el.id;
                const cls = typeof el.className === 'string'
                    ? el.className.trim().split(/\\s+/).filter(Boolean).slice(0, 2).join('.')
                    : '';
                return cls ? (tag + '.' + cls) : tag;
            }}

            const overflows = [];
            const rootOvY = slide.scrollHeight - slide.clientHeight;
            const rootOvX = slide.scrollWidth - slide.clientWidth;
            if (slide.clientHeight > 0 && rootOvY > tol) {{
                overflows.push({{
                    selector: hint(slide),
                    axis: 'vertical',
                    overflowPx: Math.round(rootOvY),
                    scrollSize: Math.round(slide.scrollHeight),
                    clientSize: Math.round(slide.clientHeight),
                    isRoot: true
                }});
            }}
            if (slide.clientWidth > 0 && rootOvX > tol) {{
                overflows.push({{
                    selector: hint(slide),
                    axis: 'horizontal',
                    overflowPx: Math.round(rootOvX),
                    scrollSize: Math.round(slide.scrollWidth),
                    clientSize: Math.round(slide.clientWidth),
                    isRoot: true
                }});
            }}

            // Check bounded child containers that could clip content
            slide.querySelectorAll('*').forEach(el => {{
                if (el.closest('.controls, #progress, .keyboard-hint, .speaker-notes')) return;
                const cs = getComputedStyle(el);
                if (cs.display === 'none' || cs.visibility === 'hidden') return;
                const ovY = cs.overflowY;
                const ovX = cs.overflowX;
                if (['hidden', 'clip', 'auto', 'scroll'].includes(ovY) && el.clientHeight > 20) {{
                    const d = el.scrollHeight - el.clientHeight;
                    if (d > tol) {{
                        overflows.push({{
                            selector: hint(el),
                            axis: 'vertical',
                            overflowPx: Math.round(d),
                            scrollSize: Math.round(el.scrollHeight),
                            clientSize: Math.round(el.clientHeight),
                            isRoot: false
                        }});
                    }}
                }}
                if (['hidden', 'clip', 'auto', 'scroll'].includes(ovX) && el.clientWidth > 20) {{
                    const d = el.scrollWidth - el.clientWidth;
                    if (d > tol) {{
                        overflows.push({{
                            selector: hint(el),
                            axis: 'horizontal',
                            overflowPx: Math.round(d),
                            scrollSize: Math.round(el.scrollWidth),
                            clientSize: Math.round(el.clientWidth),
                            isRoot: false
                        }});
                    }}
                }}
            }});

            const brokenImages = [];
            slide.querySelectorAll('img').forEach(img => {{
                const cs = getComputedStyle(img);
                if (cs.display === 'none') return;
                if (!img.complete || img.naturalWidth === 0) {{
                    brokenImages.push({{
                        selector: hint(img),
                        src: img.getAttribute('src') || '(empty)'
                    }});
                }}
            }});

            const usedFonts = new Set();
            slide.querySelectorAll('*').forEach(el => {{
                if (!el.textContent || !el.textContent.trim()) return;
                const first = (getComputedStyle(el).fontFamily || '').split(',')[0].replace(/['"]/g, '').trim().toLowerCase();
                if (first) usedFonts.add(first);
            }});

            const failedFonts = [];
            if (document.fonts && typeof document.fonts.forEach === 'function') {{
                const seen = new Set();
                document.fonts.forEach(f => {{
                    const fam = (f.family || '').replace(/['"]/g, '').trim();
                    const key = fam.toLowerCase();
                    if (!fam || seen.has(key)) return;
                    if (f.status === 'error' || (f.status === 'unloaded' && usedFonts.has(key))) {{
                        seen.add(key);
                        failedFonts.push({{ family: fam, status: f.status }});
                    }}
                }});
            }}

            return {{ overflows, brokenImages, failedFonts, dir: getComputedStyle(slide).direction || 'ltr' }};
        }})()"""
    )
    if not isinstance(raw, dict):
        return {"overflows": [], "brokenImages": [], "failedFonts": [], "dir": "ltr"}
    raw["slide"] = slide_idx + 1
    return raw


def apply_auto_fit(cdp: Any, slide_idx: int, overflow_tol_px: int = 2, min_scale: float = 0.72) -> dict | None:
    """Safely scale down an overflowing slide's content inside a temporary transform wrapper."""
    res = cdp.eval_js(
        f"""(() => {{
            const tol = {int(overflow_tol_px)};
            const minScale = {float(min_scale)};
            const slide = document.querySelector('.slide.active') || document.querySelector('.slide') || document.body;
            const cw = slide.clientWidth || window.innerWidth;
            const ch = slide.clientHeight || window.innerHeight;
            const sw = slide.scrollWidth;
            const sh = slide.scrollHeight;
            const beforeY = Math.max(0, Math.round(sh - ch));
            const beforeX = Math.max(0, Math.round(sw - cw));
            if (beforeY <= tol && beforeX <= tol) return null;

            const scaleX = sw > cw ? (cw / sw) : 1.0;
            const scaleY = sh > ch ? (ch / sh) : 1.0;
            const targetScale = Math.max(minScale, Math.min(scaleX, scaleY) * 0.985);
            const isRtl = (getComputedStyle(slide).direction || 'ltr') === 'rtl';

            // Wrap direct children once if not already wrapped
            let inner = slide.querySelector(':scope > .__h2p_autofit_wrap__');
            if (!inner) {{
                inner = document.createElement('div');
                inner.className = '__h2p_autofit_wrap__';
                inner.style.width = (100 / targetScale).toFixed(4) + '%';
                inner.style.transformOrigin = isRtl ? 'top right' : 'top left';
                inner.style.transform = 'scale(' + targetScale.toFixed(4) + ')';
                inner.style.boxSizing = 'border-box';
                while (slide.firstChild) {{
                    inner.appendChild(slide.firstChild);
                }}
                slide.appendChild(inner);
            }} else {{
                inner.style.transform = 'scale(' + targetScale.toFixed(4) + ')';
            }}
            slide.style.overflow = 'hidden';

            const afterH = inner.getBoundingClientRect().height;
            const afterW = inner.getBoundingClientRect().width;
            return {{
                slide: {slide_idx + 1},
                applied_scale: Math.round(targetScale * 1000) / 1000,
                before_overflow_y_px: beforeY,
                before_overflow_x_px: beforeX,
                after_overflow_y_px: Math.max(0, Math.round(afterH - ch)),
                after_overflow_x_px: Math.max(0, Math.round(afterW - cw))
            }};
        }})()"""
    )
    if res:
        cdp.eval_js("new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))", await_promise=True)
    return res


def inject_font_fallback_css(cdp: Any, font_fallback: str | None) -> None:
    """Inject local fallback font-family rules for offline/intranet RTL resilience."""
    if not font_fallback or not font_fallback.strip():
        return
    fam = font_fallback.strip().replace("'", "").replace('"', "")
    css = f"""
    html, body, .slide, .slide * {{
        font-family: 'Vazirmatn', '{fam}', 'Segoe UI', Tahoma, Arial, sans-serif !important;
    }}
    code, pre, kbd, samp {{
        font-family: 'JetBrains Mono', Consolas, 'Courier New', monospace !important;
    }}
    """
    cdp.eval_js(
        f"""(() => {{
            let st = document.getElementById('__h2p_font_fallback__');
            if (!st) {{
                st = document.createElement('style');
                st.id = '__h2p_font_fallback__';
                document.head.appendChild(st);
            }}
            st.textContent = {json.dumps(css)};
        }})()"""
    )
    cdp.eval_js("new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))", await_promise=True)


def append_slide_preflight_to_report(report: PreflightReport, diag: dict, auto_fit_info: dict | None = None) -> None:
    """Convert raw per-slide JS preflight output into structured PreflightWarning records."""
    s_num = int(diag.get("slide") or 1)
    if auto_fit_info:
        report.auto_fit_adjustments.append(auto_fit_info)
        report.warnings.append(
            PreflightWarning(
                slide=s_num,
                category="auto_fit",
                severity="info",
                message=f"Slide {s_num} scaled to {auto_fit_info['applied_scale']:.3f} to fit overflow",
                selector_hint=".slide",
                details=auto_fit_info,
            )
        )
        # If auto-fit resolved root overflow, skip emitting error for resolved root overflow
        resolved_y = auto_fit_info.get("after_overflow_y_px", 0) <= report.overflow_tolerance_px
        resolved_x = auto_fit_info.get("after_overflow_x_px", 0) <= report.overflow_tolerance_px
    else:
        resolved_y = resolved_x = False

    for ov in diag.get("overflows", []):
        if ov.get("isRoot") and ((ov.get("axis") == "vertical" and resolved_y) or (ov.get("axis") == "horizontal" and resolved_x)):
            continue
        report.warnings.append(
            PreflightWarning(
                slide=s_num,
                category="overflow",
                severity="error" if ov.get("isRoot") else "warning",
                message=f"Slide {s_num} {ov.get('axis')} overflow by {ov.get('overflowPx')}px ({ov.get('selector')})",
                selector_hint=str(ov.get("selector") or ""),
                details=ov,
            )
        )

    for im in diag.get("brokenImages", []):
        entry = {"slide": s_num, **im}
        report.broken_images.append(entry)
        report.warnings.append(
            PreflightWarning(
                slide=s_num,
                category="broken_image",
                severity="error",
                message=f"Slide {s_num} broken image: {im.get('src')}",
                selector_hint=str(im.get("selector") or "img"),
                details=im,
            )
        )

    known_fonts = {f.get("family") for f in report.failed_fonts}
    for fn in diag.get("failedFonts", []):
        fam = fn.get("family")
        if fam not in known_fonts:
            known_fonts.add(fam)
            report.failed_fonts.append({"slide": s_num, **fn})
            report.warnings.append(
                PreflightWarning(
                    slide=s_num,
                    category="failed_font",
                    severity="warning",
                    message=f"Font '{fam}' failed to load (status: {fn.get('status')})",
                    selector_hint="",
                    details=fn,
                )
            )


def preflight_html_file(
    input_path: pathlib.Path,
    slide_ratio: str = "16:9",
    mode: str = "auto",
    offline_strict: bool = False,
    slides_spec: str | None = None,
    browser_path: str | None = None,
    overflow_tol_px: int = 2,
    font_fallback: str | None = None,
) -> PreflightReport:
    """Run standalone preflight inspection on an HTML file without exporting."""
    from cdp_engine import (
        SLIDE_RATIOS_IN,
        CdpSession,
        _inject_slide_css,
        _step_to_slide,
        _wait_assets,
        find_browser,
    )

    in_path = pathlib.Path(input_path).resolve()
    if not in_path.is_file():
        raise FileNotFoundError(f"Input HTML file not found: {in_path}")

    browser_exe = find_browser(browser_path)
    w_in, h_in = SLIDE_RATIOS_IN.get(slide_ratio, (16.0, 9.0))
    vp_w, vp_h = int(round(w_in * 96)), int(round(h_in * 96))

    with CdpSession(browser_exe, offline_strict=offline_strict) as cdp:
        cdp.call(
            "Emulation.setDeviceMetricsOverride",
            {"width": vp_w, "height": vp_h, "deviceScaleFactor": 1.0, "mobile": False},
        )
        cdp.call("Emulation.setEmulatedMedia", {"media": "screen"})
        cdp._events.clear()
        cdp.call("Page.navigate", {"url": in_path.as_uri()})
        cdp.wait_for_event("Page.loadEventFired", timeout=30.0)
        _wait_assets(cdp, 150)

        if font_fallback:
            inject_font_fallback_css(cdp, font_fallback)

        slide_count = int(cdp.eval_js("document.querySelectorAll('.slide').length") or 0)
        detected_mode = mode if mode != "auto" else ("slides" if slide_count >= 2 else "document")

        if detected_mode == "slides" and slide_count >= 1:
            selected_idx = parse_slide_selection(slides_spec, slide_count)
            report = PreflightReport(
                input_file=str(in_path),
                mode=detected_mode,
                total_slides=slide_count,
                selected_slides=[i + 1 for i in selected_idx],
                overflow_tolerance_px=overflow_tol_px,
            )
            _inject_slide_css(cdp, w_in, h_in, hide_controls=True, full_bleed=True)
            for idx in selected_idx:
                _step_to_slide(cdp, idx)
                diag = run_preflight_on_slide(cdp, idx, overflow_tol_px)
                append_slide_preflight_to_report(report, diag)
        else:
            report = PreflightReport(
                input_file=str(in_path),
                mode=detected_mode,
                total_slides=1,
                selected_slides=[1],
                overflow_tolerance_px=overflow_tol_px,
            )
            diag = run_preflight_on_slide(cdp, 0, overflow_tol_px)
            # In continuous document mode, vertical scrollHeight > viewport is expected — skip root vertical overflow
            diag["overflows"] = [o for o in diag.get("overflows", []) if not (o.get("isRoot") and o.get("axis") == "vertical")]
            append_slide_preflight_to_report(report, diag)

        if cdp.blocked_urls:
            report.blocked_urls = list(cdp.blocked_urls)
            for url in report.blocked_urls:
                report.warnings.append(
                    PreflightWarning(
                        slide=0,
                        category="blocked_url",
                        severity="warning",
                        message=f"Strict offline mode blocked external request: {url}",
                        details={"url": url},
                    )
                )
        return report
