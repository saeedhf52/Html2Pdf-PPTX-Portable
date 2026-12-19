"""Hybrid & generic Editable PPTX slide extraction engine powered by RenderNode IR."""

from __future__ import annotations

from typing import Any

from capability_analyzer import CapabilityAnalyzer
from dom_extractor import EXTRACT_SLIDE_JS, build_render_slide
from render_model import RenderDocument, RenderSlide


def extract_render_slide_via_cdp(
    cdp: Any,
    slide_idx: int,
    ppt_w_in: float,
    ppt_h_in: float,
    vp_w: int,
    vp_h: int,
    mode: str = "hybrid",  # hybrid | editable
    font_fallback: str | None = None,
    analyzer: CapabilityAnalyzer | None = None,
) -> RenderSlide:
    """Extract the currently active slide via CDP into a classified RenderSlide IR."""
    an = analyzer or CapabilityAnalyzer()
    raw = cdp.eval_js(EXTRACT_SLIDE_JS)
    if not isinstance(raw, dict):
        return RenderSlide(index=slide_idx, width_px=float(vp_w), height_px=float(vp_h), strategy=mode)
    return build_render_slide(
        cdp=cdp,
        raw=raw,
        slide_idx=slide_idx,
        analyzer=an,
        ppt_w_in=ppt_w_in,
        ppt_h_in=ppt_h_in,
        vp_w=vp_w,
        vp_h=vp_h,
        mode=mode,
        font_fallback=font_fallback,
        capture_images=True,
    )


def build_render_document(
    title: str,
    slide_w_in: float,
    slide_h_in: float,
    slides: list[RenderSlide],
    metadata: dict | None = None,
) -> RenderDocument:
    """Assemble a RenderDocument ready for OOXML serialization and fidelity auditing."""
    return RenderDocument(
        title=title,
        slide_w_in=slide_w_in,
        slide_h_in=slide_h_in,
        slides=slides,
        metadata=metadata or {},
    )
