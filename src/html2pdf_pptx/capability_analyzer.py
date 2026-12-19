"""Deterministic CSS/DOM capability classifier and fallback router."""

from __future__ import annotations

import math
import re

from render_model import CapabilityClass

_COMPLEX_GRAD_RE = re.compile(r"(radial-gradient|conic-gradient|repeating-linear-gradient|repeating-radial-gradient)", re.IGNORECASE)
_URL_BG_RE = re.compile(r"url\(", re.IGNORECASE)
_SHADOW_BLUR_RE = re.compile(r"rgba?\([^)]+\)\s+(-?\d+(?:\.\d+)?)px\s+(-?\d+(?:\.\d+)?)px\s+(\d+(?:\.\d+)?)px")


def _is_active_css(val: str | None, inactive: tuple[str, ...] = ("none", "", "normal")) -> bool:
    if not val:
        return False
    return val.strip().lower() not in inactive


def _has_complex_transform(transform: str | None) -> bool:
    """Return True if CSS transform involves 3D projection or non-trivial skew."""
    if not transform or transform.strip().lower() == "none":
        return False
    t = transform.strip().lower()
    if "matrix3d(" in t or "perspective(" in t or "rotatex(" in t or "rotatey(" in t or "skew" in t:
        return True
    m = re.match(r"matrix\(\s*([^)]+)\)", t)
    if m:
        parts = [p.strip() for p in m.group(1).split(",")]
        if len(parts) == 6:
            try:
                a, b, c, d = (float(parts[0]), float(parts[1]), float(parts[2]), float(parts[3]))
                # Dot product of column vectors checks orthogonality (skew)
                dot = a * c + b * d
                len1 = math.hypot(a, b)
                len2 = math.hypot(c, d)
                if len1 > 0.01 and len2 > 0.01 and abs(dot / (len1 * len2)) > 0.08:
                    return True
            except ValueError:
                return False
    return False


def _extract_rotation_deg(transform: str | None) -> float:
    """Extract simple 2D rotation angle in degrees from a CSS matrix() transform."""
    if not transform or transform.strip().lower() == "none":
        return 0.0
    m = re.match(r"matrix\(\s*([^)]+)\)", transform.strip().lower())
    if not m:
        return 0.0
    parts = [p.strip() for p in m.group(1).split(",")]
    if len(parts) == 6:
        try:
            a, b = float(parts[0]), float(parts[1])
            ang = math.degrees(math.atan2(b, a))
            return ang if abs(ang) > 0.2 else 0.0
        except ValueError:
            return 0.0
    return 0.0


def _has_complex_clip_path(clip_path: str | None) -> bool:
    if not clip_path:
        return False
    cp = clip_path.strip().lower()
    if cp in ("none", ""):
        return False
    # Simple rectangle inset with zero or tiny rounding can often be ignored; polygons/paths/circles need raster
    if cp.startswith("inset(") and "round" not in cp:
        return False
    return True


def _has_multi_layer_bg(bg_image: str | None) -> bool:
    if not bg_image or bg_image.strip().lower() == "none":
        return False
    if _COMPLEX_GRAD_RE.search(bg_image):
        return True
    # Count top-level commas separating background layers
    depth = 0
    layers = 1
    for ch in bg_image:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth = max(0, depth - 1)
        elif ch == "," and depth == 0:
            layers += 1
    if layers >= 2:
        return True
    if _URL_BG_RE.search(bg_image):
        return True
    return False


def _has_heavy_shadow(box_shadow: str | None) -> bool:
    if not box_shadow or box_shadow.strip().lower() == "none":
        return False
    # Multiple layered shadows or large soft blur (>= 18px) look far cleaner in backdrop layer
    blur_values = [float(m.group(3)) for m in _SHADOW_BLUR_RE.finditer(box_shadow)]
    if not blur_values:
        return "inset" in box_shadow.lower()
    if len(blur_values) >= 2 and any(b >= 14.0 for b in blur_values):
        return True
    if "inset" in box_shadow.lower():
        return True
    return any(b >= 22.0 for b in blur_values)


def _compute_svg_complexity(svg_info: dict) -> tuple[int, list[str]]:
    reasons: list[str] = []
    score = 0
    if svg_info.get("hasFilter"):
        reasons.append("svg-filter")
        score += 50
    if svg_info.get("hasMask"):
        reasons.append("svg-mask")
        score += 40
    if svg_info.get("hasAnimate"):
        reasons.append("svg-animation")
        score += 40
    if svg_info.get("hasForeignObject"):
        reasons.append("svg-foreignObject")
        score += 60
    if svg_info.get("hasPattern"):
        reasons.append("svg-pattern")
        score += 25
    if svg_info.get("hasUnsupportedGradient"):
        reasons.append("svg-complex-gradient")
        score += 20
    el_count = int(svg_info.get("elementCount") or 0)
    if el_count > 120:
        reasons.append(f"svg-high-complexity ({el_count} elements)")
        score += 45
    elif el_count > 60:
        score += 15
    return score, reasons


class CapabilityAnalyzer:
    """Deterministic analyzer classifying extracted DOM elements for Hybrid/Editable export."""

    def classify_element(self, raw_el: dict) -> tuple[CapabilityClass, str | None]:
        """Classify a single raw DOM element descriptor into (CapabilityClass, fallback_reason)."""
        kind = str(raw_el.get("kind") or "box").lower()
        export_hint = (raw_el.get("exportHint") or "").strip().lower() or None
        has_text = bool(raw_el.get("hasTextDescendants"))

        # Explicit author override
        if export_hint == "raster":
            return CapabilityClass.RASTER_FALLBACK, "explicit data-export=raster"

        if export_hint == "native":
            if kind == "text":
                return CapabilityClass.TEXT_NATIVE, None
            if kind == "table":
                return CapabilityClass.TABLE_NATIVE, None
            if kind == "img":
                return CapabilityClass.IMAGE_NATIVE, None
            if kind == "svg":
                return CapabilityClass.SVG_NATIVE, None
            if kind == "canvas":
                return CapabilityClass.CHART_NATIVE, "canvas cannot be native shape; rasterized"
            return CapabilityClass.SHAPE_NATIVE, None

        # Unsupported or risky CSS effects
        backdrop_filter = raw_el.get("backdropFilter")
        css_filter = raw_el.get("filter")
        mix_blend = raw_el.get("mixBlendMode")
        bg_blend = raw_el.get("backgroundBlendMode")
        mask_img = raw_el.get("maskImage")
        clip_path = raw_el.get("clipPath")
        transform = raw_el.get("transform")
        bg_img = raw_el.get("bgImage")
        box_shadow = raw_el.get("boxShadow")
        bg_clip = (raw_el.get("backgroundClip") or "").lower()
        stroke_w = float(raw_el.get("textStrokeWidth") or 0.0)
        writing_mode = (raw_el.get("writingMode") or "").lower()

        if kind == "canvas":
            return CapabilityClass.RASTER_FALLBACK, "canvas/chart element"

        if kind == "svg":
            score, reasons = _compute_svg_complexity(raw_el)
            if score >= 35 or reasons:
                return CapabilityClass.RASTER_FALLBACK, f"complex svg ({', '.join(reasons)})"
            return CapabilityClass.SVG_NATIVE, None

        if kind == "text":
            if "text" in bg_clip:
                return CapabilityClass.RASTER_FALLBACK, "background-clip: text"
            if stroke_w > 0.2:
                return CapabilityClass.RASTER_FALLBACK, "text-stroke effect"
            if writing_mode.startswith("vertical"):
                return CapabilityClass.RASTER_FALLBACK, "vertical writing-mode"
            if _is_active_css(css_filter):
                return CapabilityClass.RASTER_FALLBACK, "css filter on text"
            if _has_complex_transform(transform):
                return CapabilityClass.RASTER_FALLBACK, "complex 3D/skew transform on text"
            return CapabilityClass.TEXT_NATIVE, None

        if kind == "table":
            if _is_active_css(css_filter):
                return CapabilityClass.RASTER_FALLBACK, "css filter on table"
            if _has_complex_transform(transform):
                return CapabilityClass.RASTER_FALLBACK, "complex 3D/skew transform on table"
            return CapabilityClass.TABLE_NATIVE, None

        if kind == "img":
            if _is_active_css(css_filter):
                return CapabilityClass.RASTER_FALLBACK, "css filter on image"
            if _is_active_css(mask_img) or _has_complex_clip_path(clip_path):
                return CapabilityClass.RASTER_FALLBACK, "css mask/clip-path on image"
            if _is_active_css(mix_blend):
                return CapabilityClass.RASTER_FALLBACK, "mix-blend-mode on image"
            return CapabilityClass.IMAGE_NATIVE, None

        # Visual box / container
        if _is_active_css(backdrop_filter):
            if has_text:
                return CapabilityClass.BACKDROP_LAYER, "backdrop-filter effect"
            return CapabilityClass.RASTER_FALLBACK, "backdrop-filter effect"

        if _is_active_css(css_filter):
            if has_text:
                return CapabilityClass.BACKDROP_LAYER, "css filter on container"
            return CapabilityClass.RASTER_FALLBACK, "css filter effect"

        if _is_active_css(mix_blend) or _is_active_css(bg_blend):
            if has_text:
                return CapabilityClass.BACKDROP_LAYER, "css blend mode"
            return CapabilityClass.RASTER_FALLBACK, "css blend mode"

        if _is_active_css(mask_img) or _has_complex_clip_path(clip_path):
            if has_text:
                return CapabilityClass.BACKDROP_LAYER, "css mask/clip-path"
            return CapabilityClass.RASTER_FALLBACK, "css mask/clip-path"

        if _has_complex_transform(transform):
            if has_text:
                return CapabilityClass.BACKDROP_LAYER, "complex 3D/skew transform"
            return CapabilityClass.RASTER_FALLBACK, "complex 3D/skew transform"

        if _has_multi_layer_bg(bg_img):
            if has_text:
                return CapabilityClass.BACKDROP_LAYER, "radial/conic/multi-layer gradient"
            return CapabilityClass.RASTER_FALLBACK, "radial/conic/multi-layer gradient"

        if _has_heavy_shadow(box_shadow):
            return CapabilityClass.BACKDROP_LAYER, "layered/soft box-shadow"

        return CapabilityClass.SHAPE_NATIVE, None

    def slide_needs_backdrop(
        self,
        raw_slide: dict,
        classified_boxes: list[tuple[dict, CapabilityClass, str | None]],
    ) -> tuple[bool, list[str]]:
        """Determine whether Smart Visual-Backdrop Separation should run for this slide."""
        reasons: list[str] = []

        slide_bg_img = raw_slide.get("slideBgImage")
        if _has_multi_layer_bg(slide_bg_img):
            reasons.append("slide background gradient/image layer")
        if _is_active_css(raw_slide.get("slideBgBlendMode")):
            reasons.append("slide background-blend-mode")
        if _is_active_css(raw_slide.get("slideFilter")):
            reasons.append("slide css filter")

        # Decorative pseudo-elements (e.g., complex ::before/::after ribbons or blurs)
        for p_name in ("beforeBar", "afterBar"):
            p = raw_slide.get(p_name)
            if isinstance(p, dict):
                if _has_multi_layer_bg(p.get("bgImage")) or _is_active_css(p.get("filter")) or _is_active_css(p.get("backdropFilter")):
                    reasons.append(f"slide {p_name} decorative CSS effect")

        for _bx, cap, reason in classified_boxes:
            if cap == CapabilityClass.BACKDROP_LAYER and reason:
                if reason not in reasons:
                    reasons.append(reason)

        return (len(reasons) > 0), reasons

    @staticmethod
    def extract_rotation_deg(transform: str | None) -> float:
        return _extract_rotation_deg(transform)
