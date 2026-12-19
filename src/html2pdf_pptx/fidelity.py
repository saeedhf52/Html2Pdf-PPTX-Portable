"""Post-export Fidelity Audit report generator and validator."""

from __future__ import annotations

import datetime
import json
import pathlib
from typing import Any

from preflight import PreflightReport
from render_model import (
    CapabilityClass,
    RenderChart,
    RenderDocument,
    RenderFallbackImage,
    RenderImage,
    RenderShape,
    RenderSVG,
    RenderTable,
    RenderText,
)

VERSION = "1.2.0"


def compute_fidelity_report(
    input_file: str,
    output_file: str,
    output_format: str,
    detected_mode: str,
    page_count: int,
    output_size_bytes: int,
    render_doc: RenderDocument | None = None,
    preflight: PreflightReport | None = None,
    template_used: str | None = None,
    template_warnings: list[str] | None = None,
    offline_strict: bool = False,
    auto_fit: bool = False,
) -> dict[str, Any]:
    """Compute an honest, machine-readable *.fidelity.json audit report."""
    counts: dict[str, int] = {
        "text_native": 0,
        "shape_native": 0,
        "image_native": 0,
        "svg_native": 0,
        "table_native": 0,
        "chart_native": 0,
        "raster_fallback": 0,
        "backdrop_layer": 0,
        "unsupported": 0,
    }
    native_area = 0.0
    raster_area = 0.0
    backdrop_slides = 0
    slide_summaries: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []

    if preflight is not None:
        for w in preflight.warnings:
            warnings.append(
                {
                    "slide": w.slide,
                    "source": "preflight",
                    "category": w.category,
                    "severity": w.severity,
                    "selector_hint": w.selector_hint,
                    "reason": w.message,
                }
            )

    for tw in template_warnings or []:
        warnings.append(
            {
                "slide": 0,
                "source": "template",
                "category": "template_warning",
                "severity": "warning",
                "selector_hint": "",
                "reason": tw,
            }
        )

    if render_doc is not None:
        for rs in render_doc.slides:
            s_native = 0
            s_raster = 0
            s_warns: list[str] = []
            if rs.needs_backdrop:
                backdrop_slides += 1
            for node in rs.nodes:
                area = node.bbox.clamped_area(rs.width_px, rs.height_px)
                if isinstance(node, RenderText):
                    counts["text_native"] += 1
                    s_native += 1
                    native_area += area
                elif isinstance(node, RenderShape):
                    counts["shape_native"] += 1
                    s_native += 1
                    native_area += area
                elif isinstance(node, RenderTable):
                    counts["table_native"] += 1
                    s_native += 1
                    native_area += area
                elif isinstance(node, RenderSVG):
                    counts["svg_native"] += 1
                    s_native += 1
                    native_area += area
                elif isinstance(node, RenderImage):
                    counts["image_native"] += 1
                    s_native += 1
                    native_area += area
                elif isinstance(node, RenderChart):
                    counts["raster_fallback"] += 1
                    s_raster += 1
                    raster_area += area
                    reason = node.fallback_reason or "canvas/chart element rasterized"
                    s_warns.append(reason)
                    warnings.append(
                        {
                            "slide": rs.index + 1,
                            "source": "fallback",
                            "category": "raster_fallback",
                            "severity": "info",
                            "selector_hint": node.selector_hint or "canvas",
                            "reason": reason,
                        }
                    )
                elif isinstance(node, RenderFallbackImage):
                    if node.is_backdrop or node.capability == CapabilityClass.BACKDROP_LAYER:
                        counts["backdrop_layer"] += 1
                        raster_area += area
                        reason = node.fallback_reason or "visual backdrop separation"
                        s_warns.append(f"backdrop: {reason}")
                        warnings.append(
                            {
                                "slide": rs.index + 1,
                                "source": "fallback",
                                "category": "backdrop_layer",
                                "severity": "info",
                                "selector_hint": node.selector_hint or ".slide",
                                "reason": reason,
                            }
                        )
                    else:
                        counts["raster_fallback"] += 1
                        s_raster += 1
                        raster_area += area
                        reason = node.fallback_reason or "unsupported CSS rasterized"
                        s_warns.append(reason)
                        warnings.append(
                            {
                                "slide": rs.index + 1,
                                "source": "fallback",
                                "category": "raster_fallback",
                                "severity": "info",
                                "selector_hint": node.selector_hint,
                                "reason": reason,
                            }
                        )
                else:
                    counts["unsupported"] += 1

            slide_summaries.append(
                {
                    "slide": rs.index + 1,
                    "strategy": rs.strategy,
                    "native_nodes": s_native,
                    "raster_nodes": s_raster,
                    "backdrop_used": rs.needs_backdrop,
                    "backdrop_reasons": list(rs.backdrop_reasons),
                    "warnings": s_warns,
                }
            )

        native_total = (
            counts["text_native"]
            + counts["shape_native"]
            + counts["image_native"]
            + counts["svg_native"]
            + counts["table_native"]
            + counts["chart_native"]
        )
        raster_total = counts["raster_fallback"] + counts["backdrop_layer"]
        content_total = native_total + counts["raster_fallback"] + counts["unsupported"]
        native_el_pct = round((native_total / max(1, content_total)) * 100.0, 1) if content_total > 0 else 100.0
        total_area = native_area + raster_area
        native_area_pct = round((native_area / total_area) * 100.0, 1) if total_area > 0 else 100.0
        raster_area_pct = round(100.0 - native_area_pct, 1) if total_area > 0 else 0.0
        structural_score = native_el_pct
    else:
        native_total = 0
        raster_total = page_count if output_format == "pptx-exact" else 0
        native_el_pct = 0.0 if output_format in ("pptx-exact", "pdf-screenshot") else 100.0
        native_area_pct = native_el_pct
        raster_area_pct = round(100.0 - native_area_pct, 1)
        structural_score = native_el_pct

    preflight_dict = preflight.to_dict() if preflight is not None else None
    preflight_errors = preflight_dict["error_count"] if preflight_dict else 0
    validation_passed = bool(output_size_bytes > 0 and preflight_errors == 0)

    return {
        "schema_version": "1.0",
        "tool": "Html2Pdf & PPTX Portable",
        "version": VERSION,
        "timestamp": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "input_file": input_file,
        "output_file": output_file,
        "output_format": output_format,
        "detected_mode": detected_mode,
        "page_count": page_count,
        "output_size_bytes": output_size_bytes,
        "offline_strict": offline_strict,
        "auto_fit": auto_fit,
        "template_used": template_used,
        "validation_passed": validation_passed,
        "element_coverage": {
            **counts,
            "native_total": native_total,
            "raster_total": raster_total,
            "native_element_pct": native_el_pct,
        },
        "area_coverage": {
            "native_area_pct": native_area_pct,
            "raster_area_pct": raster_area_pct,
            "backdrop_slides_count": backdrop_slides,
        },
        "scores": {
            "structural_editability_score": structural_score,
            "structural_editability_formula": "native_content_nodes / (native_content_nodes + raster_fallback_nodes + unsupported_nodes) * 100",
            "pixel_similarity_score": None,
            "pixel_similarity_note": "Structural/coverage-based audit only; desktop PowerPoint re-rendering is not invoked locally.",
        },
        "preflight": preflight_dict,
        "warnings": warnings,
        "slides": slide_summaries,
    }


def format_fidelity_summary(report: dict[str, Any]) -> str:
    """Render a concise single-block summary string for CLI or GUI dialogs."""
    score = report.get("scores", {}).get("structural_editability_score", 0.0)
    ec = report.get("element_coverage", {})
    pf = report.get("preflight") or {}
    status = "PASSED" if report.get("validation_passed") else "FAILED"
    lines = [
        f"Validation: {status} | Format: {report.get('output_format')} | Pages: {report.get('page_count')}",
        f"Structural Editability Score: {score:.1f}% (Native: {ec.get('native_total', 0)}, Raster Fallback: {ec.get('raster_fallback', 0)}, Backdrop Layers: {ec.get('backdrop_layer', 0)})",
        f"Preflight Errors: {pf.get('error_count', 0)} | Warnings: {pf.get('warning_count', 0)} | Blocked Offline URLs: {len(pf.get('blocked_urls') or [])}",
    ]
    return "\n".join(lines)


def save_fidelity_report(report: dict[str, Any], path: pathlib.Path) -> pathlib.Path:
    out = pathlib.Path(path).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return out


def load_fidelity_report(path: pathlib.Path) -> dict[str, Any]:
    p = pathlib.Path(path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"Fidelity report not found: {p}")
    return json.loads(p.read_text(encoding="utf-8"))
