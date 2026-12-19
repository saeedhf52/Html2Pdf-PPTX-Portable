"""Generic intermediate representation (IR) for HTML slide rendering and export."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum


class CapabilityClass(str, Enum):
    """Deterministic export capability classification for each DOM node."""

    TEXT_NATIVE = "TEXT_NATIVE"
    SHAPE_NATIVE = "SHAPE_NATIVE"
    IMAGE_NATIVE = "IMAGE_NATIVE"
    SVG_NATIVE = "SVG_NATIVE"
    TABLE_NATIVE = "TABLE_NATIVE"
    CHART_NATIVE = "CHART_NATIVE"
    RASTER_FALLBACK = "RASTER_FALLBACK"
    BACKDROP_LAYER = "BACKDROP_LAYER"
    UNSUPPORTED = "UNSUPPORTED"


@dataclass
class BBox:
    """Axis-aligned bounding box in CSS pixels (or target coordinate units)."""

    x: float
    y: float
    w: float
    h: float

    @property
    def area(self) -> float:
        return max(0.0, self.w) * max(0.0, self.h)

    def clamped_area(self, max_w: float, max_h: float) -> float:
        x1 = max(0.0, self.x)
        y1 = max(0.0, self.y)
        x2 = min(max_w, self.x + self.w)
        y2 = min(max_h, self.y + self.h)
        return max(0.0, x2 - x1) * max(0.0, y2 - y1)

    def to_inches(self, sx: float, sy: float) -> tuple[float, float, float, float]:
        return (self.x * sx, self.y * sy, max(0.0, self.w * sx), max(0.0, self.h * sy))


@dataclass
class RenderTextRun:
    """Directional inline text run with styling and optional hyperlink."""

    text: str
    font_name: str = "Vazirmatn"
    font_size_pt: float = 14.0
    bold: bool = False
    italic: bool = False
    underline: bool = False
    color: str = "1D2D35"
    hyperlink: str | None = None
    direction: str = "auto"  # auto | rtl | ltr
    lang: str | None = None


@dataclass
class RenderTextParagraph:
    """Text paragraph containing ordered directional runs."""

    runs: list[RenderTextRun] = field(default_factory=list)
    align: str = "r"  # l | ctr | r | just
    rtl: bool = True
    space_after_pt: float = 0.0
    line_spacing_pct: int | None = None  # e.g. 135000 = 135%
    bullet_char: str | None = None
    list_level: int = 0


@dataclass
class RenderNode:
    """Base node in the selector-independent render tree."""

    node_id: str
    bbox: BBox
    z_index: int = 0
    opacity: float = 1.0
    rotation_deg: float = 0.0
    capability: CapabilityClass = CapabilityClass.SHAPE_NATIVE
    fallback_reason: str | None = None
    selector_hint: str = ""
    export_hint: str | None = None  # "raster" | "native" | None


@dataclass
class RenderText(RenderNode):
    """Native editable text block."""

    paragraphs: list[RenderTextParagraph] = field(default_factory=list)
    valign: str = "t"  # t | ctr | b
    margin_in: tuple[float, float, float, float] = (0.0, 0.0, 0.0, 0.0)
    name: str = "TextBox"
    capability: CapabilityClass = CapabilityClass.TEXT_NATIVE


@dataclass
class RenderShape(RenderNode):
    """Native geometric shape with solid/gradient fill, stroke, and optional shadow."""

    geom: str = "rect"  # rect | roundRect | ellipse | line
    corner_adj: int | None = None
    fill_color: str | None = None
    fill_alpha: int = 100000
    grad_stops: list[tuple[int, str]] | None = None
    grad_angle_deg: float = 0.0
    line_color: str | None = None
    line_width_pt: float = 0.0
    line_alpha: int = 100000
    shadow: dict | None = None
    hyperlink: str | None = None
    name: str = "Shape"
    capability: CapabilityClass = CapabilityClass.SHAPE_NATIVE


@dataclass
class RenderImage(RenderNode):
    """Native embedded bitmap image."""

    data: bytes = b""
    ext: str = "jpeg"  # jpeg | png
    corner_adj: int | None = None
    object_fit: str = "fill"
    hyperlink: str | None = None
    name: str = "Picture"
    capability: CapabilityClass = CapabilityClass.IMAGE_NATIVE


@dataclass
class RenderSVG(RenderNode):
    """Inline SVG vector payload with optional PNG fallback for OOXML svgBlip."""

    svg_xml: str = ""
    png_fallback: bytes | None = None
    complexity_score: int = 0
    reasons: list[str] = field(default_factory=list)
    name: str = "VectorGraphic"
    capability: CapabilityClass = CapabilityClass.SVG_NATIVE


@dataclass
class RenderTableCell:
    """Single cell within a RenderTable."""

    paragraphs: list[RenderTextParagraph] = field(default_factory=list)
    colspan: int = 1
    rowspan: int = 1
    is_header: bool = False
    fill_color: str | None = None
    fill_alpha: int = 100000
    border_color: str | None = None
    border_width_pt: float = 0.75
    valign: str = "ctr"
    padding_in: tuple[float, float, float, float] = (0.05, 0.05, 0.04, 0.04)


@dataclass
class RenderTable(RenderNode):
    """Native HTML table mapped to OOXML DrawingML table."""

    rows: list[list[RenderTableCell]] = field(default_factory=list)
    col_widths_px: list[float] = field(default_factory=list)
    row_heights_px: list[float] = field(default_factory=list)
    rtl: bool = False
    name: str = "Table"
    capability: CapabilityClass = CapabilityClass.TABLE_NATIVE


@dataclass
class RenderChart(RenderNode):
    """Detected chart region (preserved via crisp HiDPI raster fallback unless structured)."""

    chart_kind: str = "canvas"
    fallback_png: bytes | None = None
    name: str = "Chart"
    capability: CapabilityClass = CapabilityClass.CHART_NATIVE


@dataclass
class RenderFallbackImage(RenderNode):
    """HiDPI rasterized fallback for unsupported CSS effects, complex SVGs, or backdrop layers."""

    data: bytes = b""
    ext: str = "png"
    corner_adj: int | None = None
    is_backdrop: bool = False
    name: str = "FallbackLayer"
    capability: CapabilityClass = CapabilityClass.RASTER_FALLBACK


@dataclass
class RenderSlide:
    """Abstract single slide containing background styling, nodes, notes, and hyperlinks."""

    index: int
    width_px: float
    height_px: float
    bg_color: str | None = None
    bg_grad_stops: list[tuple[int, str]] | None = None
    bg_grad_angle_deg: float = 115.0
    needs_backdrop: bool = False
    backdrop_reasons: list[str] = field(default_factory=list)
    backdrop_png: bytes | None = None
    nodes: list[RenderNode] = field(default_factory=list)
    notes: str = ""
    links: list[dict] = field(default_factory=list)
    strategy: str = "native"  # native | hybrid-element | hybrid-backdrop | exact


@dataclass
class RenderDocument:
    """Abstract multi-slide document ready for OOXML serialization and fidelity audit."""

    title: str
    slide_w_in: float
    slide_h_in: float
    slides: list[RenderSlide] = field(default_factory=list)
    metadata: dict = field(default_factory=dict)
