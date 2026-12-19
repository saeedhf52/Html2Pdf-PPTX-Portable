"""Pure-Python OOXML PowerPoint (.pptx) builder with zero third-party dependencies.

Supports native shapes, gradients, images, DrawingML tables (<a:tbl> with RTL),
inline SVG vector embedding (svgBlip + PNG fallback), bidirectional RTL/LTR runs,
bullets, hyperlinks, speaker notes, and corporate .pptx template injection.
"""

from __future__ import annotations

import datetime
import io
import pathlib
import re
import zipfile
from dataclasses import dataclass, field
from typing import Any
from xml.sax.saxutils import escape

from render_model import (
    RenderChart,
    RenderDocument,
    RenderFallbackImage,
    RenderImage,
    RenderShape,
    RenderSVG,
    RenderTable,
    RenderText,
    RenderTextParagraph,
)

_ARABIC_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]")
_ARABIC_ONLY_RE = re.compile(r"[\u0621-\u063A\u0641-\u064A\u0660-\u0669]")
_PERSIAN_ONLY_RE = re.compile(r"[\u067E\u0686\u0698\u06AF\u06CC\u06A9\u06F0-\u06F9]")

EMU_PER_INCH = 914400
EMU_PER_PT = 12700


def _emu(inches: float) -> int:
    return int(round(inches * EMU_PER_INCH))


def _hex6(color: str | None, default: str = "000000") -> str:
    if not color:
        return default
    c = color.strip().lstrip("#")
    if len(c) == 3:
        c = "".join(ch * 2 for ch in c)
    if len(c) >= 6:
        return c[:6].upper()
    return default


def _infer_run_lang(text: str, direction: str = "auto", explicit_lang: str | None = None) -> str:
    if explicit_lang:
        return explicit_lang
    if direction == "ltr" and not _ARABIC_RE.search(text):
        return "en-US"
    if _PERSIAN_ONLY_RE.search(text):
        return "fa-IR"
    if _ARABIC_RE.search(text):
        if _ARABIC_ONLY_RE.search(text) and not _PERSIAN_ONLY_RE.search(text):
            return "fa-IR"
        return "fa-IR"
    return "en-US"


@dataclass
class TextRun:
    text: str
    font_name: str = "Vazirmatn"
    font_size_pt: float = 14.0
    bold: bool = False
    italic: bool = False
    color: str = "1D2D35"
    hyperlink: str | None = None
    underline: bool = False
    direction: str = "auto"  # auto | rtl | ltr
    lang: str | None = None


@dataclass
class TextParagraph:
    runs: list[TextRun] = field(default_factory=list)
    align: str = "r"  # l | ctr | r | just
    rtl: bool = True
    space_after_pt: float = 0.0
    line_spacing_pct: int | None = None  # e.g. 135000 = 135%
    bullet_char: str | None = None


@dataclass
class ShapeItem:
    x_in: float
    y_in: float
    w_in: float
    h_in: float
    geom: str = "rect"  # rect | roundRect | ellipse
    corner_adj: int | None = None  # 0..50000 for roundRect
    fill_color: str | None = None  # hex RRGGBB
    fill_alpha: int = 100000  # 0..100000
    grad_stops: list[tuple[int, str]] | None = None  # [(pos_0_100000, hex), ...]
    grad_angle_deg: float = 0.0
    line_color: str | None = None
    line_width_pt: float = 1.0
    line_alpha: int = 100000
    paragraphs: list[TextParagraph] = field(default_factory=list)
    margin_in: tuple[float, float, float, float] = (0.04, 0.04, 0.02, 0.02)  # l, r, t, b
    valign: str = "t"  # t | ctr | b
    hyperlink: str | None = None
    rotation_deg: float = 0.0
    opacity: float = 1.0
    name: str = "Shape"


@dataclass
class ImageItem:
    x_in: float
    y_in: float
    w_in: float
    h_in: float
    data: bytes
    ext: str = "jpeg"  # jpeg | png
    corner_adj: int | None = None
    hyperlink: str | None = None
    name: str = "Picture"


@dataclass
class SvgItem:
    x_in: float
    y_in: float
    w_in: float
    h_in: float
    svg_bytes: bytes
    png_bytes: bytes
    name: str = "SvgGraphic"


@dataclass
class TableCellItem:
    paragraphs: list[TextParagraph] = field(default_factory=list)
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
class TableItem:
    x_in: float
    y_in: float
    w_in: float
    h_in: float
    rows: list[list[TableCellItem]] = field(default_factory=list)
    col_widths_in: list[float] = field(default_factory=list)
    row_heights_in: list[float] = field(default_factory=list)
    rtl: bool = False
    name: str = "Table"


@dataclass
class SlideSpec:
    bg_color: str | None = None
    bg_grad_stops: list[tuple[int, str]] | None = None
    bg_grad_angle_deg: float = 115.0
    shapes: list[ShapeItem] = field(default_factory=list)
    images: list[ImageItem] = field(default_factory=list)
    tables: list[TableItem] = field(default_factory=list)
    svgs: list[SvgItem] = field(default_factory=list)
    ordered_items: list[Any] | None = None  # optional strict z-order list
    notes: str = ""


_THEME1_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="102B3A"/></a:dk2>
      <a:lt2><a:srgbClr val="F7F7F3"/></a:lt2>
      <a:accent1><a:srgbClr val="1D7880"/></a:accent1>
      <a:accent2><a:srgbClr val="C69A50"/></a:accent2>
      <a:accent3><a:srgbClr val="5B8E70"/></a:accent3>
      <a:accent4><a:srgbClr val="173D4B"/></a:accent4>
      <a:accent5><a:srgbClr val="61727A"/></a:accent5>
      <a:accent6><a:srgbClr val="DCEFEE"/></a:accent6>
      <a:hlink><a:srgbClr val="1D7880"/></a:hlink>
      <a:folHlink><a:srgbClr val="173D4B"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont>
        <a:latin typeface="Vazirmatn"/>
        <a:ea typeface=""/>
        <a:cs typeface="Vazirmatn"/>
      </a:majorFont>
      <a:minorFont>
        <a:latin typeface="Vazirmatn"/>
        <a:ea typeface=""/>
        <a:cs typeface="Vazirmatn"/>
      </a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
  <a:objectDefaults/>
  <a:extraClrSchemeLst/>
</a:theme>"""

_SLIDE_MASTER_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483649" r:id="rId1"/>
  </p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle><a:lvl1pPr algn="r"><a:defRPr sz="3200"/></a:lvl1pPr></p:titleStyle>
    <p:bodyStyle><a:lvl1pPr algn="r"><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle>
    <p:otherStyle><a:lvl1pPr algn="r"><a:defRPr sz="1600"/></a:lvl1pPr></p:otherStyle>
  </p:txStyles>
</p:sldMaster>"""

_SLIDE_LAYOUT_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
             type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>"""

_NOTES_MASTER_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
               xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
               xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="457200"/><a:ext cx="5486400" cy="4114800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="4953000"/><a:ext cx="5486400" cy="3657600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
</p:notesMaster>"""


def _grad_fill_xml(stops: list[tuple[int, str]], angle_deg: float) -> str:
    ooxml_deg = (angle_deg - 90.0) % 360.0
    ang = int(round(ooxml_deg * 60000))
    gs = "".join(
        f'<a:gs pos="{max(0, min(100000, pos))}"><a:srgbClr val="{_hex6(col)}"/></a:gs>'
        for pos, col in stops
    )
    return f'<a:gradFill rotWithShape="1"><a:gsLst>{gs}</a:gsLst><a:lin ang="{ang}" scaled="1"/></a:gradFill>'


def _solid_fill_xml(color_hex: str, alpha: int = 100000) -> str:
    if alpha < 100000:
        return f'<a:solidFill><a:srgbClr val="{_hex6(color_hex)}"><a:alpha val="{max(0, min(100000, alpha))}"/></a:srgbClr></a:solidFill>'
    return f'<a:solidFill><a:srgbClr val="{_hex6(color_hex)}"/></a:solidFill>'


def _serialize_paragraphs_xml(paragraphs: list[TextParagraph], get_hlink_rid) -> str:
    p_xmls: list[str] = []
    for p in paragraphs:
        has_rtl_chars = any(_ARABIC_RE.search(r.text) for r in p.runs)
        is_rtl_para = bool(p.rtl and has_rtl_chars)
        rtl_attr = ' rtl="1"' if is_rtl_para else ' rtl="0"'
        spc_xml = f'<a:spcAft><a:spcPts val="{int(round(p.space_after_pt * 100))}"/></a:spcAft>' if p.space_after_pt > 0 else ""
        ln_spc = f'<a:lnSpc><a:spcPct val="{p.line_spacing_pct}"/></a:lnSpc>' if p.line_spacing_pct else ""
        bullet_xml = f'<a:buChar char="{escape(p.bullet_char)}"/>' if p.bullet_char else ""
        r_xmls: list[str] = []
        for r in p.runs:
            sz = max(400, int(round(r.font_size_pt * 100)))
            b_attr = ' b="1"' if r.bold else ""
            i_attr = ' i="1"' if r.italic else ""
            u_attr = ' u="sng"' if r.underline else ""
            r_hlink = f'<a:hlinkClick r:id="{get_hlink_rid(r.hyperlink)}"/>' if r.hyperlink else ""
            fn = escape(r.font_name)
            run_lang = _infer_run_lang(r.text, r.direction, r.lang)
            # Split embedded newlines into line breaks cleanly
            parts = r.text.split("\n")
            for pi, seg in enumerate(parts):
                if pi > 0:
                    r_xmls.append(f'<a:br><a:rPr lang="{run_lang}" sz="{sz}"/></a:br>')
                if seg:
                    r_xmls.append(
                        f'<a:r><a:rPr lang="{run_lang}" sz="{sz}"{b_attr}{i_attr}{u_attr} dirty="0">'
                        f'<a:solidFill><a:srgbClr val="{_hex6(r.color)}"/></a:solidFill>'
                        f'<a:latin typeface="{fn}"/><a:cs typeface="{fn}"/>'
                        f'{r_hlink}</a:rPr><a:t>{escape(seg)}</a:t></a:r>'
                    )
        if not r_xmls:
            r_xmls.append('<a:endParaRPr lang="en-US"/>')
        p_xmls.append(
            f'<a:p><a:pPr algn="{p.align}"{rtl_attr}>{ln_spc}{spc_xml}{bullet_xml}</a:pPr>{"".join(r_xmls)}</a:p>'
        )
    return "".join(p_xmls)


def _serialize_table_xml(tbl: TableItem, sp_id: int, get_hlink_rid) -> str:
    n_cols = len(tbl.col_widths_in)
    if n_cols == 0:
        if tbl.rows:
            n_cols = max(sum(c.colspan for c in row) for row in tbl.rows)
        if n_cols <= 0:
            return ""
        col_widths = [tbl.w_in / n_cols] * n_cols
    else:
        total_cw = sum(tbl.col_widths_in) or 1.0
        col_widths = [(cw / total_cw) * tbl.w_in for cw in tbl.col_widths_in]

    n_rows = len(tbl.rows)
    if n_rows == 0:
        return ""
    if len(tbl.row_heights_in) == n_rows and sum(tbl.row_heights_in) > 0:
        total_rh = sum(tbl.row_heights_in)
        row_heights = [(rh / total_rh) * tbl.h_in for rh in tbl.row_heights_in]
    else:
        row_heights = [tbl.h_in / n_rows] * n_rows

    grid_cols = "".join(f'<a:gridCol w="{max(9144, _emu(cw))}"/>' for cw in col_widths)
    rtl_attr = ' rtl="1"' if tbl.rtl else ""

    # Track rowspan occupancy so OOXML vMerge/hMerge cells remain valid for PowerPoint
    occ: set[tuple[int, int]] = set()
    rows_xml: list[str] = []

    for r_idx, row in enumerate(tbl.rows):
        h_emu = max(9144, _emu(row_heights[r_idx]))
        cells_xml: list[str] = []
        c_cursor = 0
        cell_iter = iter(row)

        def _make_tc_pr(fill_color, fill_alpha, border_color, border_w_pt, valign, pad_in):
            ml, mr, mt, mb = (_emu(v) for v in pad_in)
            if border_color and border_w_pt > 0:
                lw = max(6350, int(round(border_w_pt * EMU_PER_PT)))
                b_fill = _solid_fill_xml(border_color)
                borders = (
                    f'<a:lnL w="{lw}">{b_fill}</a:lnL><a:lnR w="{lw}">{b_fill}</a:lnR>'
                    f'<a:lnT w="{lw}">{b_fill}</a:lnT><a:lnB w="{lw}">{b_fill}</a:lnB>'
                )
            else:
                borders = '<a:lnL><a:noFill/></a:lnL><a:lnR><a:noFill/></a:lnR><a:lnT><a:noFill/></a:lnT><a:lnB><a:noFill/></a:lnB>'
            fill = _solid_fill_xml(fill_color, fill_alpha) if fill_color and fill_alpha > 0 else "<a:noFill/>"
            return f'<a:tcPr marL="{ml}" marR="{mr}" marT="{mt}" marB="{mb}" anchor="{valign}">{borders}{fill}</a:tcPr>'

        empty_tx = '<a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></a:txBody>'

        while c_cursor < n_cols:
            if (r_idx, c_cursor) in occ:
                cells_xml.append(f'<a:tc vMerge="1">{empty_tx}<a:tcPr/></a:tc>')
                c_cursor += 1
                continue
            cell = next(cell_iter, None)
            if cell is None:
                cells_xml.append(f'<a:tc>{empty_tx}<a:tcPr/></a:tc>')
                c_cursor += 1
                continue

            cs = max(1, min(cell.colspan, n_cols - c_cursor))
            rs = max(1, min(cell.rowspan, n_rows - r_idx))
            attrs = ""
            if cs > 1:
                attrs += f' gridSpan="{cs}"'
            if rs > 1:
                attrs += f' rowSpan="{rs}"'
            for rr in range(r_idx, r_idx + rs):
                for cc in range(c_cursor, c_cursor + cs):
                    if (rr, cc) != (r_idx, c_cursor) and rr > r_idx:
                        occ.add((rr, cc))

            p_xml = _serialize_paragraphs_xml(cell.paragraphs, get_hlink_rid) if cell.paragraphs else '<a:p><a:endParaRPr lang="en-US"/></a:p>'
            tx_body = f'<a:txBody><a:bodyPr/><a:lstStyle/>{p_xml}</a:txBody>'
            tc_pr = _make_tc_pr(cell.fill_color, cell.fill_alpha, cell.border_color, cell.border_width_pt, cell.valign, cell.padding_in)
            cells_xml.append(f'<a:tc{attrs}>{tx_body}{tc_pr}</a:tc>')

            for _ in range(1, cs):
                cells_xml.append(f'<a:tc hMerge="1">{empty_tx}<a:tcPr/></a:tc>')
            c_cursor += cs

        rows_xml.append(f'<a:tr h="{h_emu}">{"".join(cells_xml)}</a:tr>')

    return (
        f'<p:graphicFrame>'
        f'<p:nvGraphicFramePr><p:cNvPr id="{sp_id}" name="{escape(tbl.name)}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{_emu(tbl.x_in)}" y="{_emu(tbl.y_in)}"/><a:ext cx="{max(9144, _emu(tbl.w_in))}" cy="{max(9144, _emu(tbl.h_in))}"/></p:xfrm>'
        f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr firstRow="1" bandRow="1"{rtl_attr}/><a:tblGrid>{grid_cols}</a:tblGrid>{"".join(rows_xml)}</a:tbl>'
        f'</a:graphicData></a:graphic>'
        f'</p:graphicFrame>'
    )


def _assemble_slide_parts(
    slides: list[SlideSpec],
    media_prefix: str = "image",
) -> tuple[list[tuple[str, str]], list[tuple[int, str, str]], list[tuple[str, bytes]], set[str]]:
    """Serialize slides, notes, and media parts into XML/bytes tuples."""
    media_exts: set[str] = set()
    media_files: list[tuple[str, bytes]] = []
    slide_xmls: list[tuple[str, str]] = []
    notes_xmls: list[tuple[int, str, str]] = []

    media_counter = 1
    notes_counter = 1

    for s_idx, spec in enumerate(slides, start=1):
        rels: list[tuple[str, str, str, str | None]] = [
            ("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout", "../slideLayouts/slideLayout1.xml", None)
        ]
        next_rid = 2
        hlink_cache: dict[str, str] = {}

        def add_rel(rtype: str, target: str, target_mode: str | None = None) -> str:
            nonlocal next_rid
            rid = f"rId{next_rid}"
            next_rid += 1
            rels.append((rid, rtype, target, target_mode))
            return rid

        def get_hlink_rid(url: str) -> str:
            if url not in hlink_cache:
                hlink_cache[url] = add_rel(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                    url,
                    "External",
                )
            return hlink_cache[url]

        sp_tree_parts: list[str] = [
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>',
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>',
        ]
        sp_id = 2

        items: list[Any]
        if spec.ordered_items is not None:
            items = spec.ordered_items
        else:
            items = list(spec.images) + list(spec.svgs) + list(spec.tables) + list(spec.shapes)

        for item in items:
            if isinstance(item, ImageItem):
                if not item.data:
                    continue
                ext = "png" if item.ext.lower() == "png" else "jpeg"
                media_exts.add(ext)
                fname = f"{media_prefix}{media_counter}.{ext}"
                media_counter += 1
                media_files.append((f"ppt/media/{fname}", item.data))
                img_rid = add_rel(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                    f"../media/{fname}",
                )
                geom_xml = (
                    f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {item.corner_adj}"/></a:avLst></a:prstGeom>'
                    if item.corner_adj is not None
                    else '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
                )
                hlink_nv = f'<a:hlinkClick r:id="{get_hlink_rid(item.hyperlink)}"/>' if item.hyperlink else ""
                sp_tree_parts.append(
                    f'<p:pic>'
                    f'<p:nvPicPr><p:cNvPr id="{sp_id}" name="{escape(item.name)}">{hlink_nv}</p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
                    f'<p:blipFill><a:blip r:embed="{img_rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                    f'<p:spPr><a:xfrm><a:off x="{_emu(item.x_in)}" y="{_emu(item.y_in)}"/><a:ext cx="{max(1, _emu(item.w_in))}" cy="{max(1, _emu(item.h_in))}"/></a:xfrm>{geom_xml}</p:spPr>'
                    f'</p:pic>'
                )
                sp_id += 1

            elif isinstance(item, SvgItem):
                if not item.svg_bytes:
                    continue
                media_exts.add("svg")
                svg_name = f"{media_prefix}{media_counter}.svg"
                media_counter += 1
                media_files.append((f"ppt/media/{svg_name}", item.svg_bytes))
                svg_rid = add_rel(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                    f"../media/{svg_name}",
                )
                if item.png_bytes:
                    media_exts.add("png")
                    png_name = f"{media_prefix}{media_counter}.png"
                    media_counter += 1
                    media_files.append((f"ppt/media/{png_name}", item.png_bytes))
                    png_rid = add_rel(
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                        f"../media/{png_name}",
                    )
                    blip_xml = (
                        f'<a:blip r:embed="{png_rid}">'
                        f'<a:extLst><a:ext uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}">'
                        f'<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="{svg_rid}"/>'
                        f'</a:ext></a:extLst>'
                        f'</a:blip>'
                    )
                else:
                    blip_xml = f'<a:blip r:embed="{svg_rid}"/>'
                sp_tree_parts.append(
                    f'<p:pic>'
                    f'<p:nvPicPr><p:cNvPr id="{sp_id}" name="{escape(item.name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
                    f'<p:blipFill>{blip_xml}<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                    f'<p:spPr><a:xfrm><a:off x="{_emu(item.x_in)}" y="{_emu(item.y_in)}"/><a:ext cx="{max(1, _emu(item.w_in))}" cy="{max(1, _emu(item.h_in))}"/></a:xfrm>'
                    f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
                    f'</p:pic>'
                )
                sp_id += 1

            elif isinstance(item, TableItem):
                t_xml = _serialize_table_xml(item, sp_id, get_hlink_rid)
                if t_xml:
                    sp_tree_parts.append(t_xml)
                    sp_id += 1

            elif isinstance(item, ShapeItem):
                if item.geom == "roundRect":
                    adj_xml = f'<a:gd name="adj" fmla="val {item.corner_adj}"/>' if item.corner_adj is not None else ""
                    geom_xml = f'<a:prstGeom prst="roundRect"><a:avLst>{adj_xml}</a:avLst></a:prstGeom>'
                elif item.geom == "ellipse":
                    geom_xml = '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
                else:
                    geom_xml = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'

                eff_alpha = int(round(max(0.0, min(1.0, item.opacity)) * item.fill_alpha))
                if item.grad_stops:
                    fill_xml = _grad_fill_xml(item.grad_stops, item.grad_angle_deg)
                elif item.fill_color and eff_alpha > 0:
                    fill_xml = _solid_fill_xml(item.fill_color, eff_alpha)
                else:
                    fill_xml = "<a:noFill/>"

                if item.line_color and item.line_width_pt > 0:
                    lw = int(round(item.line_width_pt * EMU_PER_PT))
                    ln_xml = f'<a:ln w="{lw}">{_solid_fill_xml(item.line_color, item.line_alpha)}</a:ln>'
                else:
                    ln_xml = '<a:ln><a:noFill/></a:ln>'

                hlink_nv = f'<a:hlinkClick r:id="{get_hlink_rid(item.hyperlink)}"/>' if item.hyperlink else ""
                rot_attr = f' rot="{int(round(item.rotation_deg * 60000))}"' if abs(item.rotation_deg) > 0.2 else ""

                if item.paragraphs:
                    ml, mr, mt, mb = (_emu(v) for v in item.margin_in)
                    p_xml = _serialize_paragraphs_xml(item.paragraphs, get_hlink_rid)
                    tx_body = (
                        f'<p:txBody><a:bodyPr wrap="square" rtlCol="0" lIns="{ml}" rIns="{mr}" tIns="{mt}" bIns="{mb}" anchor="{item.valign}">'
                        f'<a:noAutofit/></a:bodyPr><a:lstStyle/>{p_xml}</p:txBody>'
                    )
                else:
                    tx_body = '<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>'

                sp_tree_parts.append(
                    f'<p:sp>'
                    f'<p:nvSpPr><p:cNvPr id="{sp_id}" name="{escape(item.name)}">{hlink_nv}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                    f'<p:spPr><a:xfrm{rot_attr}><a:off x="{_emu(item.x_in)}" y="{_emu(item.y_in)}"/><a:ext cx="{max(1, _emu(item.w_in))}" cy="{max(1, _emu(item.h_in))}"/></a:xfrm>'
                    f'{geom_xml}{fill_xml}{ln_xml}</p:spPr>{tx_body}'
                    f'</p:sp>'
                )
                sp_id += 1

        bg_xml = ""
        if spec.bg_grad_stops:
            bg_xml = f"<p:bg><p:bgPr>{_grad_fill_xml(spec.bg_grad_stops, spec.bg_grad_angle_deg)}<a:effectLst/></p:bgPr></p:bg>"
        elif spec.bg_color:
            bg_xml = f"<p:bg><p:bgPr>{_solid_fill_xml(spec.bg_color)}<a:effectLst/></p:bgPr></p:bg>"

        if spec.notes.strip():
            n_num = notes_counter
            notes_counter += 1
            add_rel(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
                f"../notesSlides/notesSlide{n_num}.xml",
            )
            note_paras = "".join(
                f'<a:p><a:pPr algn="{"r" if _ARABIC_RE.search(line) else "l"}" rtl="{"1" if _ARABIC_RE.search(line) else "0"}"/><a:r><a:rPr lang="{"fa-IR" if _ARABIC_RE.search(line) else "en-US"}" sz="1200"/><a:t>{escape(line)}</a:t></a:r></a:p>'
                for line in spec.notes.strip().splitlines()
                if line.strip()
            )
            notes_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:cSld><p:spTree>'
                '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>'
                f'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="3" sz="quarter"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{note_paras}</p:txBody></p:sp>'
                '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
            )
            notes_rels = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/>'
                f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide{s_idx}.xml"/>'
                '</Relationships>'
            )
            notes_xmls.append((n_num, notes_xml, notes_rels))

        sld_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<p:cSld>{bg_xml}<p:spTree>{"".join(sp_tree_parts)}</p:spTree></p:cSld>'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
            '</p:sld>'
        )
        rel_items = "".join(
            f'<Relationship Id="{rid}" Type="{rtype}" Target="{escape(tgt)}"'
            + (f' TargetMode="{tmode}"' if tmode else "")
            + "/>"
            for rid, rtype, tgt, tmode in rels
        )
        sld_rels = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rel_items}</Relationships>'
        slide_xmls.append((sld_xml, sld_rels))

    return slide_xmls, notes_xmls, media_files, media_exts


def build_pptx_bytes(
    slides: list[SlideSpec],
    slide_w_in: float = 13.333333,
    slide_h_in: float = 7.5,
    title: str = "Presentation",
) -> bytes:
    """Assemble a complete, valid .pptx archive in memory."""
    w_emu = _emu(slide_w_in)
    h_emu = _emu(slide_h_in)
    slide_xmls, notes_xmls, media_files, media_exts = _assemble_slide_parts(slides)
    has_notes = len(notes_xmls) > 0

    buf = io.BytesIO()
    now_iso = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    pres_rels = [
        ("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster", "slideMasters/slideMaster1.xml"),
        ("rId2", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps", "presProps.xml"),
        ("rId3", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps", "viewProps.xml"),
        ("rId4", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme", "theme/theme1.xml"),
        ("rId5", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles", "tableStyles.xml"),
    ]
    pr_next = 6
    if has_notes:
        pres_rels.append(
            (f"rId{pr_next}", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster", "notesMasters/notesMaster1.xml")
        )
        pr_next += 1

    sld_id_entries: list[str] = []
    for i in range(1, len(slides) + 1):
        rid = f"rId{pr_next}"
        pr_next += 1
        pres_rels.append((rid, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide", f"slides/slide{i}.xml"))
        sld_id_entries.append(f'<p:sldId id="{255 + i}" r:id="{rid}"/>')

    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1" autoCompressPictures="0">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f'<p:sldIdLst>{"".join(sld_id_entries)}</p:sldIdLst>'
        f'<p:sldSz cx="{w_emu}" cy="{h_emu}"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        '<p:defaultTextStyle><a:defPPr><a:defRPr lang="fa-IR"/></a:defPPr></p:defaultTextStyle>'
        '</p:presentation>'
    )
    pres_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(f'<Relationship Id="{rid}" Type="{rt}" Target="{tg}"/>' for rid, rt, tg in pres_rels)
        + "</Relationships>"
    )

    ct_defaults = [
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
    ]
    if "jpeg" in media_exts:
        ct_defaults.append('<Default Extension="jpeg" ContentType="image/jpeg"/>')
    if "png" in media_exts:
        ct_defaults.append('<Default Extension="png" ContentType="image/png"/>')
    if "svg" in media_exts:
        ct_defaults.append('<Default Extension="svg" ContentType="image/svg+xml"/>')

    ct_overrides = [
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-officedocument.core-properties+xml"/>',
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
        '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>',
        '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>',
        '<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
    ]
    if has_notes:
        ct_overrides.append(
            '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>'
        )
    for i in range(1, len(slides) + 1):
        ct_overrides.append(
            f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        )
    for n_num, _, _ in notes_xmls:
        ct_overrides.append(
            f'<Override PartName="/ppt/notesSlides/notesSlide{n_num}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>'
        )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">{"".join(ct_defaults)}{"".join(ct_overrides)}</Types>'
    )

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        '</Relationships>'
    )
    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f'<dc:title>{escape(title)}</dc:title>'
        '<dc:creator>Html2Pdf &amp; PPTX Portable</dc:creator>'
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:modified>'
        '</cp:coreProperties>'
    )
    app_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        '<Application>Html2Pdf &amp; PPTX Portable</Application>'
        f'<Slides>{len(slides)}</Slides>'
        '</Properties>'
    )
    pres_props = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'
    view_props = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'
    table_styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>'

    sm_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
        '</Relationships>'
    )
    sl_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
        '</Relationships>'
    )
    nm_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
        '</Relationships>'
    )

    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("docProps/core.xml", core_xml)
        zf.writestr("docProps/app.xml", app_xml)
        zf.writestr("ppt/presentation.xml", pres_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels_xml)
        zf.writestr("ppt/presProps.xml", pres_props)
        zf.writestr("ppt/viewProps.xml", view_props)
        zf.writestr("ppt/tableStyles.xml", table_styles)
        zf.writestr("ppt/theme/theme1.xml", _THEME1_XML)
        zf.writestr("ppt/slideMasters/slideMaster1.xml", _SLIDE_MASTER_XML)
        zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", sm_rels)
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", _SLIDE_LAYOUT_XML)
        zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", sl_rels)
        if has_notes:
            zf.writestr("ppt/notesMasters/notesMaster1.xml", _NOTES_MASTER_XML)
            zf.writestr("ppt/notesMasters/_rels/notesMaster1.xml.rels", nm_rels)
        for i, (s_xml, s_rels) in enumerate(slide_xmls, start=1):
            zf.writestr(f"ppt/slides/slide{i}.xml", s_xml)
            zf.writestr(f"ppt/slides/_rels/slide{i}.xml.rels", s_rels)
        for n_num, n_xml, n_rels in notes_xmls:
            zf.writestr(f"ppt/notesSlides/notesSlide{n_num}.xml", n_xml)
            zf.writestr(f"ppt/notesSlides/_rels/notesSlide{n_num}.xml.rels", n_rels)
        for m_path, m_bytes in media_files:
            zf.writestr(m_path, m_bytes)

    return buf.getvalue()


def _convert_ir_paragraphs(ir_paras: list[RenderTextParagraph]) -> list[TextParagraph]:
    out: list[TextParagraph] = []
    for p in ir_paras:
        runs = [
            TextRun(
                text=r.text,
                font_name=r.font_name,
                font_size_pt=r.font_size_pt,
                bold=r.bold,
                italic=r.italic,
                underline=r.underline,
                color=r.color,
                hyperlink=r.hyperlink,
                direction=r.direction,
                lang=r.lang,
            )
            for r in p.runs
        ]
        out.append(
            TextParagraph(
                runs=runs,
                align=p.align,
                rtl=p.rtl,
                space_after_pt=p.space_after_pt,
                line_spacing_pct=p.line_spacing_pct,
                bullet_char=p.bullet_char,
            )
        )
    return out


def render_document_to_slide_specs(doc: RenderDocument) -> list[SlideSpec]:
    """Convert a generic RenderDocument IR tree into OOXML-ready SlideSpec objects."""
    specs: list[SlideSpec] = []
    for rs in doc.slides:
        sx = doc.slide_w_in / max(1.0, rs.width_px)
        sy = doc.slide_h_in / max(1.0, rs.height_px)
        ordered: list[Any] = []
        spec = SlideSpec(
            bg_color=rs.bg_color,
            bg_grad_stops=rs.bg_grad_stops,
            bg_grad_angle_deg=rs.bg_grad_angle_deg,
            notes=rs.notes,
        )

        for node in rs.nodes:
            x_in, y_in, w_in, h_in = node.bbox.to_inches(sx, sy)
            if isinstance(node, RenderFallbackImage):
                if node.data:
                    item = ImageItem(
                        x_in=x_in, y_in=y_in, w_in=w_in, h_in=h_in,
                        data=node.data, ext=node.ext, corner_adj=node.corner_adj,
                        name=node.name,
                    )
                    spec.images.append(item)
                    ordered.append(item)
            elif isinstance(node, RenderChart):
                if node.fallback_png:
                    item = ImageItem(
                        x_in=x_in, y_in=y_in, w_in=w_in, h_in=h_in,
                        data=node.fallback_png, ext="png", name=node.name,
                    )
                    spec.images.append(item)
                    ordered.append(item)
            elif isinstance(node, RenderImage):
                if node.data:
                    item = ImageItem(
                        x_in=x_in, y_in=y_in, w_in=w_in, h_in=h_in,
                        data=node.data, ext=node.ext, corner_adj=node.corner_adj,
                        hyperlink=node.hyperlink, name=node.name,
                    )
                    spec.images.append(item)
                    ordered.append(item)
            elif isinstance(node, RenderSVG):
                if node.svg_xml:
                    item = SvgItem(
                        x_in=x_in, y_in=y_in, w_in=w_in, h_in=h_in,
                        svg_bytes=node.svg_xml.encode("utf-8"),
                        png_bytes=node.png_fallback or b"",
                        name=node.name,
                    )
                    spec.svgs.append(item)
                    ordered.append(item)
            elif isinstance(node, RenderTable):
                rows = [
                    [
                        TableCellItem(
                            paragraphs=_convert_ir_paragraphs(c.paragraphs),
                            colspan=c.colspan,
                            rowspan=c.rowspan,
                            is_header=c.is_header,
                            fill_color=c.fill_color,
                            fill_alpha=c.fill_alpha,
                            border_color=c.border_color,
                            border_width_pt=c.border_width_pt,
                            valign=c.valign,
                            padding_in=c.padding_in,
                        )
                        for c in row
                    ]
                    for row in node.rows
                ]
                item = TableItem(
                    x_in=x_in, y_in=y_in, w_in=w_in, h_in=h_in,
                    rows=rows,
                    col_widths_in=[cw * sx for cw in node.col_widths_px],
                    row_heights_in=[rh * sy for rh in node.row_heights_px],
                    rtl=node.rtl,
                    name=node.name,
                )
                spec.tables.append(item)
                ordered.append(item)
            elif isinstance(node, RenderShape):
                item = ShapeItem(
                    x_in=x_in, y_in=y_in, w_in=w_in, h_in=h_in,
                    geom=node.geom,
                    corner_adj=node.corner_adj,
                    fill_color=node.fill_color,
                    fill_alpha=node.fill_alpha,
                    grad_stops=node.grad_stops,
                    grad_angle_deg=node.grad_angle_deg,
                    line_color=node.line_color,
                    line_width_pt=node.line_width_pt,
                    line_alpha=node.line_alpha,
                    hyperlink=node.hyperlink,
                    rotation_deg=node.rotation_deg,
                    opacity=node.opacity,
                    name=node.name,
                )
                spec.shapes.append(item)
                ordered.append(item)
            elif isinstance(node, RenderText):
                # Slight horizontal pad prevents subtle PowerPoint line-wrap drift
                pad_x = 0.06
                item = ShapeItem(
                    x_in=max(0.0, x_in - pad_x / 2),
                    y_in=y_in,
                    w_in=w_in + pad_x,
                    h_in=h_in + 0.04,
                    geom="rect",
                    paragraphs=_convert_ir_paragraphs(node.paragraphs),
                    margin_in=node.margin_in,
                    valign=node.valign,
                    rotation_deg=node.rotation_deg,
                    opacity=node.opacity,
                    name=node.name,
                )
                spec.shapes.append(item)
                ordered.append(item)

        spec.ordered_items = ordered
        specs.append(spec)
    return specs


def build_pptx_from_slides_or_template(
    slides: list[SlideSpec],
    slide_w_in: float = 13.333333,
    slide_h_in: float = 7.5,
    title: str = "Presentation",
    template_path: pathlib.Path | None = None,
) -> tuple[bytes, list[str]]:
    """Build .pptx bytes either standalone or injected into a corporate template."""
    warnings: list[str] = []
    if template_path is not None:
        from template_loader import TemplateValidationError, inject_slides_into_template

        try:
            slide_xmls, notes_xmls, media_files, media_exts = _assemble_slide_parts(slides, media_prefix="h2p_media_")
            out_bytes, tpl_warnings = inject_slides_into_template(
                pathlib.Path(template_path),
                slide_xmls=slide_xmls,
                notes_xmls=notes_xmls,
                media_files=media_files,
                media_exts=media_exts,
                title=title,
            )
            return out_bytes, tpl_warnings
        except TemplateValidationError as exc:
            warnings.append(f"Template fallback to clean master: {exc}")
        except Exception as exc:
            warnings.append(f"Template injection error; fell back to clean master: {exc}")

    return build_pptx_bytes(slides, slide_w_in=slide_w_in, slide_h_in=slide_h_in, title=title), warnings


def build_pptx_from_render_document(
    doc: RenderDocument,
    template_path: pathlib.Path | None = None,
) -> tuple[bytes, list[str]]:
    """Serialize a RenderDocument IR directly into .pptx bytes (with optional corporate template)."""
    specs = render_document_to_slide_specs(doc)
    return build_pptx_from_slides_or_template(
        specs,
        slide_w_in=doc.slide_w_in,
        slide_h_in=doc.slide_h_in,
        title=doc.title,
        template_path=template_path,
    )
