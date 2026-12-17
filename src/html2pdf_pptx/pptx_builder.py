"""Pure-Python OOXML PowerPoint (.pptx) builder with zero third-party dependencies."""

from __future__ import annotations

import datetime
import io
import re
import zipfile
from dataclasses import dataclass, field
from xml.sax.saxutils import escape

_ARABIC_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]")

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


@dataclass
class TextRun:
    text: str
    font_name: str = "Vazirmatn"
    font_size_pt: float = 14.0
    bold: bool = False
    italic: bool = False
    color: str = "1D2D35"
    hyperlink: str | None = None


@dataclass
class TextParagraph:
    runs: list[TextRun] = field(default_factory=list)
    align: str = "r"  # l | ctr | r | just
    rtl: bool = True
    space_after_pt: float = 0.0
    line_spacing_pct: int | None = None  # e.g. 135000 = 135%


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
    name: str = "Picture"


@dataclass
class SlideSpec:
    bg_color: str | None = None
    bg_grad_stops: list[tuple[int, str]] | None = None
    bg_grad_angle_deg: float = 115.0
    shapes: list[ShapeItem] = field(default_factory=list)
    images: list[ImageItem] = field(default_factory=list)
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
    # CSS linear-gradient(deg): 0deg=bottom->top, 90deg=left->right, 180deg=top->bottom
    # OOXML lin ang: 0=left->right, 5400000=top->bottom (units = 60000ths of a degree clockwise from +X)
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


def build_pptx_bytes(
    slides: list[SlideSpec],
    slide_w_in: float = 13.333333,
    slide_h_in: float = 7.5,
    title: str = "Presentation",
) -> bytes:
    """Assemble a complete, valid .pptx archive in memory."""
    w_emu = _emu(slide_w_in)
    h_emu = _emu(slide_h_in)
    has_notes = any(bool(s.notes.strip()) for s in slides)

    buf = io.BytesIO()
    now_iso = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    media_exts: set[str] = set()
    media_files: list[tuple[str, bytes]] = []
    slide_xmls: list[tuple[str, str]] = []  # (slide_xml, slide_rels_xml)
    notes_xmls: list[tuple[int, str, str]] = []  # (slide_num, notes_xml, notes_rels_xml)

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

        # Images first (lower z-order if background, or ordered cleanly)
        for img in spec.images:
            ext = "png" if img.ext.lower() == "png" else "jpeg"
            media_exts.add(ext)
            fname = f"image{media_counter}.{ext}"
            media_counter += 1
            media_files.append((f"ppt/media/{fname}", img.data))
            img_rid = add_rel(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                f"../media/{fname}",
            )
            if img.corner_adj is not None:
                geom_xml = f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {img.corner_adj}"/></a:avLst></a:prstGeom>'
            else:
                geom_xml = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'

            pic_xml = (
                f'<p:pic>'
                f'<p:nvPicPr><p:cNvPr id="{sp_id}" name="{escape(img.name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
                f'<p:blipFill><a:blip r:embed="{img_rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                f'<p:spPr><a:xfrm><a:off x="{_emu(img.x_in)}" y="{_emu(img.y_in)}"/><a:ext cx="{max(1, _emu(img.w_in))}" cy="{max(1, _emu(img.h_in))}"/></a:xfrm>{geom_xml}</p:spPr>'
                f'</p:pic>'
            )
            sp_tree_parts.append(pic_xml)
            sp_id += 1

        # Shapes / textboxes
        for shp in spec.shapes:
            if shp.geom == "roundRect":
                adj_xml = f'<a:gd name="adj" fmla="val {shp.corner_adj}"/>' if shp.corner_adj is not None else ""
                geom_xml = f'<a:prstGeom prst="roundRect"><a:avLst>{adj_xml}</a:avLst></a:prstGeom>'
            elif shp.geom == "ellipse":
                geom_xml = '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
            else:
                geom_xml = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'

            if shp.grad_stops:
                fill_xml = _grad_fill_xml(shp.grad_stops, shp.grad_angle_deg)
            elif shp.fill_color:
                fill_xml = _solid_fill_xml(shp.fill_color, shp.fill_alpha)
            else:
                fill_xml = "<a:noFill/>"

            if shp.line_color and shp.line_width_pt > 0:
                lw = int(round(shp.line_width_pt * EMU_PER_PT))
                ln_fill = _solid_fill_xml(shp.line_color, shp.line_alpha)
                ln_xml = f'<a:ln w="{lw}">{ln_fill}</a:ln>'
            else:
                ln_xml = '<a:ln><a:noFill/></a:ln>'

            hlink_nv = ""
            if shp.hyperlink:
                hrid = get_hlink_rid(shp.hyperlink)
                hlink_nv = f'<a:hlinkClick r:id="{hrid}"/>'

            if shp.paragraphs:
                ml, mr, mt, mb = (_emu(v) for v in shp.margin_in)
                p_xmls: list[str] = []
                for p in shp.paragraphs:
                    has_rtl_chars = any(_ARABIC_RE.search(r.text) for r in p.runs)
                    is_rtl_para = bool(p.rtl and has_rtl_chars)
                    rtl_attr = ' rtl="1"' if is_rtl_para else ' rtl="0"'
                    spc_xml = f'<a:spcAft><a:spcPts val="{int(round(p.space_after_pt * 100))}"/></a:spcAft>' if p.space_after_pt > 0 else ""
                    ln_spc = f'<a:lnSpc><a:spcPct val="{p.line_spacing_pct}"/></a:lnSpc>' if p.line_spacing_pct else ""
                    r_xmls: list[str] = []
                    for r in p.runs:
                        sz = max(400, int(round(r.font_size_pt * 100)))
                        b_attr = ' b="1"' if r.bold else ""
                        i_attr = ' i="1"' if r.italic else ""
                        r_hlink = f'<a:hlinkClick r:id="{get_hlink_rid(r.hyperlink)}"/>' if r.hyperlink else ""
                        fn = escape(r.font_name)
                        run_lang = "fa-IR" if _ARABIC_RE.search(r.text) else "en-US"
                        r_xmls.append(
                            f'<a:r><a:rPr lang="{run_lang}" sz="{sz}"{b_attr}{i_attr} dirty="0">'
                            f'<a:solidFill><a:srgbClr val="{_hex6(r.color)}"/></a:solidFill>'
                            f'<a:latin typeface="{fn}"/><a:cs typeface="{fn}"/>'
                            f'{r_hlink}</a:rPr><a:t>{escape(r.text)}</a:t></a:r>'
                        )
                    if not r_xmls:
                        r_xmls.append('<a:endParaRPr lang="fa-IR"/>')
                    p_xmls.append(
                        f'<a:p><a:pPr algn="{p.align}"{rtl_attr}>{ln_spc}{spc_xml}</a:pPr>{"".join(r_xmls)}</a:p>'
                    )
                tx_body = (
                    f'<p:txBody><a:bodyPr wrap="square" rtlCol="0" lIns="{ml}" rIns="{mr}" tIns="{mt}" bIns="{mb}" anchor="{shp.valign}">'
                    f'<a:noAutofit/></a:bodyPr><a:lstStyle/>{"".join(p_xmls)}</p:txBody>'
                )
            else:
                tx_body = '<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="fa-IR"/></a:p></p:txBody>'

            sp_xml = (
                f'<p:sp>'
                f'<p:nvSpPr><p:cNvPr id="{sp_id}" name="{escape(shp.name)}">{hlink_nv}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                f'<p:spPr><a:xfrm><a:off x="{_emu(shp.x_in)}" y="{_emu(shp.y_in)}"/><a:ext cx="{max(1, _emu(shp.w_in))}" cy="{max(1, _emu(shp.h_in))}"/></a:xfrm>'
                f'{geom_xml}{fill_xml}{ln_xml}</p:spPr>{tx_body}'
                f'</p:sp>'
            )
            sp_tree_parts.append(sp_xml)
            sp_id += 1

        # Background XML
        bg_xml = ""
        if spec.bg_grad_stops:
            bg_xml = f"<p:bg><p:bgPr>{_grad_fill_xml(spec.bg_grad_stops, spec.bg_grad_angle_deg)}<a:effectLst/></p:bgPr></p:bg>"
        elif spec.bg_color:
            bg_xml = f"<p:bg><p:bgPr>{_solid_fill_xml(spec.bg_color)}<a:effectLst/></p:bgPr></p:bg>"

        # Notes slide if present
        if spec.notes.strip():
            n_num = notes_counter
            notes_counter += 1
            add_rel(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
                f"../notesSlides/notesSlide{n_num}.xml",
            )
            note_paras = "".join(
                f'<a:p><a:pPr algn="r" rtl="1"/><a:r><a:rPr lang="fa-IR" sz="1200"/><a:t>{escape(line)}</a:t></a:r></a:p>'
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

    # Build presentation.xml & rels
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

    # [Content_Types].xml
    ct_defaults = [
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
    ]
    if "jpeg" in media_exts:
        ct_defaults.append('<Default Extension="jpeg" ContentType="image/jpeg"/>')
    if "png" in media_exts:
        ct_defaults.append('<Default Extension="png" ContentType="image/png"/>')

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
