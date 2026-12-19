"""Pure-Python corporate .pptx template / Slide Master inspection & slide injection."""

from __future__ import annotations

import io
import pathlib
import posixpath
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field

_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

_SLIDE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
_LAYOUT_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
_NOTES_MASTER_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"
_SLIDE_CT = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
_NOTES_SLIDE_CT = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"
_NOTES_MASTER_CT = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"

EMU_PER_INCH = 914400.0

ET.register_namespace("", _NS_REL)
ET.register_namespace("p", _NS_P)
ET.register_namespace("r", _NS_R)


class TemplateValidationError(RuntimeError):
    """Raised when a corporate .pptx template cannot be safely parsed or injected."""


@dataclass
class TemplateInfo:
    """Metadata extracted from a corporate .pptx template."""

    slide_w_in: float
    slide_h_in: float
    layout_part_path: str  # e.g. ppt/slideLayouts/slideLayout1.xml
    notes_master_part: str | None = None
    warnings: list[str] = field(default_factory=list)


def _pick_best_layout(zf: zipfile.ZipFile) -> tuple[str, list[str]]:
    warnings: list[str] = []
    layouts = sorted(
        n for n in zf.namelist()
        if n.startswith("ppt/slideLayouts/slideLayout") and n.endswith(".xml")
    )
    if not layouts:
        raise TemplateValidationError("Template contains no ppt/slideLayouts/slideLayout*.xml files.")

    best_path = layouts[0]
    best_score = 10**9
    for lp in layouts:
        try:
            root = ET.fromstring(zf.read(lp))
        except ET.ParseError as exc:
            warnings.append(f"Skipping malformed layout {lp}: {exc}")
            continue
        ltype = (root.attrib.get("type") or "").lower()
        ph_count = len(root.findall(f".//{{{_NS_P}}}ph"))
        if ltype == "blank":
            score = ph_count
        elif ltype in ("titleonly", "obj", "cust"):
            score = 50 + ph_count
        else:
            score = 100 + ph_count
        if score < best_score:
            best_score = score
            best_path = lp
    return best_path, warnings


def inspect_pptx_template(template_path: pathlib.Path) -> TemplateInfo:
    """Inspect slide dimensions, blank/content layout, and notes master in a .pptx template."""
    p = pathlib.Path(template_path)
    if not p.is_file():
        raise TemplateValidationError(f"Template file not found: {p}")

    # Check OLE encrypted Office container magic bytes
    head = p.read_bytes()[:8]
    if head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise TemplateValidationError("Template appears to be password-protected/encrypted (OLE container).")

    try:
        with zipfile.ZipFile(p, "r") as zf:
            names = set(zf.namelist())
            if "ppt/presentation.xml" not in names or "ppt/_rels/presentation.xml.rels" not in names:
                raise TemplateValidationError("Missing ppt/presentation.xml or its relationships in template.")
            if "[Content_Types].xml" not in names:
                raise TemplateValidationError("Missing [Content_Types].xml in template.")

            pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
            sld_sz = pres_root.find(f"{{{_NS_P}}}sldSz")
            if sld_sz is None:
                raise TemplateValidationError("Template presentation.xml is missing <p:sldSz>.")
            cx = int(sld_sz.attrib.get("cx", "12192000"))
            cy = int(sld_sz.attrib.get("cy", "6858000"))
            if cx <= 0 or cy <= 0:
                raise TemplateValidationError("Template slide dimensions are invalid.")

            layout_path, warnings = _pick_best_layout(zf)
            notes_masters = sorted(
                n for n in names if n.startswith("ppt/notesMasters/notesMaster") and n.endswith(".xml")
            )
            notes_master_part = notes_masters[0] if notes_masters else None
            return TemplateInfo(
                slide_w_in=cx / EMU_PER_INCH,
                slide_h_in=cy / EMU_PER_INCH,
                layout_part_path=layout_path,
                notes_master_part=notes_master_part,
                warnings=warnings,
            )
    except zipfile.BadZipFile as exc:
        raise TemplateValidationError(f"Template is not a valid ZIP/.pptx archive: {exc}") from exc
    except ET.ParseError as exc:
        raise TemplateValidationError(f"Template contains malformed XML: {exc}") from exc


def _rewrite_slide_layout_rel(slide_rels_xml: str, target_layout_rel: str) -> str:
    root = ET.fromstring(slide_rels_xml)
    for rel in root.findall(f"{{{_NS_REL}}}Relationship"):
        if rel.attrib.get("Type") == _LAYOUT_REL_TYPE:
            rel.attrib["Target"] = target_layout_rel
    return ET.tostring(root, encoding="utf-8", xml_declaration=True).decode("utf-8")


def _rewrite_notes_master_rel(notes_rels_xml: str, target_nm_rel: str) -> str:
    root = ET.fromstring(notes_rels_xml)
    for rel in root.findall(f"{{{_NS_REL}}}Relationship"):
        if rel.attrib.get("Type") == _NOTES_MASTER_REL_TYPE:
            rel.attrib["Target"] = target_nm_rel
    return ET.tostring(root, encoding="utf-8", xml_declaration=True).decode("utf-8")


def inject_slides_into_template(
    template_path: pathlib.Path,
    slide_xmls: list[tuple[str, str]],
    notes_xmls: list[tuple[int, str, str]],
    media_files: list[tuple[str, bytes]],
    media_exts: set[str],
    title: str = "Presentation",
) -> tuple[bytes, list[str]]:
    """Inject generated slides cleanly onto a corporate .pptx template's master & layout."""
    from pptx_builder import _NOTES_MASTER_XML

    info = inspect_pptx_template(template_path)
    warnings = list(info.warnings)
    layout_rel_target = posixpath.relpath(info.layout_part_path, "ppt/slides")
    nm_path = info.notes_master_part or "ppt/notesMasters/notesMaster1.xml"
    nm_rel_target = posixpath.relpath(nm_path, "ppt/notesSlides")

    has_notes = len(notes_xmls) > 0
    out_buf = io.BytesIO()

    with zipfile.ZipFile(template_path, "r") as zin:
        # Collect non-sample-slide entries from template
        preserved: dict[str, bytes] = {}
        for item in zin.infolist():
            name = item.filename
            if name.startswith("ppt/slides/slide") and name.endswith(".xml"):
                continue
            if name.startswith("ppt/slides/_rels/slide") and name.endswith(".rels"):
                continue
            if name.startswith("ppt/notesSlides/notesSlide") and name.endswith(".xml"):
                continue
            if name.startswith("ppt/notesSlides/_rels/notesSlide") and name.endswith(".rels"):
                continue
            preserved[name] = zin.read(name)

    # Update presentation.xml.rels: drop old slide rels, add new slide rels (and notesMaster if needed)
    pres_rels_root = ET.fromstring(preserved["ppt/_rels/presentation.xml.rels"])
    existing_rids: set[int] = set()
    has_nm_rel = False
    for rel in list(pres_rels_root):
        rtype = rel.attrib.get("Type", "")
        if rtype == _SLIDE_REL_TYPE:
            pres_rels_root.remove(rel)
            continue
        if rtype == _NOTES_MASTER_REL_TYPE:
            has_nm_rel = True
        rid_str = rel.attrib.get("Id", "")
        if rid_str.startswith("rId") and rid_str[3:].isdigit():
            existing_rids.add(int(rid_str[3:]))

    next_rid = (max(existing_rids) + 1) if existing_rids else 1

    if has_notes and not has_nm_rel:
        nm_rid = f"rId{next_rid}"
        next_rid += 1
        ET.SubElement(
            pres_rels_root,
            f"{{{_NS_REL}}}Relationship",
            {"Id": nm_rid, "Type": _NOTES_MASTER_REL_TYPE, "Target": posixpath.relpath(nm_path, "ppt")},
        )

    new_slide_rids: list[str] = []
    for i in range(1, len(slide_xmls) + 1):
        rid = f"rId{next_rid}"
        next_rid += 1
        ET.SubElement(
            pres_rels_root,
            f"{{{_NS_REL}}}Relationship",
            {"Id": rid, "Type": _SLIDE_REL_TYPE, "Target": f"slides/slide{i}.xml"},
        )
        new_slide_rids.append(rid)

    preserved["ppt/_rels/presentation.xml.rels"] = ET.tostring(
        pres_rels_root, encoding="utf-8", xml_declaration=True
    )

    # Update presentation.xml <p:sldIdLst>
    pres_root = ET.fromstring(preserved["ppt/presentation.xml"])
    sld_id_lst = pres_root.find(f"{{{_NS_P}}}sldIdLst")
    if sld_id_lst is None:
        sld_id_lst = ET.SubElement(pres_root, f"{{{_NS_P}}}sldIdLst")
    else:
        for child in list(sld_id_lst):
            sld_id_lst.remove(child)

    for i, rid in enumerate(new_slide_rids, start=1):
        ET.SubElement(
            sld_id_lst,
            f"{{{_NS_P}}}sldId",
            {"id": str(255 + i), f"{{{_NS_R}}}id": rid},
        )
    preserved["ppt/presentation.xml"] = ET.tostring(pres_root, encoding="utf-8", xml_declaration=True)

    # Update [Content_Types].xml
    ct_root = ET.fromstring(preserved["[Content_Types].xml"])
    ext_to_ct = {"jpeg": "image/jpeg", "png": "image/png", "svg": "image/svg+xml"}
    existing_exts = {
        (el.attrib.get("Extension") or "").lower()
        for el in ct_root.findall(f"{{{_NS_CT}}}Default")
    }
    for ext in sorted(media_exts):
        if ext.lower() not in existing_exts and ext.lower() in ext_to_ct:
            ET.SubElement(
                ct_root,
                f"{{{_NS_CT}}}Default",
                {"Extension": ext.lower(), "ContentType": ext_to_ct[ext.lower()]},
            )

    for el in list(ct_root.findall(f"{{{_NS_CT}}}Override")):
        pn = el.attrib.get("PartName", "")
        if pn.startswith("/ppt/slides/slide") or pn.startswith("/ppt/notesSlides/notesSlide"):
            ct_root.remove(el)

    existing_overrides = {el.attrib.get("PartName", "") for el in ct_root.findall(f"{{{_NS_CT}}}Override")}
    if has_notes and f"/{nm_path}" not in existing_overrides:
        ET.SubElement(ct_root, f"{{{_NS_CT}}}Override", {"PartName": f"/{nm_path}", "ContentType": _NOTES_MASTER_CT})
    for i in range(1, len(slide_xmls) + 1):
        ET.SubElement(ct_root, f"{{{_NS_CT}}}Override", {"PartName": f"/ppt/slides/slide{i}.xml", "ContentType": _SLIDE_CT})
    for n_num, _, _ in notes_xmls:
        ET.SubElement(
            ct_root,
            f"{{{_NS_CT}}}Override",
            {"PartName": f"/ppt/notesSlides/notesSlide{n_num}.xml", "ContentType": _NOTES_SLIDE_CT},
        )
    preserved["[Content_Types].xml"] = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

    # Add generated notes master if template didn't have one
    if has_notes and nm_path not in preserved:
        preserved[nm_path] = _NOTES_MASTER_XML.encode("utf-8")
        nm_rels_path = posixpath.join(posixpath.dirname(nm_path), "_rels", posixpath.basename(nm_path) + ".rels")
        theme_parts = sorted(n for n in preserved if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
        theme_tgt = posixpath.relpath(theme_parts[0], posixpath.dirname(nm_path)) if theme_parts else "../theme/theme1.xml"
        preserved[nm_rels_path] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="{theme_tgt}"/>'
            '</Relationships>'
        ).encode("utf-8")

    # Add new slides, notes, and non-colliding media
    for i, (s_xml, s_rels) in enumerate(slide_xmls, start=1):
        fixed_rels = _rewrite_slide_layout_rel(s_rels, layout_rel_target)
        preserved[f"ppt/slides/slide{i}.xml"] = s_xml.encode("utf-8")
        preserved[f"ppt/slides/_rels/slide{i}.xml.rels"] = fixed_rels.encode("utf-8")

    for n_num, n_xml, n_rels in notes_xmls:
        fixed_nrels = _rewrite_notes_master_rel(n_rels, nm_rel_target)
        preserved[f"ppt/notesSlides/notesSlide{n_num}.xml"] = n_xml.encode("utf-8")
        preserved[f"ppt/notesSlides/_rels/notesSlide{n_num}.xml.rels"] = fixed_nrels.encode("utf-8")

    for m_path, m_bytes in media_files:
        preserved[m_path] = m_bytes

    # Validate every XML/rels part before returning
    for name, data in preserved.items():
        if name.endswith(".xml") or name.endswith(".rels"):
            try:
                ET.fromstring(data)
            except ET.ParseError as exc:
                raise TemplateValidationError(f"Generated XML failed validation ({name}): {exc}") from exc

    with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in preserved.items():
            zout.writestr(name, data)

    return out_buf.getvalue(), warnings
