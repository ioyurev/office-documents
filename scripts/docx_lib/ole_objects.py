"""Convert embedded VML/OLE <w:object> nodes into inline OOXML <w:drawing> figures."""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import TYPE_CHECKING

from lxml import etree

from docx_lib.constants import (
    A_NS,
    ASVG_NS,
    CT,
    DEFAULT_OBJECT_WIDTH_EMU,
    EMU_PER_CM,
    EMU_PER_PT,
    IMAGE_CONTENT_TYPES,
    IMAGE_REL_TYPE,
    PIC,
    PIC_NS,
    R_NS,
    REL,
    WP,
    WP_NS,
    A,
    R,
    W,
)
from docx_lib.image_headers import read_image_dimensions
from docx_lib.models import (
    AnchorMatchError,
    DocxPatchError,
    MediaReplaceOutcome,
    MediaWrite,
)

if TYPE_CHECKING:
    from docx_lib.media import MediaDocContext
    from docx_lib.models import ImageDimensions, MediaInput

_ = ASVG_NS


@dataclass(frozen=True)
class _ExtentEmu:
    cx: int
    cy: int


def _next_rel_id(rels_root: etree._Element) -> str:
    rid_nums: list[int] = []
    for el in rels_root.findall(f"{REL}Relationship"):
        m = re.match(r"^rId(\d+)$", el.get("Id", ""))
        if m:
            rid_nums.append(int(m.group(1)))
    return f"rId{(max(rid_nums) + 1) if rid_nums else 1}"


def _ensure_ct_default(ct_root: etree._Element, ext: str) -> None:
    ext_clean = ext.lstrip(".").lower()
    content_type = IMAGE_CONTENT_TYPES.get(ext_clean)
    if content_type is None:
        return
    if any(el.get("Extension", "").lower() == ext_clean for el in ct_root.findall(f"{CT}Default")):
        return
    default_el = etree.SubElement(ct_root, f"{CT}Default")
    default_el.set("Extension", ext_clean)
    default_el.set("ContentType", content_type)


def _next_docpr_id(doc_root: etree._Element) -> str:
    max_id = 0
    for el in doc_root.iter(f"{WP}docPr"):
        raw = el.get("id", "")
        if raw.isdigit():
            max_id = max(max_id, int(raw))
    return str(max_id + 1)


def _extract_object_extent_emu(
    obj_el: etree._Element,
    dims: ImageDimensions | None,
    *,
    target_width_cm: float | None,
) -> _ExtentEmu:
    cx_emu: int | None = (
        round(target_width_cm * EMU_PER_CM) if target_width_cm is not None else None
    )
    cy_emu: int | None = None
    for el in obj_el.iter():
        if etree.QName(el).localname == "shape":
            style = el.get("style", "")
            w_m = re.search(r"width:\s*([0-9.]+)pt", style)
            h_m = re.search(r"height:\s*([0-9.]+)pt", style)
            if cx_emu is None and w_m is not None:
                cx_emu = round(float(w_m.group(1)) * EMU_PER_PT)
            if h_m is not None:
                cy_emu = round(float(h_m.group(1)) * EMU_PER_PT)
            break
    if cx_emu is None:
        cx_emu = DEFAULT_OBJECT_WIDTH_EMU
    if dims is not None:
        cy_emu = max(1, round(cx_emu * dims.height / dims.width))
    elif cy_emu is None:
        cy_emu = cx_emu
    return _ExtentEmu(cx=cx_emu, cy=cy_emu)


def _build_inline_drawing(
    *,
    embed_rid: str,
    extent: _ExtentEmu,
    docpr_id: str,
) -> etree._Element:
    nsmap = {"wp": WP_NS, "a": A_NS, "pic": PIC_NS, "r": R_NS}
    drawing = etree.Element(f"{W}drawing", nsmap=nsmap)
    inline = etree.SubElement(drawing, f"{WP}inline")
    for attr in ("distT", "distB", "distL", "distR"):
        inline.set(attr, "0")
    ext = etree.SubElement(inline, f"{WP}extent")
    ext.set("cx", str(extent.cx))
    ext.set("cy", str(extent.cy))
    eff = etree.SubElement(inline, f"{WP}effectExtent")
    for attr in ("l", "t", "r", "b"):
        eff.set(attr, "0")
    doc_pr = etree.SubElement(inline, f"{WP}docPr")
    doc_pr.set("id", docpr_id)
    doc_pr.set("name", f"Picture {docpr_id}")
    c_nv_gf = etree.SubElement(inline, f"{WP}cNvGraphicFramePr")
    gf_locks = etree.SubElement(c_nv_gf, f"{A}graphicFrameLocks")
    gf_locks.set("noChangeAspect", "1")
    graphic = etree.SubElement(inline, f"{A}graphic")
    g_data = etree.SubElement(graphic, f"{A}graphicData")
    g_data.set("uri", "http://schemas.openxmlformats.org/drawingml/2006/picture")
    pic = etree.SubElement(g_data, f"{PIC}pic")
    nv_pic = etree.SubElement(pic, f"{PIC}nvPicPr")
    c_nv_pr = etree.SubElement(nv_pic, f"{PIC}cNvPr")
    c_nv_pr.set("id", "0")
    c_nv_pr.set("name", f"Picture {docpr_id}")
    c_nv_pic_pr = etree.SubElement(nv_pic, f"{PIC}cNvPicPr")
    pic_locks = etree.SubElement(c_nv_pic_pr, f"{A}picLocks")
    pic_locks.set("noChangeAspect", "1")
    blip_fill = etree.SubElement(pic, f"{PIC}blipFill")
    blip = etree.SubElement(blip_fill, f"{A}blip")
    blip.set(f"{R}embed", embed_rid)
    stretch = etree.SubElement(blip_fill, f"{A}stretch")
    etree.SubElement(stretch, f"{A}fillRect")
    sp_pr = etree.SubElement(pic, f"{PIC}spPr")
    xfrm = etree.SubElement(sp_pr, f"{A}xfrm")
    off = etree.SubElement(xfrm, f"{A}off")
    off.set("x", "0")
    off.set("y", "0")
    a_ext = etree.SubElement(xfrm, f"{A}ext")
    a_ext.set("cx", str(extent.cx))
    a_ext.set("cy", str(extent.cy))
    prst_geom = etree.SubElement(sp_pr, f"{A}prstGeom")
    prst_geom.set("prst", "rect")
    etree.SubElement(prst_geom, f"{A}avLst")
    return drawing


def replace_object_with_drawing(
    p: etree._Element,
    *,
    ctx: MediaDocContext,
    media_in: MediaInput,
    target_width_cm: float | None,
) -> MediaReplaceOutcome:
    """Replace a single <w:object> inside a paragraph with an inline <w:drawing>."""
    objs = list(p.iter(f"{W}object"))
    if len(objs) != 1:
        raise AnchorMatchError(
            f"Edit {ctx.edit_id} @ p#{ctx.paragraph_index}: allow_object_to_drawing "
            f"requires exactly 1 <w:object>, found {len(objs)}."
        )
    obj = next(iter(objs))
    parent_run = obj.getparent()
    if parent_run is None or parent_run.tag != f"{W}r":
        raise DocxPatchError(
            f"Edit {ctx.edit_id} @ p#{ctx.paragraph_index}: <w:object> parent must be <w:r>."
        )

    removed_rids: list[str] = []
    for el in obj.iter():
        if etree.QName(el).localname in ("imagedata", "OLEObject"):
            rid = el.get(f"{R}id")
            if rid and rid not in removed_rids:
                removed_rids.append(rid)

    norm_ext = f".{media_in.extension.lstrip('.').lower()}"
    new_rid = _next_rel_id(ctx.rels_root)
    new_rel_target = f"media/replaced_{new_rid}{norm_ext}"
    new_rel = etree.SubElement(ctx.rels_root, f"{REL}Relationship")
    new_rel.set("Id", new_rid)
    new_rel.set("Type", IMAGE_REL_TYPE)
    new_rel.set("Target", new_rel_target)
    _ensure_ct_default(ctx.ct_root, norm_ext)

    dims = read_image_dimensions(media_in.data)
    extent = _extract_object_extent_emu(obj, dims, target_width_cm=target_width_cm)
    drawing = _build_inline_drawing(
        embed_rid=new_rid,
        extent=extent,
        docpr_id=_next_docpr_id(ctx.doc_root),
    )
    obj_idx = list(parent_run).index(obj)
    parent_run.remove(obj)
    parent_run.insert(obj_idx, drawing)

    return MediaReplaceOutcome(
        writes=(MediaWrite(archive_path=f"word/{new_rel_target}", data=media_in.data),),
        removed_rids=tuple(removed_rids),
        drawings_added=1,
        ole_objects_removed=1,
    )
