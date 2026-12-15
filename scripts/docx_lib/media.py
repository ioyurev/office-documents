"""OOXML image header readers, drawing blip replacement, and media cleanup."""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING

from lxml import etree

from docx_lib.constants import (
    ASVG,
    ASVG_NS,
    CT,
    EMU_PER_CM,
    IMAGE_CONTENT_TYPES,
    IMAGE_REL_TYPE,
    PIC,
    REL,
    SVG_BLIP_EXT_URI,
    WP,
    A,
    R,
    W,
)
from docx_lib.image_headers import read_image_dimensions
from docx_lib.models import (
    AnchorMatchError,
    DocxPatchError,
    ImageDimensions,
    MediaInput,
    MediaReplaceOutcome,
    MediaWrite,
)
from docx_lib.ole_objects import replace_object_with_drawing

if TYPE_CHECKING:
    from collections.abc import Sequence


@dataclass(frozen=True)
class MediaDocContext:
    """Document XML and relationship context for media replacement."""

    doc_root: etree._Element
    rels_root: etree._Element
    ct_root: etree._Element
    edit_id: str
    paragraph_index: int


@dataclass(frozen=True)
class MediaReplaceOptions:
    """Formatting and conversion flags for replacing paragraph media."""

    preserve_aspect_ratio: bool = True
    target_width_cm: float | None = None
    clear_src_rect: bool = False
    clear_pic_descr: bool = False
    allow_object_to_drawing: bool = False


@dataclass(frozen=True)
class _BlipWriteResult:
    write: MediaWrite
    replaced_old_rid: str | None = None


def extract_drawing_rids(p: etree._Element) -> tuple[str, ...]:
    """Return unique drawing and svgBlip relationship IDs referenced inside a paragraph."""
    rids: list[str] = []
    for blip in p.iter(f"{A}blip"):
        rid = blip.get(f"{R}embed")
        if rid and rid not in rids:
            rids.append(rid)
    for svg_blip in p.iter(f"{ASVG}svgBlip"):
        rid = svg_blip.get(f"{R}embed")
        label = f"{rid}(svg)" if rid else ""
        if label and label not in rids:
            rids.append(label)
    return tuple(rids)


def collect_element_rids(el: etree._Element) -> tuple[str, ...]:
    """Collect all relationship IDs (r:embed, r:id) referenced inside a subtree."""
    rids: list[str] = []
    for node in el.iter():
        for attr in (f"{R}embed", f"{R}id"):
            rid = node.get(attr)
            if rid and rid not in rids:
                rids.append(rid)
    return tuple(rids)


def _normalize_word_target(target: str) -> str | None:
    clean = target.strip().replace("\\", "/")
    if not clean or ":" in clean:
        return None
    if clean.startswith("/"):
        return clean.lstrip("/")
    return f"word/{clean.lstrip('./')}"


def _collect_active_media_targets(rels_xmls: Sequence[bytes]) -> set[str]:
    active: set[str] = set()
    for xml_bytes in rels_xmls:
        rels_root = etree.fromstring(xml_bytes)
        for rel in rels_root.findall(f"{REL}Relationship"):
            if rel.get("TargetMode") == "External":
                continue
            norm = _normalize_word_target(rel.get("Target", ""))
            if norm and norm.startswith("word/media/"):
                active.add(norm)
    return active


def collect_orphaned_media_paths(
    *,
    candidate_rids: Sequence[str],
    rels_before_root: etree._Element,
    rels_after_xmls: Sequence[bytes],
    written_paths: set[str],
) -> tuple[str, ...]:
    """Identify word/media/* files dropped during patching and unreferenced in any .rels."""
    if not candidate_rids:
        return ()
    cand_set = set(candidate_rids)
    old_targets: set[str] = set()
    for rel in rels_before_root.findall(f"{REL}Relationship"):
        if rel.get("Id") in cand_set and rel.get("Type") == IMAGE_REL_TYPE:
            norm = _normalize_word_target(rel.get("Target", ""))
            if norm and norm.startswith("word/media/"):
                old_targets.add(norm)
    if not old_targets:
        return ()
    active_after = _collect_active_media_targets(rels_after_xmls)
    return tuple(sorted(old_targets - active_after - written_paths))


def _next_relationship_id(rels_root: etree._Element) -> str:
    rid_nums: list[int] = []
    for el in rels_root.findall(f"{REL}Relationship"):
        m = re.match(r"^rId(\d+)$", el.get("Id", ""))
        if m:
            rid_nums.append(int(m.group(1)))
    return f"rId{(max(rid_nums) + 1) if rid_nums else 1}"


def _ensure_content_type_default(ct_root: etree._Element, ext: str) -> None:
    ext_clean = ext.lstrip(".").lower()
    content_type = IMAGE_CONTENT_TYPES.get(ext_clean)
    if content_type is None:
        return
    if any(el.get("Extension", "").lower() == ext_clean for el in ct_root.findall(f"{CT}Default")):
        return
    default_el = etree.SubElement(ct_root, f"{CT}Default")
    default_el.set("Extension", ext_clean)
    default_el.set("ContentType", content_type)


def _apply_extent_dims(
    ext_el: etree._Element,
    dims: ImageDimensions | None,
    target_cx_emu: int | None,
) -> None:
    cx_raw = ext_el.get("cx", "")
    cx_val = (
        target_cx_emu
        if target_cx_emu is not None
        else (int(cx_raw) if cx_raw.isdigit() and int(cx_raw) > 0 else None)
    )
    if cx_val is None:
        return
    ext_el.set("cx", str(cx_val))
    if dims is not None:
        new_cy = round(cx_val * dims.height / dims.width)
        ext_el.set("cy", str(max(1, new_cy)))


def _update_drawing_aspect_ratio(
    p: etree._Element,
    dims: ImageDimensions | None,
    *,
    target_width_cm: float | None = None,
) -> None:
    target_cx_emu = round(target_width_cm * EMU_PER_CM) if target_width_cm is not None else None
    for drawing in p.iter(f"{W}drawing"):
        for ext_el in drawing.iter(f"{WP}extent"):
            _apply_extent_dims(ext_el, dims, target_cx_emu)
        for sp_pr in drawing.iter(f"{PIC}spPr"):
            for ext_el in sp_pr.iter(f"{A}ext"):
                _apply_extent_dims(ext_el, dims, target_cx_emu)


def resize_paragraph_drawing(
    p: etree._Element,
    *,
    target_width_cm: float,
    edit_id: str,
    paragraph_index: int,
) -> None:
    """Proportionally resize a single <w:drawing> in paragraph p to target_width_cm."""
    drawings = list(p.iter(f"{W}drawing"))
    if len(drawings) != 1:
        raise AnchorMatchError(
            f"Edit {edit_id} @ p#{paragraph_index}: target_width_cm on format_only "
            f"requires exactly 1 <w:drawing>, found {len(drawings)}."
        )
    drawing = next(iter(drawings))
    wp_ext = drawing.find(f".//{WP}extent")
    if wp_ext is None:
        raise DocxPatchError(
            f"Edit {edit_id} @ p#{paragraph_index}: drawing has no <wp:extent> element."
        )
    cx_raw = wp_ext.get("cx", "")
    cy_raw = wp_ext.get("cy", "")
    if not (cx_raw.isdigit() and cy_raw.isdigit() and int(cx_raw) > 0 and int(cy_raw) > 0):
        raise DocxPatchError(
            f"Edit {edit_id} @ p#{paragraph_index}: invalid drawing extent "
            f"cx={cx_raw!r}, cy={cy_raw!r}."
        )
    dims = ImageDimensions(width=int(cx_raw), height=int(cy_raw))
    _update_drawing_aspect_ratio(p, dims, target_width_cm=target_width_cm)


def _replace_blip_target(
    blip_el: etree._Element,
    *,
    ctx: MediaDocContext,
    tag_for_count: str,
    data: bytes,
    norm_ext: str,
) -> _BlipWriteResult:
    old_rid = blip_el.get(f"{R}embed")
    if not old_rid:
        raise AnchorMatchError(
            f"Edit {ctx.edit_id} @ p#{ctx.paragraph_index}: drawing blip has empty r:embed."
        )
    rel_el = next(
        (el for el in ctx.rels_root.findall(f"{REL}Relationship") if el.get("Id") == old_rid),
        None,
    )
    if rel_el is None:
        raise DocxPatchError(
            f"Edit {ctx.edit_id} @ p#{ctx.paragraph_index}: relationship {old_rid!r} not found."
        )
    old_target = rel_el.get("Target", "")
    if not old_target:
        raise DocxPatchError(
            f"Edit {ctx.edit_id} @ p#{ctx.paragraph_index}: relationship {old_rid!r} has empty Target."
        )
    old_ext = Path(old_target).suffix.lower()
    total_uses = sum(1 for el in ctx.doc_root.iter(tag_for_count) if el.get(f"{R}embed") == old_rid)
    if total_uses == 1 and old_ext == norm_ext:
        archive_path = (
            old_target.lstrip("/") if old_target.startswith("/") else f"word/{old_target}"
        )
        return _BlipWriteResult(write=MediaWrite(archive_path=archive_path, data=data))

    new_rid = _next_relationship_id(ctx.rels_root)
    new_rel_target = f"media/replaced_{new_rid}{norm_ext}"
    archive_path = f"word/{new_rel_target}"
    new_rel = etree.SubElement(ctx.rels_root, f"{REL}Relationship")
    new_rel.set("Id", new_rid)
    new_rel.set("Type", IMAGE_REL_TYPE)
    new_rel.set("Target", new_rel_target)
    blip_el.set(f"{R}embed", new_rid)
    _ensure_content_type_default(ctx.ct_root, norm_ext)
    return _BlipWriteResult(
        write=MediaWrite(archive_path=archive_path, data=data),
        replaced_old_rid=old_rid,
    )


def _strip_svg_blips(blip: etree._Element) -> tuple[str, ...]:
    ext_lst = blip.find(f"{A}extLst")
    if ext_lst is None:
        return ()
    removed_rids: list[str] = []
    for ext_el in list(ext_lst.findall(f"{A}ext")):
        svg_node = ext_el.find(f"{ASVG}svgBlip")
        if svg_node is not None:
            rid = svg_node.get(f"{R}embed")
            if rid:
                removed_rids.append(rid)
            ext_lst.remove(ext_el)
    if len(ext_lst) == 0:
        blip.remove(ext_lst)
    return tuple(removed_rids)


def _apply_svg_blip_replacement(
    blip: etree._Element,
    *,
    ctx: MediaDocContext,
    svg_data: bytes | None,
) -> _BlipWriteResult | None:
    if svg_data is None:
        return None
    existing_svg = blip.find(f".//{ASVG}svgBlip")
    if existing_svg is not None:
        return _replace_blip_target(
            existing_svg,
            ctx=ctx,
            tag_for_count=f"{ASVG}svgBlip",
            data=svg_data,
            norm_ext=".svg",
        )
    new_rid = _next_relationship_id(ctx.rels_root)
    new_rel_target = f"media/replaced_{new_rid}.svg"
    new_rel = etree.SubElement(ctx.rels_root, f"{REL}Relationship")
    new_rel.set("Id", new_rid)
    new_rel.set("Type", IMAGE_REL_TYPE)
    new_rel.set("Target", new_rel_target)
    _ensure_content_type_default(ctx.ct_root, ".svg")
    ext_lst = blip.find(f"{A}extLst")
    if ext_lst is None:
        ext_lst = etree.SubElement(blip, f"{A}extLst")
    ext_el = etree.SubElement(ext_lst, f"{A}ext")
    ext_el.set("uri", SVG_BLIP_EXT_URI)
    svg_blip = etree.SubElement(ext_el, f"{ASVG}svgBlip", nsmap={"asvg": ASVG_NS})
    svg_blip.set(f"{R}embed", new_rid)
    return _BlipWriteResult(write=MediaWrite(archive_path=f"word/{new_rel_target}", data=svg_data))


def _cleanup_drawing_metadata(
    p: etree._Element,
    *,
    clear_src_rect: bool,
    clear_pic_descr: bool,
) -> None:
    if clear_src_rect:
        for bf in list(p.iter(f"{PIC}blipFill")):
            for sr in list(bf.findall(f"{A}srcRect")):
                bf.remove(sr)
    if clear_pic_descr:
        for el in p.iter(f"{WP}docPr"):
            if "descr" in el.attrib:
                del el.attrib["descr"]
        for el in p.iter(f"{PIC}cNvPr"):
            if "descr" in el.attrib:
                del el.attrib["descr"]


def replace_paragraph_media(
    p: etree._Element,
    *,
    ctx: MediaDocContext,
    media_in: MediaInput,
    options: MediaReplaceOptions,
) -> MediaReplaceOutcome:
    """Replace embedded drawing or OLE object media inside a paragraph."""
    blips = [el for el in p.iter(f"{A}blip") if el.get(f"{R}embed") is not None]
    if len(blips) == 0 and options.allow_object_to_drawing and p.find(f".//{W}object") is not None:
        return replace_object_with_drawing(
            p,
            ctx=ctx,
            media_in=media_in,
            target_width_cm=options.target_width_cm,
        )
    if len(blips) != 1:
        raise AnchorMatchError(
            f"Edit {ctx.edit_id} @ p#{ctx.paragraph_index}: replace_media requires "
            f"exactly 1 embedded drawing blip, found {len(blips)}."
        )
    blip = next(iter(blips))
    norm_ext = f".{media_in.extension.lstrip('.').lower()}"
    main_res = _replace_blip_target(
        blip,
        ctx=ctx,
        tag_for_count=f"{A}blip",
        data=media_in.data,
        norm_ext=norm_ext,
    )
    writes: list[MediaWrite] = [main_res.write]
    removed_rids: list[str] = []
    if main_res.replaced_old_rid is not None:
        removed_rids.append(main_res.replaced_old_rid)

    if media_in.svg_data is not None:
        svg_res = _apply_svg_blip_replacement(blip, ctx=ctx, svg_data=media_in.svg_data)
        if svg_res is not None:
            writes.append(svg_res.write)
            if svg_res.replaced_old_rid is not None:
                removed_rids.append(svg_res.replaced_old_rid)
    else:
        removed_rids.extend(_strip_svg_blips(blip))

    _cleanup_drawing_metadata(
        p,
        clear_src_rect=options.clear_src_rect,
        clear_pic_descr=options.clear_pic_descr,
    )
    if options.preserve_aspect_ratio or options.target_width_cm is not None:
        dims = read_image_dimensions(media_in.data) if options.preserve_aspect_ratio else None
        if dims is not None or options.target_width_cm is not None:
            _update_drawing_aspect_ratio(p, dims, target_width_cm=options.target_width_cm)

    return MediaReplaceOutcome(
        writes=tuple(writes),
        removed_rids=tuple(removed_rids),
    )
