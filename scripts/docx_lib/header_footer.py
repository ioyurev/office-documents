"""Inspection and removal helpers for OOXML word/header*.xml and word/footer*.xml parts."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

from lxml import etree

from docx_lib.constants import CT, REL, R, W
from docx_lib.markup import normalize_text
from docx_lib.models import DocxPatchError, HeaderFooterInfo

if TYPE_CHECKING:
    from collections.abc import Mapping

_REF_TAG_MAP = {
    "header": f"{W}headerReference",
    "footer": f"{W}footerReference",
}


@dataclass(frozen=True)
class HeaderFooterInspectResult:
    """Extracted headers/footers metadata and titlePg flag for a .docx document."""

    items: tuple[HeaderFooterInfo, ...]
    has_title_pg: bool


@dataclass(frozen=True)
class HeaderFooterDeleteResult:
    """Archive part paths removed by a delete_header_footer edit."""

    dropped_parts: tuple[str, ...]
    removed_rids: tuple[str, ...]


def _normalize_part_target(target: str) -> str | None:
    clean = target.strip().replace("\\", "/")
    if not clean or ":" in clean:
        return None
    if clean.startswith("/"):
        return clean.lstrip("/")
    return f"word/{clean.lstrip('./')}"


def _read_rel_target_map(rels_xml: bytes, parser: etree.XMLParser) -> dict[str, str]:
    rels_root = etree.fromstring(rels_xml, parser)
    out: dict[str, str] = {}
    for rel in rels_root.findall(f"{REL}Relationship"):
        if rel.get("TargetMode") == "External":
            continue
        rid = rel.get("Id")
        target = rel.get("Target", "")
        norm = _normalize_part_target(target)
        if rid and norm:
            out[rid] = norm
    return out


def _collect_part_references(
    doc_root: etree._Element,
    rid_to_target: Mapping[str, str],
) -> dict[str, tuple[str, str]]:
    part_refs: dict[str, tuple[str, str]] = {}
    for tag in _REF_TAG_MAP.values():
        for el in doc_root.iter(tag):
            rid = el.get(f"{R}id", "")
            ref_type = el.get(f"{W}type", "default")
            target = rid_to_target.get(rid)
            if target is not None:
                part_refs[target] = (ref_type, rid)
    return part_refs


def inspect_headers_footers(
    doc_root: etree._Element,
    rels_xml: bytes,
    hf_parts: Mapping[str, bytes],
    parser: etree.XMLParser,
) -> HeaderFooterInspectResult:
    """Inspect all header/footer XML parts and their <w:sectPr> references."""
    has_title_pg = doc_root.find(f".//{W}sectPr/{W}titlePg") is not None
    if not hf_parts:
        return HeaderFooterInspectResult(items=(), has_title_pg=has_title_pg)

    rid_to_target = _read_rel_target_map(rels_xml, parser)
    part_refs = _collect_part_references(doc_root, rid_to_target)
    items: list[HeaderFooterInfo] = []
    for part_name in sorted(hf_parts):
        kind = "header" if "/header" in part_name else "footer"
        ref_info = part_refs.get(part_name)
        hf_root = etree.fromstring(hf_parts[part_name], parser)
        raw_text = "".join(t.text or "" for t in hf_root.iter(f"{W}t"))
        instrs = tuple(
            cleaned for el in hf_root.iter(f"{W}instrText") if (cleaned := (el.text or "").strip())
        )
        fld_simples = tuple(
            val for el in hf_root.iter(f"{W}fldSimple") if (val := el.get(f"{W}instr", "").strip())
        )
        drawings_cnt = len(list(hf_root.iter(f"{W}drawing")))
        items.append(
            HeaderFooterInfo(
                part_name=part_name,
                kind=kind,
                ref_type=(ref_info[0] if ref_info is not None else None),  # noqa: MI001 -- pair tuple
                rel_id=(ref_info[1] if ref_info is not None else None),  # noqa: MI001 -- pair tuple
                text=normalize_text(raw_text),
                fields=instrs + fld_simples,
                drawings=drawings_cnt,
            )
        )
    return HeaderFooterInspectResult(items=tuple(items), has_title_pg=has_title_pg)


def delete_header_footer_part(  # noqa: C901, PLR0912, PLR0913 -- sequential OOXML cleanup steps
    *,
    doc_root: etree._Element,
    rels_root: etree._Element,
    ct_root: etree._Element,
    kind: str,
    ref_type: str | None = None,
    part_name: str | None = None,
    edit_id: str,
) -> HeaderFooterDeleteResult:
    """Remove a header/footer reference, relationship, Content_Types override, and part."""
    ref_tag = _REF_TAG_MAP.get(kind)
    if ref_tag is None:
        raise ValueError(f"Edit {edit_id}: unsupported header/footer kind {kind!r}.")
    if ref_type is None and part_name is None:
        raise ValueError(
            f"Edit {edit_id}: delete_header_footer requires 'ref_type' or 'part_name'."
        )

    rid_to_target: dict[str, str] = {}
    for rel in rels_root.findall(f"{REL}Relationship"):
        rid = rel.get("Id")
        norm = _normalize_part_target(rel.get("Target", ""))
        if rid and norm:
            rid_to_target[rid] = norm

    removed_rids: list[str] = []
    dropped_parts: list[str] = []
    for ref_el in list(doc_root.iter(ref_tag)):
        el_rid = ref_el.get(f"{R}id", "")
        el_type = ref_el.get(f"{W}type", "default")
        el_part = rid_to_target.get(el_rid)
        matches_type = ref_type is None or el_type == ref_type
        matches_part = part_name is None or el_part == part_name
        if matches_type and matches_part:
            parent = ref_el.getparent()
            if parent is not None:
                parent.remove(ref_el)
            if el_rid:
                removed_rids.append(el_rid)
            if el_part is not None and el_part not in dropped_parts:
                dropped_parts.append(el_part)

    if not dropped_parts and part_name is not None:
        dropped_parts.append(part_name)
        for rid, tgt in rid_to_target.items():
            if tgt == part_name:
                removed_rids.append(rid)

    if not dropped_parts:
        raise DocxPatchError(
            f"Edit {edit_id}: no matching {kind} found "
            f"(ref_type={ref_type!r}, part_name={part_name!r})."
        )

    dropped_override_names = {f"/{p.lstrip('/')}" for p in dropped_parts}
    for ov in list(ct_root.findall(f"{CT}Override")):
        if ov.get("PartName") in dropped_override_names:
            ct_root.remove(ov)

    for rel in list(rels_root.findall(f"{REL}Relationship")):
        if rel.get("Id") in removed_rids:
            rels_root.remove(rel)

    return HeaderFooterDeleteResult(
        dropped_parts=tuple(dropped_parts),
        removed_rids=tuple(removed_rids),
    )
