"""Pure lossless OOXML patcher for .pptx slides, tables, and speaker notes."""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import TYPE_CHECKING

from lxml import etree
from ooxml_common.xml_utils import parse_xml_bytes, serialize_xml

from pptx_lib.constants import DML, PML, XML_SPACE
from pptx_lib.inspector import (
    drawing_paragraph_text,
    read_notes_text,
    resolve_notes_path,
    resolve_slide_paths,
)
from pptx_lib.models import (
    AnchorMatchError,
    InvariantViolationError,
    PptxEditSpec,
    PptxPatchError,
    PptxPatchManifest,
    PptxPatchOp,
    SlideNotFoundError,
)

if TYPE_CHECKING:
    from collections.abc import Mapping

    from ooxml_common.archive import ZipEntry


@dataclass(frozen=True)
class _TextSpan:
    element: etree._Element
    start: int
    end: int


@dataclass(frozen=True)
class PptxPatchOutcome:
    """In-memory XML overrides and summary counters produced by patching."""

    overrides: dict[str, bytes]
    slides_count: int
    replacements_applied: int
    notes_updated: int
    applied: tuple[str, ...]


def _set_preserving_ws(t_el: etree._Element, text: str) -> None:
    t_el.text = text
    if text != text.strip() or "\n" in text:
        t_el.set(XML_SPACE, "preserve")
    elif XML_SPACE in t_el.attrib:
        del t_el.attrib[XML_SPACE]


def _replace_in_paragraph(p_el: etree._Element, old: str, new: str) -> int:
    t_nodes = [t_el for r_el in p_el.findall(f"{DML}r") for t_el in r_el.findall(f"{DML}t")]
    if not t_nodes:
        return 0
    spans: list[_TextSpan] = []
    cursor = 0
    parts: list[str] = []
    for t_el in t_nodes:
        txt = t_el.text or ""
        spans.append(_TextSpan(element=t_el, start=cursor, end=cursor + len(txt)))
        parts.append(txt)
        cursor += len(txt)

    matches = list(re.finditer(re.escape(old), "".join(parts)))
    for m in reversed(matches):
        m_start, m_end = m.start(), m.end()
        overlapping = [sp for sp in spans if sp.end > m_start and sp.start < m_end]
        if not overlapping:
            continue
        first_sp = next(iter(overlapping))
        last_sp = next(reversed(overlapping))
        if first_sp is last_sp:
            cur = first_sp.element.text or ""
            _set_preserving_ws(
                first_sp.element,
                cur[: m_start - first_sp.start] + new + cur[m_end - first_sp.start :],
            )
            continue
        first_cur = first_sp.element.text or ""
        last_cur = last_sp.element.text or ""
        _set_preserving_ws(first_sp.element, first_cur[: m_start - first_sp.start] + new)
        _set_preserving_ws(last_sp.element, last_cur[m_end - last_sp.start :])
        for mid in overlapping:
            if mid is not first_sp and mid is not last_sp:
                mid.element.text = ""
    return len(matches)


def _iter_target_paragraphs(
    slide_root: etree._Element,
    shape_name: str | None,
) -> list[etree._Element]:
    if shape_name is None:
        return list(slide_root.iter(f"{DML}p"))
    matched: list[etree._Element] = []
    for sp in slide_root.iter(f"{PML}sp"):
        c_nv_pr = sp.find(f"{PML}nvSpPr/{PML}cNvPr")
        if c_nv_pr is not None and c_nv_pr.get("name") == shape_name:
            matched.extend(sp.findall(f".//{DML}p"))
    return matched


def _apply_replace_text(slide_root: etree._Element, spec: PptxEditSpec) -> int:
    old = spec.old or ""
    new = spec.new or ""
    paragraphs = _iter_target_paragraphs(slide_root, spec.shape_name)
    total = sum(_replace_in_paragraph(p_el, old, new) for p_el in paragraphs)
    if total == 0:
        raise AnchorMatchError(f"Edit {spec.edit_id} @ slide {spec.slide}: text {old!r} not found.")
    if spec.expected_count is not None and total != spec.expected_count:
        raise AnchorMatchError(
            f"Edit {spec.edit_id} @ slide {spec.slide}: expected {spec.expected_count} "
            f"matches for {old!r}, got {total}."
        )
    return total


def _apply_replace_table_cell(slide_root: etree._Element, spec: PptxEditSpec) -> int:
    tables = list(slide_root.iter(f"{DML}tbl"))
    tbl = next((t for idx, t in enumerate(tables) if idx == spec.table_index), None)
    if tbl is None:
        raise AnchorMatchError(
            f"Edit {spec.edit_id} @ slide {spec.slide}: table_index={spec.table_index} not found."
        )
    rows = tbl.findall(f"{DML}tr")
    tr = next((r for idx, r in enumerate(rows) if idx == spec.row_index), None)
    if tr is None:
        raise AnchorMatchError(
            f"Edit {spec.edit_id} @ slide {spec.slide}: row_index={spec.row_index} out of range."
        )
    cells = tr.findall(f"{DML}tc")
    tc = next((c for idx, c in enumerate(cells) if idx == spec.col_index), None)
    if tc is None:
        raise AnchorMatchError(
            f"Edit {spec.edit_id} @ slide {spec.slide}: col_index={spec.col_index} out of range."
        )
    new_text = spec.new or ""
    if spec.old is not None:
        cnt = sum(
            _replace_in_paragraph(p_el, spec.old, new_text) for p_el in tc.findall(f".//{DML}p")
        )
        if cnt == 0:
            raise AnchorMatchError(
                f"Edit {spec.edit_id} @ slide {spec.slide}: cell substring {spec.old!r} not found."
            )
        return cnt
    t_nodes = list(tc.iter(f"{DML}t"))
    if not t_nodes:
        raise AnchorMatchError(
            f"Edit {spec.edit_id} @ slide {spec.slide}: target cell has no <a:t> text run."
        )
    first_t = next(iter(t_nodes))
    _set_preserving_ws(first_t, new_text)
    for extra_t in t_nodes[1:]:
        extra_t.text = ""
    return 1


def _apply_set_notes(notes_root: etree._Element, spec: PptxEditSpec) -> None:
    body_sps = [
        sp
        for sp in notes_root.iter(f"{PML}sp")
        if any(ph.get("type") == "body" for ph in sp.findall(f"{PML}nvSpPr/{PML}nvPr/{PML}ph"))
    ]
    body_sp = next(iter(body_sps), None)
    if body_sp is None:
        raise PptxPatchError(
            f"Edit {spec.edit_id} @ slide {spec.slide}: notesSlide has no body placeholder."
        )
    tx_body = body_sp.find(f"{PML}txBody")
    if tx_body is None:
        raise PptxPatchError(
            f"Edit {spec.edit_id} @ slide {spec.slide}: notes body lacks <p:txBody>."
        )
    first_p = tx_body.find(f"{DML}p")
    for extra_p in tx_body.findall(f"{DML}p")[1:]:
        tx_body.remove(extra_p)
    if first_p is None:
        first_p = etree.SubElement(tx_body, f"{DML}p")
    r_el = first_p.find(f"{DML}r")
    if r_el is None:
        r_el = etree.SubElement(first_p, f"{DML}r")
    t_el = r_el.find(f"{DML}t")
    if t_el is None:
        t_el = etree.SubElement(r_el, f"{DML}t")
    _set_preserving_ws(t_el, spec.notes_text or "")


def _verify_text_assertions(
    entries: Mapping[str, ZipEntry],
    overrides: Mapping[str, bytes],
    slide_paths: tuple[str, ...],
    manifest: PptxPatchManifest,
) -> None:
    effective = dict(entries)
    for path, data in overrides.items():
        effective[path] = type(entries[path])(info=entries[path].info, data=data)
    chunks: list[str] = []
    for spath in slide_paths:
        s_root = parse_xml_bytes(effective[spath].data)
        chunks.extend(drawing_paragraph_text(p_el) for p_el in s_root.iter(f"{DML}p"))
        notes_txt = read_notes_text(effective, spath)
        if notes_txt:
            chunks.append(notes_txt)
    full_text = "\n".join(chunks)
    for forb in manifest.assertions.forbidden_substrings:
        if forb in full_text:
            raise InvariantViolationError(f"Forbidden substring still present: {forb!r}")
    for req in manifest.assertions.required_substrings:
        if req not in full_text:
            raise InvariantViolationError(f"Required substring missing: {req!r}")


def apply_manifest_to_entries(
    entries: Mapping[str, ZipEntry],
    manifest: PptxPatchManifest,
) -> PptxPatchOutcome:
    """Apply .pptx manifest edits to XML parts in memory."""
    slide_paths = resolve_slide_paths(entries)
    parsed_xmls: dict[str, etree._Element] = {}
    replacements_applied = 0
    notes_updated = 0
    applied: list[str] = []

    def get_root(xml_path: str) -> etree._Element:
        if xml_path not in parsed_xmls:
            parsed_xmls[xml_path] = parse_xml_bytes(entries[xml_path].data)
        return parsed_xmls[xml_path]

    for spec in manifest.edits:
        s_path = next((p for idx, p in enumerate(slide_paths, start=1) if idx == spec.slide), None)
        if s_path is None:
            raise SlideNotFoundError(
                f"Edit {spec.edit_id}: slide {spec.slide} out of range (1..{len(slide_paths)})."
            )
        if spec.op is PptxPatchOp.REPLACE_TEXT:
            cnt = _apply_replace_text(get_root(s_path), spec)
            replacements_applied += cnt
            applied.append(f"[{spec.edit_id} replace_text({cnt}) @ slide {spec.slide}]")
        elif spec.op is PptxPatchOp.REPLACE_TABLE_CELL:
            cnt = _apply_replace_table_cell(get_root(s_path), spec)
            replacements_applied += cnt
            applied.append(f"[{spec.edit_id} replace_table_cell({cnt}) @ slide {spec.slide}]")
        elif spec.op is PptxPatchOp.SET_NOTES:
            notes_path = resolve_notes_path(entries, s_path)
            if notes_path is None or notes_path not in entries:
                raise PptxPatchError(
                    f"Edit {spec.edit_id} @ slide {spec.slide}: slide has no linked notesSlide."
                )
            _apply_set_notes(get_root(notes_path), spec)
            notes_updated += 1
            applied.append(f"[{spec.edit_id} set_notes @ slide {spec.slide}]")

    overrides = {path: serialize_xml(root) for path, root in parsed_xmls.items()}
    _verify_text_assertions(entries, overrides, slide_paths, manifest)
    return PptxPatchOutcome(
        overrides=overrides,
        slides_count=len(slide_paths),
        replacements_applied=replacements_applied,
        notes_updated=notes_updated,
        applied=tuple(applied),
    )
