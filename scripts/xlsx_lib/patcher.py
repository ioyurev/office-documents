"""Pure lossless OOXML patcher for .xlsx worksheets and workbook metadata."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

from lxml import etree
from ooxml_common.xml_utils import parse_xml_bytes, serialize_xml

from xlsx_lib.coords import SML, XML_SPACE, col_letters_to_index, quote_sheet_name, split_cell_coord
from xlsx_lib.inspector import read_shared_strings, resolve_sheet_map
from xlsx_lib.models import (
    CellCoord,
    CellValueKind,
    CellWriteSpec,
    SheetNotFoundError,
    SheetRef,
    XlsxPatchManifest,
)

if TYPE_CHECKING:
    from collections.abc import Mapping

    from ooxml_common.archive import ZipEntry

_VOLATILE_CACHED_TYPES = frozenset({"b", "str", "s", "e"})
_CALC_CHAIN_PART = "xl/calcChain.xml"
_CALC_CHAIN_OVERRIDE = "/xl/calcChain.xml"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


@dataclass(frozen=True)
class PatchEntriesOutcome:
    """In-memory XML overrides produced by applying an XlsxPatchManifest."""

    overrides: dict[str, bytes]
    cells_written: int
    print_areas_updated: int
    dropped: frozenset[str] = frozenset()


def _ensure_row(sheet_data: etree._Element, row_num: int) -> etree._Element:
    rows = sheet_data.findall(f"{SML}row")
    for row_el in rows:
        r_raw = row_el.get("r")
        if r_raw and int(r_raw) == row_num:
            return row_el
    new_row = etree.Element(f"{SML}row", {"r": str(row_num)})
    for idx, row_el in enumerate(rows):
        r_raw = row_el.get("r")
        if r_raw and int(r_raw) > row_num:
            sheet_data.insert(idx, new_row)
            return new_row
    sheet_data.append(new_row)
    return new_row


def _ensure_cell(sheet_data: etree._Element, coord: CellCoord) -> etree._Element:
    row_el = _ensure_row(sheet_data, coord.row)
    target_col = col_letters_to_index(coord.col)
    cells = row_el.findall(f"{SML}c")
    for c_el in cells:
        if c_el.get("r") == coord.ref:
            return c_el
    new_c = etree.Element(f"{SML}c", {"r": coord.ref})
    for idx, c_el in enumerate(cells):
        c_ref = c_el.get("r")
        if c_ref and col_letters_to_index(split_cell_coord(c_ref).col) > target_col:
            row_el.insert(idx, new_c)
            return new_c
    row_el.append(new_c)
    return new_c


def _find_cell_style(sheet_data: etree._Element, ref: str) -> str | None:
    for c_el in sheet_data.iter(f"{SML}c"):
        if c_el.get("r") == ref:
            return c_el.get("s")
    return None


def apply_cell_write(sheet_data: etree._Element, spec: CellWriteSpec) -> None:
    """Write or clear one cell while preserving styles and untouched XML nodes."""
    src_style = (
        _find_cell_style(sheet_data, spec.copy_style_from)
        if spec.copy_style_from is not None
        else None
    )
    c_el = _ensure_cell(sheet_data, split_cell_coord(spec.cell))
    if src_style is not None:
        c_el.set("s", src_style)
    for child in list(c_el):
        c_el.remove(child)

    if spec.kind is CellValueKind.CLEAR:
        c_el.attrib.pop("t", None)
    elif spec.kind is CellValueKind.STRING:
        c_el.set("t", "inlineStr")
        is_el = etree.SubElement(c_el, f"{SML}is")
        t_el = etree.SubElement(is_el, f"{SML}t")
        txt = spec.value or ""
        if txt != txt.strip() or "\n" in txt:
            t_el.set(XML_SPACE, "preserve")
        t_el.text = txt
    elif spec.kind is CellValueKind.NUMBER:
        c_el.attrib.pop("t", None)
        v_el = etree.SubElement(c_el, f"{SML}v")
        v_el.text = spec.value or ""
    elif spec.kind is CellValueKind.BOOL:
        c_el.set("t", "b")
        v_el = etree.SubElement(c_el, f"{SML}v")
        v_el.text = spec.value or "0"
    elif spec.kind is CellValueKind.FORMULA:
        if c_el.get("t") in _VOLATILE_CACHED_TYPES:
            c_el.attrib.pop("t", None)
        f_el = etree.SubElement(c_el, f"{SML}f")
        f_el.text = (spec.value or "").lstrip("=")


def clear_formula_caches(ws_root: etree._Element) -> int:
    """Drop cached <v> values and stale cached types on every formula cell."""
    cleared = 0
    for c_el in ws_root.iter(f"{SML}c"):
        if c_el.find(f"{SML}f") is None:
            continue
        changed = False
        v_el = c_el.find(f"{SML}v")
        if v_el is not None:
            c_el.remove(v_el)
            changed = True
        if c_el.get("t") in _VOLATILE_CACHED_TYPES:
            c_el.attrib.pop("t", None)
            changed = True
        if changed:
            cleared += 1
    return cleared


def set_full_calc_on_load(wb_root: etree._Element, *, enabled: bool) -> None:
    """Set or remove fullCalcOnLoad='1' on xl/workbook.xml <calcPr>."""
    calc_pr = wb_root.find(f"{SML}calcPr")
    if calc_pr is None:
        if not enabled:
            return
        calc_pr = etree.SubElement(wb_root, f"{SML}calcPr")
    if enabled:
        calc_pr.set("fullCalcOnLoad", "1")
    else:
        calc_pr.attrib.pop("fullCalcOnLoad", None)


def update_print_area(
    wb_root: etree._Element,
    *,
    sheet_index: int,
    sheet_name: str,
    range_ref: str,
) -> None:
    """Create or replace _xlnm.Print_Area for the given sheet index."""
    dn_container = wb_root.find(f"{SML}definedNames")
    if dn_container is None:
        dn_container = etree.SubElement(wb_root, f"{SML}definedNames")
    expr = f"{quote_sheet_name(sheet_name)}!{range_ref}"
    local_id = str(sheet_index)
    for dn in dn_container.findall(f"{SML}definedName"):
        if dn.get("name") == "_xlnm.Print_Area" and dn.get("localSheetId") == local_id:
            dn.text = expr
            return
    new_dn = etree.SubElement(dn_container, f"{SML}definedName")
    new_dn.set("name", "_xlnm.Print_Area")
    new_dn.set("localSheetId", local_id)
    new_dn.text = expr


def _extract_recalc_cache_map(
    recalc_root: etree._Element,
    recalc_shared: tuple[str, ...],
) -> dict[str, tuple[str | None, str]]:
    cache_map: dict[str, tuple[str | None, str]] = {}
    for c_el in recalc_root.iter(f"{SML}c"):
        if c_el.find(f"{SML}f") is None:
            continue
        ref = c_el.get("r")
        v_el = c_el.find(f"{SML}v")
        if not ref or v_el is None or v_el.text is None:
            continue
        t_attr = c_el.get("t")
        if t_attr == "s":
            try:
                idx = int(v_el.text)
            except ValueError:
                cache_map[ref] = ("str", v_el.text)
                continue
            resolved = next(
                (val for pos, val in enumerate(recalc_shared) if pos == idx),
                v_el.text,
            )
            cache_map[ref] = ("str", resolved)
        else:
            cache_map[ref] = (t_attr, v_el.text)
    return cache_map


def merge_recalc_values(
    target_entries: Mapping[str, ZipEntry],
    overrides: dict[str, bytes],
    recalc_entries: Mapping[str, ZipEntry],
) -> int:
    """Copy only recalculated <v> and type attributes into lossless target worksheets."""
    recalc_shared = read_shared_strings(recalc_entries)
    recalc_by_name = {s.name: s.xml_path for s in resolve_sheet_map(recalc_entries)}
    target_sheets = resolve_sheet_map(target_entries)
    updated_cells = 0

    for sh in target_sheets:
        recalc_path = recalc_by_name.get(sh.name)
        if recalc_path is None or recalc_path not in recalc_entries:
            continue
        recalc_root = parse_xml_bytes(recalc_entries[recalc_path].data)
        cache_map = _extract_recalc_cache_map(recalc_root, recalc_shared)
        if not cache_map:
            continue
        base_bytes = overrides.get(sh.xml_path, target_entries[sh.xml_path].data)
        target_root = parse_xml_bytes(base_bytes)
        sheet_changed = False
        for c_el in target_root.iter(f"{SML}c"):
            if c_el.find(f"{SML}f") is None:
                continue
            ref = c_el.get("r", "")
            cached = cache_map.get(ref)
            if cached is None:
                continue
            t_new, v_new = cached
            if t_new is not None:
                c_el.set("t", t_new)
            else:
                c_el.attrib.pop("t", None)
            v_el = c_el.find(f"{SML}v")
            if v_el is None:
                v_el = etree.SubElement(c_el, f"{SML}v")
            v_el.text = v_new
            sheet_changed = True
            updated_cells += 1
        if sheet_changed:
            overrides[sh.xml_path] = serialize_xml(target_root)
    return updated_cells


def _resolve_sheet_index_map(sheet_refs: tuple[SheetRef, ...]) -> dict[str, tuple[int, SheetRef]]:
    return {sh.name: (idx, sh) for idx, sh in enumerate(sheet_refs)}


def _apply_workbook_metadata(
    entries: Mapping[str, ZipEntry],
    by_name: Mapping[str, tuple[int, SheetRef]],
    manifest: XlsxPatchManifest,
    overrides: dict[str, bytes],
) -> int:
    wb_dirty = False
    wb_root = parse_xml_bytes(entries["xl/workbook.xml"].data)
    if manifest.calc_options.full_calc_on_load:
        set_full_calc_on_load(wb_root, enabled=True)
        wb_dirty = True

    print_areas_updated = 0
    for pa in manifest.print_areas:
        found = by_name.get(pa.sheet)
        if found is None:
            raise SheetNotFoundError(f"Worksheet not found for print_area: {pa.sheet!r}")
        idx, s_ref = found
        update_print_area(wb_root, sheet_index=idx, sheet_name=s_ref.name, range_ref=pa.range_ref)
        print_areas_updated += 1
        wb_dirty = True

    if wb_dirty:
        overrides["xl/workbook.xml"] = serialize_xml(wb_root)
    return print_areas_updated


def strip_calc_chain(
    entries: Mapping[str, ZipEntry],
    overrides: dict[str, bytes],
) -> frozenset[str]:
    """Drop stale xl/calcChain.xml and its Content_Types / workbook.rels references."""
    if _CALC_CHAIN_PART not in entries:
        return frozenset()

    if "[Content_Types].xml" in entries:
        ct_bytes = overrides.get("[Content_Types].xml", entries["[Content_Types].xml"].data)
        ct_root = parse_xml_bytes(ct_bytes)
        ct_changed = False
        for ov in list(ct_root.findall(f"{{{_CT_NS}}}Override")):
            if ov.get("PartName") == _CALC_CHAIN_OVERRIDE:
                ct_root.remove(ov)
                ct_changed = True
        if ct_changed:
            overrides["[Content_Types].xml"] = serialize_xml(ct_root)

    rels_path = "xl/_rels/workbook.xml.rels"
    if rels_path in entries:
        rels_bytes = overrides.get(rels_path, entries[rels_path].data)
        rels_root = parse_xml_bytes(rels_bytes)
        rels_changed = False
        for rel in list(rels_root.findall(f"{{{_REL_NS}}}Relationship")):
            rel_type = rel.get("Type") or ""
            rel_target = rel.get("Target") or ""
            if "calcChain" in rel_type or "calcChain" in rel_target:
                rels_root.remove(rel)
                rels_changed = True
        if rels_changed:
            overrides[rels_path] = serialize_xml(rels_root)

    return frozenset({_CALC_CHAIN_PART})


def apply_manifest_to_entries(
    entries: Mapping[str, ZipEntry],
    manifest: XlsxPatchManifest,
) -> PatchEntriesOutcome:
    """Apply cell writes, cache clears, and workbook metadata edits in memory."""
    sheet_refs = resolve_sheet_map(entries)
    by_name = _resolve_sheet_index_map(sheet_refs)
    overrides: dict[str, bytes] = {}
    parsed_sheets: dict[str, etree._Element] = {}

    def get_ws_root(sheet_name: str) -> etree._Element:
        found = by_name.get(sheet_name)
        if found is None:
            raise SheetNotFoundError(f"Worksheet not found in workbook: {sheet_name!r}")
        _, s_ref = found
        if s_ref.xml_path not in parsed_sheets:
            parsed_sheets[s_ref.xml_path] = parse_xml_bytes(entries[s_ref.xml_path].data)
        return parsed_sheets[s_ref.xml_path]

    cells_written = 0
    for w_spec in manifest.writes:
        ws_root = get_ws_root(w_spec.sheet)
        sd = ws_root.find(f"{SML}sheetData")
        if sd is None:
            sd = etree.SubElement(ws_root, f"{SML}sheetData")
        apply_cell_write(sd, w_spec)
        cells_written += 1

    for sh_name in manifest.calc_options.clear_formula_cache_sheets:
        clear_formula_caches(get_ws_root(sh_name))

    for xml_path, ws_root in parsed_sheets.items():
        overrides[xml_path] = serialize_xml(ws_root)

    print_areas_updated = _apply_workbook_metadata(entries, by_name, manifest, overrides)
    dropped = strip_calc_chain(entries, overrides) if cells_written > 0 else frozenset()

    return PatchEntriesOutcome(
        overrides=overrides,
        cells_written=cells_written,
        print_areas_updated=print_areas_updated,
        dropped=dropped,
    )
