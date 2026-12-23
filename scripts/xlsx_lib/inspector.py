"""Read-only OOXML inspector for .xlsx workbooks."""

from __future__ import annotations

from typing import TYPE_CHECKING

from ooxml_common.archive import ZipEntry, read_zip_entries
from ooxml_common.xml_utils import parse_xml_bytes

from xlsx_lib.coords import (
    EXCEL_ERROR_TOKENS,
    PKG_REL,
    REL,
    SML,
    X14,
    col_letters_to_index,
    split_cell_coord,
)
from xlsx_lib.models import (
    FormulaErrorInfo,
    SheetInfo,
    SheetRef,
    XlsxInspectReport,
    XlsxPatchError,
)

if TYPE_CHECKING:
    from collections.abc import Mapping
    from pathlib import Path

    from lxml import etree

_MAX_PREVIEW_ERRORS = 20


def resolve_sheet_map(entries: Mapping[str, ZipEntry]) -> tuple[SheetRef, ...]:
    """Resolve workbook sheets and their target XML archive paths."""
    wb_entry = entries.get("xl/workbook.xml")
    rels_entry = entries.get("xl/_rels/workbook.xml.rels")
    if wb_entry is None or rels_entry is None:
        raise XlsxPatchError("Archive is missing xl/workbook.xml or xl/_rels/workbook.xml.rels.")

    wb_root = parse_xml_bytes(wb_entry.data)
    rels_root = parse_xml_bytes(rels_entry.data)
    rid_to_target: dict[str, str] = {}
    for rel_el in rels_root.findall(f"{PKG_REL}Relationship"):
        rid = rel_el.get("Id")
        target = rel_el.get("Target")
        if rid and target:
            normalized = target.lstrip("/").replace("\\", "/")
            if not normalized.startswith("xl/"):
                normalized = f"xl/{normalized}"
            rid_to_target[rid] = normalized

    sheet_refs: list[SheetRef] = []
    for sheet_el in wb_root.iter(f"{SML}sheet"):
        name = sheet_el.get("name", "")
        sheet_id = sheet_el.get("sheetId", "")
        state = sheet_el.get("state", "visible")
        rid = sheet_el.get(f"{REL}id", "")
        xml_path = rid_to_target.get(rid)
        if xml_path is None:
            raise XlsxPatchError(f"Worksheet {name!r} references missing relationship {rid!r}.")
        sheet_refs.append(SheetRef(name=name, sheet_id=sheet_id, state=state, xml_path=xml_path))
    return tuple(sheet_refs)


def read_shared_strings(entries: Mapping[str, ZipEntry]) -> tuple[str, ...]:
    """Read xl/sharedStrings.xml into an ordered tuple of plain strings."""
    ss_entry = entries.get("xl/sharedStrings.xml")
    if ss_entry is None:
        return ()
    ss_root = parse_xml_bytes(ss_entry.data)
    return tuple(
        "".join(t_el.text or "" for t_el in si.iter(f"{SML}t"))
        for si in ss_root.findall(f"{SML}si")
    )


def extract_cell_text(cell_el: etree._Element, shared_strings: tuple[str, ...]) -> str | None:
    """Extract cell value text, resolving sharedStrings and inlineStr elements."""
    t_attr = cell_el.get("t")
    if t_attr == "inlineStr":
        is_el = cell_el.find(f"{SML}is")
        if is_el is None:
            return None
        return "".join(t_el.text or "" for t_el in is_el.iter(f"{SML}t"))
    v_el = cell_el.find(f"{SML}v")
    if v_el is None or v_el.text is None:
        return None
    if t_attr == "s":
        try:
            idx = int(v_el.text)
        except ValueError:
            return v_el.text
        if 0 <= idx < len(shared_strings):
            return next(val for pos, val in enumerate(shared_strings) if pos == idx)
    return v_el.text


def count_x14_validations(ws_root: etree._Element) -> int:
    """Count Microsoft x14:dataValidation extension elements in a worksheet."""
    return len(ws_root.findall(f".//{X14}dataValidation"))


def _is_error_token(text: str | None) -> bool:
    return text is not None and (text in EXCEL_ERROR_TOKENS or text.startswith("Err:"))


def scan_formula_errors(
    ws_root: etree._Element,
    sheet_name: str,
    shared_strings: tuple[str, ...],
) -> list[FormulaErrorInfo]:
    """Collect formula error cells from a parsed worksheet XML root."""
    errors: list[FormulaErrorInfo] = []
    for c_el in ws_root.iter(f"{SML}c"):
        ref = c_el.get("r", "")
        t_attr = c_el.get("t")
        if t_attr == "e":
            v_el = c_el.find(f"{SML}v")
            tok = v_el.text if v_el is not None and v_el.text is not None else "#ERROR"
            errors.append(FormulaErrorInfo(sheet=sheet_name, cell=ref, token=tok))
            continue
        text = extract_cell_text(c_el, shared_strings)
        if _is_error_token(text) and text is not None:
            errors.append(FormulaErrorInfo(sheet=sheet_name, cell=ref, token=text))
    return errors


def _extract_print_areas(wb_root: etree._Element) -> tuple[dict[str, str], dict[int, str]]:
    defined_names: dict[str, str] = {}
    print_areas: dict[int, str] = {}
    for dn in wb_root.iter(f"{SML}definedName"):
        name = dn.get("name", "")
        expr = dn.text or ""
        local_id = dn.get("localSheetId")
        key = f"{name}[local={local_id}]" if local_id is not None else name
        defined_names[key] = expr
        if name == "_xlnm.Print_Area" and local_id is not None and local_id.isdigit():
            print_areas[int(local_id)] = expr
    return defined_names, print_areas


def _inspect_single_sheet(
    sheet_ref: SheetRef,
    sheet_index: int,
    entries: Mapping[str, ZipEntry],
    shared_strings: tuple[str, ...],
    print_areas: Mapping[int, str],
) -> tuple[SheetInfo, list[FormulaErrorInfo]]:
    ws_entry = entries.get(sheet_ref.xml_path)
    if ws_entry is None:
        raise XlsxPatchError(
            f"Worksheet {sheet_ref.name!r} XML part missing: {sheet_ref.xml_path!r}"
        )
    ws_root = parse_xml_bytes(ws_entry.data)
    max_row = 0
    max_col = 0
    formula_count = 0
    for c_el in ws_root.iter(f"{SML}c"):
        ref = c_el.get("r")
        if ref:
            coord = split_cell_coord(ref)
            max_row = max(max_row, coord.row)
            max_col = max(max_col, col_letters_to_index(coord.col))
        if c_el.find(f"{SML}f") is not None:
            formula_count += 1

    errors = scan_formula_errors(ws_root, sheet_ref.name, shared_strings)
    std_dv_count = len(ws_root.findall(f"./{SML}dataValidations/{SML}dataValidation"))
    x14_dv_count = count_x14_validations(ws_root)
    ext_lst_count = len(ws_root.findall(f"{SML}extLst"))
    merged_count = len(ws_root.findall(f".//{SML}mergeCell"))
    info = SheetInfo(
        name=sheet_ref.name,
        sheet_id=sheet_ref.sheet_id,
        state=sheet_ref.state,
        xml_path=sheet_ref.xml_path,
        max_row=max_row,
        max_col=max_col,
        formula_count=formula_count,
        formula_error_count=len(errors),
        std_validation_count=std_dv_count,
        x14_validation_count=x14_dv_count,
        ext_lst_count=ext_lst_count,
        merged_cell_count=merged_count,
        print_area=print_areas.get(sheet_index),
    )
    return info, errors


def inspect_xlsx_entries(
    entries: Mapping[str, ZipEntry],
    *,
    target: str,
    size_bytes: int,
) -> XlsxInspectReport:
    """Inspect in-memory .xlsx archive entries and return a structured report."""
    wb_entry = entries.get("xl/workbook.xml")
    if wb_entry is None:
        raise XlsxPatchError("Archive is missing xl/workbook.xml.")
    wb_root = parse_xml_bytes(wb_entry.data)
    defined_names, print_areas = _extract_print_areas(wb_root)  # noqa: PU001 -- local internal helper pair
    calc_pr_el = wb_root.find(f"{SML}calcPr")
    calc_pr_attrs = dict(calc_pr_el.attrib) if calc_pr_el is not None else {}

    shared_strings = read_shared_strings(entries)
    sheet_refs = resolve_sheet_map(entries)
    sheets_out: list[SheetInfo] = []
    errors_out: list[FormulaErrorInfo] = []
    for idx, s_ref in enumerate(sheet_refs):
        s_info, s_errors = _inspect_single_sheet(  # noqa: PU001 -- local internal helper pair
            s_ref, idx, entries, shared_strings, print_areas
        )
        sheets_out.append(s_info)
        errors_out.extend(s_errors)

    names = list(entries)
    printer_settings = tuple(sorted(n for n in names if "printersettings" in n.lower()))
    total_x14 = sum(s.x14_validation_count for s in sheets_out)
    return XlsxInspectReport(
        target=target,
        size_bytes=size_bytes,
        sheets=tuple(sheets_out),
        defined_names=defined_names,
        calc_pr_attrs=calc_pr_attrs,
        printer_settings=printer_settings,
        formula_errors=tuple(errors_out),
        has_vba=any(n.lower().endswith("vbaproject.bin") for n in names),
        has_pivot_tables=any(n.startswith("xl/pivotTables/") for n in names),
        has_charts=any(n.startswith("xl/charts/") for n in names),
        has_external_links=any(n.startswith("xl/externalLinks/") for n in names),
        total_x14_validations=total_x14,
    )


def inspect_xlsx_file(target_xlsx: Path) -> XlsxInspectReport:
    """Read an .xlsx archive on disk in read-only mode and build an XlsxInspectReport."""
    if not target_xlsx.is_file():
        raise FileNotFoundError(f"Target .xlsx not found: {target_xlsx}")
    entries = read_zip_entries(target_xlsx)
    return inspect_xlsx_entries(
        entries,
        target=str(target_xlsx),
        size_bytes=target_xlsx.stat().st_size,
    )


def render_inspect_markdown(report: XlsxInspectReport) -> str:
    """Format an XlsxInspectReport as human-readable Markdown."""
    lines = [
        "# XLSX INSPECT REPORT",
        "",
        f"Target: {report.target}",
        f"Size (bytes): {report.size_bytes}",
        (
            f"Features: vba={report.has_vba}, pivot_tables={report.has_pivot_tables}, "
            f"charts={report.has_charts}, external_links={report.has_external_links}, "
            f"printer_settings={len(report.printer_settings)}, "
            f"total_x14_validations={report.total_x14_validations}"
        ),
        f"calcPr: {report.calc_pr_attrs or 'none'}",
        "",
        f"## Sheets ({len(report.sheets)})",
    ]
    lines.extend(
        f"- {sh.name!r} (id={sh.sheet_id}, state={sh.state}, path={sh.xml_path}): "
        f"{sh.max_row}x{sh.max_col}, formulas={sh.formula_count}, "
        f"errors={sh.formula_error_count}, std_dv={sh.std_validation_count}, "
        f"x14_dv={sh.x14_validation_count}, extLst={sh.ext_lst_count}, "
        f"merged={sh.merged_cell_count}, print_area={sh.print_area or 'none'}"
        for sh in report.sheets
    )
    lines.extend(["", f"## Defined Names ({len(report.defined_names)})"])
    lines.extend(f"- {k}: {v}" for k, v in sorted(report.defined_names.items()))
    lines.extend(["", f"## Formula Errors ({len(report.formula_errors)})"])
    lines.extend(
        f"- {err.sheet}!{err.cell}: {err.token}"
        for err in report.formula_errors[:_MAX_PREVIEW_ERRORS]
    )
    if len(report.formula_errors) > _MAX_PREVIEW_ERRORS:
        lines.append(f"- ... ({len(report.formula_errors) - _MAX_PREVIEW_ERRORS} more)")
    return "\n".join(lines)
