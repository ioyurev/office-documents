"""Structural OOXML table operations: delete table/row, merge rows, and replace cell text."""

from __future__ import annotations

import copy
from dataclasses import dataclass
from typing import TYPE_CHECKING

from lxml import etree

from docx_lib.constants import M, W
from docx_lib.markup import build_base_rpr, make_run, parse_markup
from docx_lib.models import AnchorMatchError, DocxPatchError, PatchOp

if TYPE_CHECKING:
    from docx_lib.models import TableOpSpec


@dataclass(frozen=True)
class TableOpOutcome:
    """Structural counters returned by a table operation."""

    tables_deleted: int = 0
    inserted_paragraphs: int = 0
    deleted_paragraphs: int = 0
    omath_removed: int = 0
    ole_objects_removed: int = 0
    drawings_removed: int = 0
    summary: str = ""


def _resolve_table(doc_root: etree._Element, table_index: int, edit_id: str) -> etree._Element:
    tables = list(doc_root.iter(f"{W}tbl"))
    tbl = next((el for idx, el in enumerate(tables) if idx == table_index), None)
    if tbl is None:
        raise AnchorMatchError(f"Edit {edit_id}: table_index={table_index} not found.")
    return tbl


def _resolve_row(tbl: etree._Element, row_index: int, edit_id: str) -> etree._Element:
    rows = tbl.findall(f"{W}tr")
    row = next((el for idx, el in enumerate(rows) if idx == row_index), None)
    if row is None:
        raise AnchorMatchError(f"Edit {edit_id}: row_index={row_index} out of range.")
    return row


def _resolve_cell(row: etree._Element, col_index: int, edit_id: str) -> etree._Element:
    cells = row.findall(f"{W}tc")
    cell = next((el for idx, el in enumerate(cells) if idx == col_index), None)
    if cell is None:
        raise AnchorMatchError(f"Edit {edit_id}: col_index={col_index} out of range.")
    return cell


def _count_subtree_removed(el: etree._Element) -> tuple[int, int, int, int]:
    return (
        len(list(el.iter(f"{W}p"))),
        len(list(el.iter(f"{M}oMath"))),
        len(list(el.iter(f"{W}object"))),
        len(list(el.iter(f"{W}drawing"))),
    )


def _delete_table(doc_root: etree._Element, spec: TableOpSpec, edit_id: str) -> TableOpOutcome:
    tbl = _resolve_table(doc_root, spec.table_index, edit_id)
    parent = tbl.getparent()
    if parent is None:
        raise DocxPatchError(f"Edit {edit_id}: target table has no parent element.")
    paras_rm, omath_rm, ole_rm, draw_rm = _count_subtree_removed(tbl)  # noqa: PU001 -- internal counter tuple
    parent.remove(tbl)
    return TableOpOutcome(
        tables_deleted=1,
        deleted_paragraphs=paras_rm,
        omath_removed=omath_rm,
        ole_objects_removed=ole_rm,
        drawings_removed=draw_rm,
        summary=f"deleted tbl#{spec.table_index}",
    )


def _delete_table_row(doc_root: etree._Element, spec: TableOpSpec, edit_id: str) -> TableOpOutcome:
    if spec.row_index is None:
        raise ValueError(f"Edit {edit_id}: delete_table_row requires 'row_index'.")
    tbl = _resolve_table(doc_root, spec.table_index, edit_id)
    row = _resolve_row(tbl, spec.row_index, edit_id)
    paras_rm, omath_rm, ole_rm, draw_rm = _count_subtree_removed(row)  # noqa: PU001 -- internal counter tuple
    tbl.remove(row)
    return TableOpOutcome(
        deleted_paragraphs=paras_rm,
        omath_removed=omath_rm,
        ole_objects_removed=ole_rm,
        drawings_removed=draw_rm,
        summary=f"deleted tbl#{spec.table_index} row#{spec.row_index}",
    )


def _replace_cell_paragraphs(tc: etree._Element, markups: tuple[str, ...]) -> tuple[int, int]:
    existing_ps = tc.findall(f"{W}p")
    template_p = next(iter(existing_ps), None)
    base_rpr = build_base_rpr(template_p) if template_p is not None else etree.Element(f"{W}rPr")
    template_ppr = template_p.find(f"{W}pPr") if template_p is not None else None

    for old_p in existing_ps:
        tc.remove(old_p)
    for m_str in markups:
        new_p = etree.Element(f"{W}p")
        if template_ppr is not None:
            new_p.append(copy.deepcopy(template_ppr))
        for seg in parse_markup(m_str):
            new_p.append(make_run(seg, base_rpr))
        tc.append(new_p)
    return len(markups), len(existing_ps)


def _merge_table_rows(doc_root: etree._Element, spec: TableOpSpec, edit_id: str) -> TableOpOutcome:
    if spec.row_index is None or spec.merge_row_index is None:
        raise ValueError(
            f"Edit {edit_id}: merge_table_rows requires 'row_index' and 'merge_row_index'."
        )
    if spec.row_index == spec.merge_row_index:
        raise ValueError(f"Edit {edit_id}: 'row_index' and 'merge_row_index' must differ.")
    tbl = _resolve_table(doc_root, spec.table_index, edit_id)
    keep_row = _resolve_row(tbl, spec.row_index, edit_id)
    drop_row = _resolve_row(tbl, spec.merge_row_index, edit_id)

    keep_cells = keep_row.findall(f"{W}tc")
    drop_cells = drop_row.findall(f"{W}tc")
    if len(keep_cells) != len(drop_cells):
        raise DocxPatchError(
            f"Edit {edit_id}: column count mismatch between rows "
            f"{spec.row_index} ({len(keep_cells)}) and {spec.merge_row_index} ({len(drop_cells)})."
        )

    inserted = 0
    deleted = 0
    for c_idx, (k_tc, d_tc) in enumerate(zip(keep_cells, drop_cells, strict=True)):
        if spec.right_markups and c_idx == len(keep_cells) - 1:
            added, removed = _replace_cell_paragraphs(k_tc, spec.right_markups)  # noqa: PU001 -- pair
            _, drop_omath, drop_ole, drop_draw = _count_subtree_removed(d_tc)  # noqa: PU001 -- tuple
            if drop_omath or drop_ole or drop_draw:
                raise DocxPatchError(
                    f"Edit {edit_id}: refused replacing cell with protected nodes."
                )
            inserted += added
            deleted += removed + len(d_tc.findall(f"{W}p"))
        else:
            for src_p in d_tc.findall(f"{W}p"):
                k_tc.append(copy.deepcopy(src_p))

    tbl.remove(drop_row)
    return TableOpOutcome(
        inserted_paragraphs=inserted,
        deleted_paragraphs=deleted,
        summary=f"merged tbl#{spec.table_index} rows {spec.row_index}+{spec.merge_row_index}",
    )


def _set_table_cell(doc_root: etree._Element, spec: TableOpSpec, edit_id: str) -> TableOpOutcome:
    if spec.row_index is None or spec.col_index is None or not spec.cell_markups:
        raise ValueError(
            f"Edit {edit_id}: set_table_cell requires 'row_index', 'col_index', and 'cell_markups'."
        )
    tbl = _resolve_table(doc_root, spec.table_index, edit_id)
    row = _resolve_row(tbl, spec.row_index, edit_id)
    tc = _resolve_cell(row, spec.col_index, edit_id)
    _, omath_rm, ole_rm, draw_rm = _count_subtree_removed(tc)  # noqa: PU001 -- internal tuple
    if omath_rm or ole_rm or draw_rm:
        raise DocxPatchError(f"Edit {edit_id}: target cell contains protected nodes.")
    added, removed = _replace_cell_paragraphs(tc, spec.cell_markups)  # noqa: PU001 -- pair
    return TableOpOutcome(
        inserted_paragraphs=added,
        deleted_paragraphs=removed,
        summary=f"updated tbl#{spec.table_index}[{spec.row_index},{spec.col_index}]",
    )


def apply_table_op(
    doc_root: etree._Element,
    op: PatchOp,
    spec: TableOpSpec | None,
    *,
    edit_id: str,
) -> TableOpOutcome:
    """Dispatch a structural table PatchOp against doc_root."""
    if spec is None:
        raise ValueError(f"Edit {edit_id}: op={op} requires 'table_op'.")
    if op is PatchOp.DELETE_TABLE:
        return _delete_table(doc_root, spec, edit_id)
    if op is PatchOp.DELETE_TABLE_ROW:
        return _delete_table_row(doc_root, spec, edit_id)
    if op is PatchOp.MERGE_TABLE_ROWS:
        return _merge_table_rows(doc_root, spec, edit_id)
    if op is PatchOp.SET_TABLE_CELL:
        return _set_table_cell(doc_root, spec, edit_id)
    raise ValueError(f"Edit {edit_id}: unsupported table op {op}.")
