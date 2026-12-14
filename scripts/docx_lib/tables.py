"""OOXML Word table builder, cell layout, and paragraph-to-table replacement."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

from lxml import etree

from docx_lib.constants import DEFAULT_TABLE_WIDTH_DXA, XML_SPACE, R, W
from docx_lib.markup import has_drawing_nodes as _has_drawing_nodes
from docx_lib.markup import has_non_drawing_protected_nodes as _has_non_drawing_protected_nodes
from docx_lib.markup import parse_markup
from docx_lib.models import (
    DocxPatchError,
    ProtectedNodeError,
    TableBorderStyle,
    TableCellSpec,
    TableSpec,
    TableVMerge,
)

if TYPE_CHECKING:
    from docx_lib.models import RunSegment


@dataclass(frozen=True)
class TableBuildOutcome:
    """Result of building or replacing an OOXML table element."""

    table: etree._Element
    created_paragraphs: int
    removed_rids: tuple[str, ...] = ()
    drawings_removed: int = 0


def detect_printable_width_dxa(doc_root: etree._Element) -> int:
    """Compute printable body width in dxa from section page size and margins."""
    sect = doc_root.find(f".//{W}sectPr")
    if sect is None:
        return DEFAULT_TABLE_WIDTH_DXA
    pg_sz = sect.find(f"{W}pgSz")
    pg_mar = sect.find(f"{W}pgMar")
    if pg_sz is None or pg_mar is None:
        return DEFAULT_TABLE_WIDTH_DXA
    w_str = pg_sz.get(f"{W}w", "")
    l_str = pg_mar.get(f"{W}left", "")
    r_str = pg_mar.get(f"{W}right", "")
    if w_str.isdigit() and l_str.isdigit() and r_str.isdigit():
        width = int(w_str) - int(l_str) - int(r_str)
        if width > 0:
            return width
    return DEFAULT_TABLE_WIDTH_DXA


def _resolve_col_widths(
    ncols: int,
    requested: tuple[int, ...],
    printable_width: int,
) -> tuple[int, ...]:
    if requested:
        return requested
    base = printable_width // ncols
    rem = printable_width % ncols
    return tuple(base + (1 if idx < rem else 0) for idx in range(ncols))


def _make_table_run(
    seg: RunSegment,
    *,
    font_name: str,
    sz_hp: str,
    cell_bold: bool,
) -> etree._Element:
    run = etree.Element(f"{W}r")
    rpr = etree.SubElement(run, f"{W}rPr")
    rf = etree.SubElement(rpr, f"{W}rFonts")
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rf.set(f"{W}{attr}", font_name)
    if cell_bold or seg.bold:
        etree.SubElement(rpr, f"{W}b")
        etree.SubElement(rpr, f"{W}bCs")
    if seg.italic:
        etree.SubElement(rpr, f"{W}i")
        etree.SubElement(rpr, f"{W}iCs")
    sz = etree.SubElement(rpr, f"{W}sz")
    sz.set(f"{W}val", sz_hp)
    sz_cs = etree.SubElement(rpr, f"{W}szCs")
    sz_cs.set(f"{W}val", sz_hp)
    if seg.vert_align is not None:
        va = etree.SubElement(rpr, f"{W}vertAlign")
        va.set(f"{W}val", seg.vert_align)
    t_el = etree.SubElement(run, f"{W}t")
    t_el.set(XML_SPACE, "preserve")
    t_el.text = seg.text
    return run


def _make_table_cell(
    cell: TableCellSpec,
    *,
    width_dxa: int,
    font_name: str,
    sz_hp: str,
) -> etree._Element:
    tc = etree.Element(f"{W}tc")
    tc_pr = etree.SubElement(tc, f"{W}tcPr")
    tc_w = etree.SubElement(tc_pr, f"{W}tcW")
    tc_w.set(f"{W}w", str(width_dxa))
    tc_w.set(f"{W}type", "dxa")
    if cell.col_span > 1:
        gs = etree.SubElement(tc_pr, f"{W}gridSpan")
        gs.set(f"{W}val", str(cell.col_span))
    if cell.v_merge is not None:
        vm = etree.SubElement(tc_pr, f"{W}vMerge")
        if cell.v_merge is TableVMerge.RESTART:
            vm.set(f"{W}val", "restart")
    va = etree.SubElement(tc_pr, f"{W}vAlign")
    va.set(f"{W}val", "center")

    p = etree.SubElement(tc, f"{W}p")
    ppr = etree.SubElement(p, f"{W}pPr")
    sp = etree.SubElement(ppr, f"{W}spacing")
    sp.set(f"{W}before", "0")
    sp.set(f"{W}after", "0")
    sp.set(f"{W}line", "240")
    sp.set(f"{W}lineRule", "auto")
    jc = etree.SubElement(ppr, f"{W}jc")
    jc.set(f"{W}val", cell.align.value)

    for seg in parse_markup(cell.markup):
        p.append(
            _make_table_run(
                seg,
                font_name=font_name,
                sz_hp=sz_hp,
                cell_bold=cell.bold,
            )
        )
    return tc


def _apply_table_borders(
    tbl_pr: etree._Element,
    borders_style: TableBorderStyle,
) -> None:
    borders = etree.SubElement(tbl_pr, f"{W}tblBorders")
    if borders_style is TableBorderStyle.GRID:
        border_cfg = {
            "top": ("single", "4"),
            "left": ("single", "4"),
            "bottom": ("single", "4"),
            "right": ("single", "4"),
            "insideH": ("single", "4"),
            "insideV": ("single", "4"),
        }
    else:
        border_cfg = {
            "top": ("single", "6"),
            "left": ("none", "0"),
            "bottom": ("single", "6"),
            "right": ("none", "0"),
            "insideH": ("single", "4"),
            "insideV": ("none", "0"),
        }
    for b_name, (b_val, b_sz) in border_cfg.items():
        b_el = etree.SubElement(borders, f"{W}{b_name}")
        b_el.set(f"{W}val", b_val)
        b_el.set(f"{W}sz", b_sz)
        b_el.set(f"{W}space", "0")
        b_el.set(f"{W}color", "auto")


def _build_table_element(
    table: TableSpec,
    *,
    printable_width: int,
) -> TableBuildOutcome:
    first_row = next(iter(table.headers), None)
    if first_row is None:
        first_row = next(iter(table.rows), None)
    if first_row is None:
        raise ValueError("Table must contain at least one header or data row.")
    ncols = sum(c.col_span for c in first_row)
    col_widths = _resolve_col_widths(ncols, table.col_widths_dxa, printable_width)
    sz_hp = str(round(table.font_size_pt * 2))

    tbl = etree.Element(f"{W}tbl")
    tbl_pr = etree.SubElement(tbl, f"{W}tblPr")
    tbl_w = etree.SubElement(tbl_pr, f"{W}tblW")
    tbl_w.set(f"{W}w", str(sum(col_widths)))
    tbl_w.set(f"{W}type", "dxa")

    jc = etree.SubElement(tbl_pr, f"{W}jc")
    jc.set(f"{W}val", "center")

    _apply_table_borders(tbl_pr, table.borders)

    layout = etree.SubElement(tbl_pr, f"{W}tblLayout")
    layout.set(f"{W}type", "fixed")

    cell_mar = etree.SubElement(tbl_pr, f"{W}tblCellMar")
    for side, val in (
        ("top", "60"),
        ("left", "100"),
        ("bottom", "60"),
        ("right", "100"),
    ):
        m_el = etree.SubElement(cell_mar, f"{W}{side}")
        m_el.set(f"{W}w", val)
        m_el.set(f"{W}type", "dxa")

    grid = etree.SubElement(tbl, f"{W}tblGrid")
    for w_dxa in col_widths:
        gc = etree.SubElement(grid, f"{W}gridCol")
        gc.set(f"{W}w", str(w_dxa))

    created_paras = 0
    for is_header, row_group in ((True, table.headers), (False, table.rows)):
        for row_cells in row_group:
            tr = etree.SubElement(tbl, f"{W}tr")
            tr_pr = etree.SubElement(tr, f"{W}trPr")
            etree.SubElement(tr_pr, f"{W}cantSplit")
            if is_header:
                etree.SubElement(tr_pr, f"{W}tblHeader")
            col_cursor = 0
            for cell in row_cells:
                span_w = sum(col_widths[col_cursor : col_cursor + cell.col_span])
                col_cursor += cell.col_span
                tr.append(
                    _make_table_cell(
                        cell,
                        width_dxa=span_w,
                        font_name=table.font_name,
                        sz_hp=sz_hp,
                    )
                )
                created_paras += 1

    return TableBuildOutcome(table=tbl, created_paragraphs=created_paras)


def _build_table_note_paragraph(table: TableSpec) -> etree._Element:
    if table.note is None:
        raise ValueError("Table note cannot be None when building note paragraph.")
    sz_hp = str(round(table.font_size_pt * 2))
    p = etree.Element(f"{W}p")
    ppr = etree.SubElement(p, f"{W}pPr")
    sp = etree.SubElement(ppr, f"{W}spacing")
    sp.set(f"{W}before", "80")
    sp.set(f"{W}after", "120")
    sp.set(f"{W}line", "240")
    sp.set(f"{W}lineRule", "auto")
    for seg in parse_markup(table.note):
        p.append(
            _make_table_run(
                seg,
                font_name=table.font_name,
                sz_hp=sz_hp,
                cell_bold=False,
            )
        )
    return p


def insert_table_after(
    anchor_p: etree._Element,
    table: TableSpec,
    *,
    printable_width: int,
) -> TableBuildOutcome:
    """Insert a newly built table (and optional note) immediately after anchor_p."""
    parent = anchor_p.getparent()
    if parent is None:
        raise DocxPatchError("Anchor paragraph has no parent element.")
    built = _build_table_element(table, printable_width=printable_width)
    created_paras = built.created_paragraphs
    insert_idx = list(parent).index(anchor_p) + 1
    parent.insert(insert_idx, built.table)
    if table.note is not None:
        parent.insert(insert_idx + 1, _build_table_note_paragraph(table))
        created_paras += 1
    return TableBuildOutcome(table=built.table, created_paragraphs=created_paras)


def replace_paragraph_with_table(
    target_p: etree._Element,
    table: TableSpec,
    *,
    printable_width: int,
    allow_drawing_replacement: bool,
) -> TableBuildOutcome:
    """Replace target_p in place with a built table (and optional note)."""
    if _has_non_drawing_protected_nodes(target_p):
        raise ProtectedNodeError("Refusing to replace paragraph containing oMath or OLE object.")
    if _has_drawing_nodes(target_p) and not allow_drawing_replacement:
        raise ProtectedNodeError(
            "Refusing to replace paragraph containing drawing/pict without "
            "allow_drawing_replacement=True."
        )
    parent = target_p.getparent()
    if parent is None:
        raise DocxPatchError("Target paragraph has no parent element.")

    removed_rids: list[str] = []
    for hl in target_p.findall(f"{W}hyperlink"):
        rid = hl.get(f"{R}id")
        if rid:
            removed_rids.append(rid)

    drawings_cnt = len(target_p.findall(f".//{W}drawing"))
    built = _build_table_element(table, printable_width=printable_width)
    created_paras = built.created_paragraphs
    insert_idx = list(parent).index(target_p)
    parent.remove(target_p)
    parent.insert(insert_idx, built.table)
    if table.note is not None:
        parent.insert(insert_idx + 1, _build_table_note_paragraph(table))
        created_paras += 1
    return TableBuildOutcome(
        table=built.table,
        created_paragraphs=created_paras,
        removed_rids=tuple(removed_rids),
        drawings_removed=drawings_cnt,
    )
