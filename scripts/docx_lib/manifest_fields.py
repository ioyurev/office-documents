"""Field-level deserializers for table, paragraph format, and style specs."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

from docx_lib.constants import VALID_TAB_STOP_VALS
from docx_lib.fields import DocumentCleanupSpec
from docx_lib.markup import parse_markup
from docx_lib.models import (
    ParagraphFormatSpec,
    StyleNormalizationSpec,
    TableBorderStyle,
    TableCellAlign,
    TableCellSpec,
    TableSpec,
    TableVMerge,
    TabStopSpec,
)

if TYPE_CHECKING:
    from collections.abc import Sequence


@dataclass(frozen=True)
class _TableStyleAttrs:
    borders: TableBorderStyle
    font_name: str
    font_size_pt: float
    note: str | None


def parse_table_cell(
    raw_cell: object,
    *,
    edit_id: str,
    cell_ref: str,
    default_bold: bool,
) -> TableCellSpec:
    """Validate and deserialize a single table cell specification."""
    if isinstance(raw_cell, str):
        parse_markup(raw_cell)
        return TableCellSpec(markup=raw_cell, bold=default_bold)
    if not isinstance(raw_cell, dict):
        raise TypeError(f"Edit {edit_id}: table {cell_ref} must be string or object.")
    markup = raw_cell.get("markup")
    if not isinstance(markup, str):
        raise TypeError(f"Edit {edit_id}: table {cell_ref} requires string 'markup'.")
    parse_markup(markup)
    align_raw = str(raw_cell.get("align", TableCellAlign.CENTER))
    try:
        align = TableCellAlign(align_raw)
    except ValueError as exc:
        valid = ", ".join(m.value for m in TableCellAlign)
        raise ValueError(
            f"Edit {edit_id}: invalid cell align {align_raw!r}; expected one of [{valid}]."
        ) from exc
    vm_raw = raw_cell.get("v_merge")
    v_merge = TableVMerge(str(vm_raw)) if vm_raw is not None else None
    cs_raw = raw_cell.get("col_span", 1)
    if not isinstance(cs_raw, int) or isinstance(cs_raw, bool) or cs_raw < 1:
        raise ValueError(f"Edit {edit_id}: 'col_span' must be a positive integer.")
    return TableCellSpec(
        markup=markup,
        bold=bool(raw_cell.get("bold", default_bold)),
        align=align,
        v_merge=v_merge,
        col_span=cs_raw,
    )


def _parse_table_rows_group(
    raw_inputs: Sequence[object],
    *,
    edit_id: str,
    row_kind: str,
    default_bold: bool,
) -> tuple[tuple[TableCellSpec, ...], ...]:
    rows_out: list[tuple[TableCellSpec, ...]] = []
    for r_idx, row in enumerate(raw_inputs):
        if not isinstance(row, list) or not row:
            raise ValueError(f"Edit {edit_id}: table {row_kind}[{r_idx}] must be a non-empty list.")
        rows_out.append(
            tuple(
                parse_table_cell(
                    c,
                    edit_id=edit_id,
                    cell_ref=f"{row_kind}[{r_idx}][{c_idx}]",
                    default_bold=default_bold,
                )
                for c_idx, c in enumerate(row)
            )
        )
    return tuple(rows_out)


def _validate_table_column_counts(
    all_rows: Sequence[tuple[TableCellSpec, ...]],
    *,
    edit_id: str,
) -> int:
    first_row = next(iter(all_rows))
    expected_ncols = sum(c.col_span for c in first_row)
    for r_idx, row_tuple in enumerate(all_rows):
        row_cols = sum(c.col_span for c in row_tuple)
        if row_cols != expected_ncols:
            raise ValueError(
                f"Edit {edit_id}: inconsistent column count in table row #{r_idx}: "
                f"expected {expected_ncols}, got {row_cols}."
            )
    return expected_ncols


def _parse_col_widths(
    widths_raw: object,
    *,
    edit_id: str,
    expected_ncols: int,
) -> tuple[int, ...]:
    if not isinstance(widths_raw, list):
        raise TypeError(f"Edit {edit_id}: 'col_widths_dxa' must be a list.")
    col_widths: list[int] = []
    for w_item in widths_raw:
        if not isinstance(w_item, int) or isinstance(w_item, bool) or w_item <= 0:
            raise ValueError(f"Edit {edit_id}: 'col_widths_dxa' entries must be positive integers.")
        col_widths.append(w_item)
    if col_widths and len(col_widths) != expected_ncols:
        raise ValueError(
            f"Edit {edit_id}: 'col_widths_dxa' length ({len(col_widths)}) "
            f"must match column count ({expected_ncols})."
        )
    return tuple(col_widths)


def _parse_table_style_attrs(
    raw_tbl: dict[str, object],
    *,
    edit_id: str,
) -> _TableStyleAttrs:
    borders = TableBorderStyle(str(raw_tbl.get("borders", TableBorderStyle.GRID)))
    font_name = str(raw_tbl.get("font_name", "Times New Roman")).strip()
    if not font_name:
        raise ValueError(f"Edit {edit_id}: 'font_name' cannot be empty.")
    font_size_raw = raw_tbl.get("font_size_pt", 12.0)
    if (
        not isinstance(font_size_raw, (int, float))
        or isinstance(font_size_raw, bool)
        or font_size_raw <= 0
    ):
        raise ValueError(f"Edit {edit_id}: 'font_size_pt' must be positive.")

    note_raw = raw_tbl.get("note")
    note: str | None = None
    if note_raw is not None:
        if not isinstance(note_raw, str):
            raise TypeError(f"Edit {edit_id}: 'table.note' must be a string.")
        parse_markup(note_raw)
        note = note_raw
    return _TableStyleAttrs(
        borders=borders,
        font_name=font_name,
        font_size_pt=float(font_size_raw),
        note=note,
    )


def parse_table_spec(raw_tbl: object, *, edit_id: str) -> TableSpec:
    """Validate and deserialize a TableSpec dictionary."""
    if not isinstance(raw_tbl, dict):
        raise TypeError(f"Edit {edit_id}: 'table' must be a JSON object.")

    raw_headers = raw_tbl.get("headers", [])
    if not isinstance(raw_headers, list):
        raise TypeError(f"Edit {edit_id}: 'table.headers' must be a list.")
    first_hdr = next(iter(raw_headers), None)
    header_inputs: list[object] = (
        [raw_headers] if first_hdr is not None and not isinstance(first_hdr, list) else raw_headers
    )
    header_rows = _parse_table_rows_group(
        header_inputs, edit_id=edit_id, row_kind="headers", default_bold=True
    )

    raw_rows = raw_tbl.get("rows", [])
    if not isinstance(raw_rows, list):
        raise TypeError(f"Edit {edit_id}: 'table.rows' must be a list.")
    data_rows = _parse_table_rows_group(
        raw_rows, edit_id=edit_id, row_kind="rows", default_bold=False
    )

    all_rows = header_rows + data_rows
    if not all_rows:
        raise ValueError(f"Edit {edit_id}: table must contain at least one header or data row.")

    expected_ncols = _validate_table_column_counts(all_rows, edit_id=edit_id)
    col_widths = _parse_col_widths(
        raw_tbl.get("col_widths_dxa", []),
        edit_id=edit_id,
        expected_ncols=expected_ncols,
    )
    attrs = _parse_table_style_attrs(raw_tbl, edit_id=edit_id)
    return TableSpec(
        headers=header_rows,
        rows=data_rows,
        col_widths_dxa=col_widths,
        borders=attrs.borders,
        font_name=attrs.font_name,
        font_size_pt=attrs.font_size_pt,
        note=attrs.note,
    )


def _opt_int_field(raw_fmt: dict[str, object], key: str, *, edit_id: str) -> int | None:
    val = raw_fmt.get(key)
    if val is None:
        return None
    if not isinstance(val, int) or isinstance(val, bool):
        raise TypeError(f"Edit {edit_id}: p_format.{key} must be an integer.")
    return val


def _opt_bool_field(raw_fmt: dict[str, object], key: str, *, edit_id: str) -> bool | None:
    val = raw_fmt.get(key)
    if val is None:
        return None
    if not isinstance(val, bool):
        raise TypeError(f"Edit {edit_id}: p_format.{key} must be a boolean.")
    return val


def _opt_str_field(raw_fmt: dict[str, object], key: str, *, edit_id: str) -> str | None:
    val = raw_fmt.get(key)
    if val is None:
        return None
    if not isinstance(val, str):
        raise TypeError(f"Edit {edit_id}: p_format.{key} must be a string.")
    return val


def _parse_tab_stops(raw_tabs: object, *, edit_id: str) -> tuple[TabStopSpec, ...]:
    if raw_tabs is None:
        return ()
    if not isinstance(raw_tabs, list):
        raise TypeError(f"Edit {edit_id}: p_format.tab_stops must be a list.")
    tab_stops_list: list[TabStopSpec] = []
    for ts_idx, ts_item in enumerate(raw_tabs):
        if not isinstance(ts_item, dict):
            raise TypeError(f"Edit {edit_id}: p_format.tab_stops[{ts_idx}] must be an object.")
        ts_val = str(ts_item.get("val", "")).strip()
        if ts_val not in VALID_TAB_STOP_VALS:
            raise ValueError(f"Edit {edit_id}: unsupported tab_stop val {ts_val!r}.")
        ts_pos = ts_item.get("pos_dxa")
        if not isinstance(ts_pos, int) or isinstance(ts_pos, bool) or ts_pos < 0:
            raise ValueError(f"Edit {edit_id}: tab_stop pos_dxa must be a non-negative integer.")
        tab_stops_list.append(TabStopSpec(val=ts_val, pos_dxa=ts_pos))
    return tuple(tab_stops_list)


def parse_p_format(raw_fmt: object, *, edit_id: str) -> ParagraphFormatSpec:
    """Validate and deserialize a ParagraphFormatSpec dictionary."""
    if not isinstance(raw_fmt, dict):
        raise TypeError(f"Edit {edit_id}: 'p_format' must be a JSON object.")
    align_val = raw_fmt.get("align")
    if align_val is not None and str(align_val) not in (
        "left",
        "center",
        "right",
        "both",
    ):
        raise ValueError(
            f"Edit {edit_id}: invalid p_format.align {align_val!r}; "
            "expected left, center, right, or both."
        )
    sz_raw = raw_fmt.get("font_size_pt")
    sz_pt: float | None = None
    if sz_raw is not None:
        if not isinstance(sz_raw, (int, float)) or isinstance(sz_raw, bool) or sz_raw <= 0:
            raise ValueError(f"Edit {edit_id}: 'font_size_pt' must be a positive number.")
        sz_pt = float(sz_raw)

    raw_style = raw_fmt.get("style")
    return ParagraphFormatSpec(
        style=str(raw_style) if raw_style is not None else None,
        align=str(align_val) if align_val is not None else None,
        first_line_dxa=_opt_int_field(raw_fmt, "first_line_dxa", edit_id=edit_id),
        left_dxa=_opt_int_field(raw_fmt, "left_dxa", edit_id=edit_id),
        hanging_dxa=_opt_int_field(raw_fmt, "hanging_dxa", edit_id=edit_id),
        space_before_dxa=_opt_int_field(raw_fmt, "space_before_dxa", edit_id=edit_id),
        space_after_dxa=_opt_int_field(raw_fmt, "space_after_dxa", edit_id=edit_id),
        line_dxa=_opt_int_field(raw_fmt, "line_dxa", edit_id=edit_id),
        clear_run_bold=bool(raw_fmt.get("clear_run_bold", False)),
        clear_run_italic=bool(raw_fmt.get("clear_run_italic", False)),
        font_size_pt=sz_pt,
        clear_num_pr=bool(raw_fmt.get("clear_num_pr", False)),
        clear_direct_ppr=bool(raw_fmt.get("clear_direct_ppr", False)),
        set_bold=_opt_bool_field(raw_fmt, "set_bold", edit_id=edit_id),
        set_italic=_opt_bool_field(raw_fmt, "set_italic", edit_id=edit_id),
        keep_next=bool(raw_fmt.get("keep_next", False)),
        keep_lines=bool(raw_fmt.get("keep_lines", False)),
        clear_caps=bool(raw_fmt.get("clear_caps", False)),
        clear_tabs=bool(raw_fmt.get("clear_tabs", False)),
        tab_stops=_parse_tab_stops(raw_fmt.get("tab_stops"), edit_id=edit_id),
        display_name=_opt_str_field(raw_fmt, "display_name", edit_id=edit_id),
        based_on=_opt_str_field(raw_fmt, "based_on", edit_id=edit_id),
    )


def parse_style_normalization(raw_norm: object) -> StyleNormalizationSpec:
    """Validate and deserialize a StyleNormalizationSpec dictionary."""
    if not isinstance(raw_norm, dict):
        raise TypeError("'style_normalization' must be a JSON object.")
    overrides_raw = raw_norm.get("style_overrides", {})
    if not isinstance(overrides_raw, dict):
        raise TypeError("'style_normalization.style_overrides' must be a JSON object.")
    overrides: dict[str, ParagraphFormatSpec] = {
        str(sid_key): parse_p_format(fmt_obj, edit_id=f"style_overrides[{sid_key}]")
        for sid_key, fmt_obj in overrides_raw.items()
    }
    rename_raw = raw_norm.get("rename_styles", {})
    if not isinstance(rename_raw, dict):
        raise TypeError("'style_normalization.rename_styles' must be a JSON object.")
    rename_styles = {str(k): str(v) for k, v in rename_raw.items()}
    return StyleNormalizationSpec(
        font_name=str(raw_norm.get("font_name", "Times New Roman")).strip() or "Times New Roman",
        body_font_size_pt=float(raw_norm.get("body_font_size_pt", 12.0)),
        body_line_dxa=int(raw_norm.get("body_line_dxa", 360)),
        body_space_before_dxa=int(raw_norm.get("body_space_before_dxa", 0)),
        body_space_after_dxa=int(raw_norm.get("body_space_after_dxa", 0)),
        body_first_line_dxa=int(raw_norm.get("body_first_line_dxa", 709)),
        body_align=str(raw_norm.get("body_align", "both")),
        table_font_size_pt=float(raw_norm.get("table_font_size_pt", 10.0)),
        table_line_dxa=int(raw_norm.get("table_line_dxa", 240)),
        style_overrides=overrides,
        rename_styles=rename_styles,
        clear_direct_color=bool(raw_norm.get("clear_direct_color", False)),
        clear_direct_highlight=bool(raw_norm.get("clear_direct_highlight", False)),
        clear_direct_shading=bool(raw_norm.get("clear_direct_shading", False)),
        use_style_inheritance=bool(raw_norm.get("use_style_inheritance", False)),
        strip_non_math_rfonts=bool(raw_norm.get("strip_non_math_rfonts", False)),
        remove_empty_paragraphs=bool(raw_norm.get("remove_empty_paragraphs", False)),
        keep_tables_together=bool(raw_norm.get("keep_tables_together", False)),
    )


def parse_document_cleanup(raw_cleanup: object) -> DocumentCleanupSpec:
    """Validate and deserialize a DocumentCleanupSpec dictionary."""
    if not isinstance(raw_cleanup, dict):
        raise TypeError("'document_cleanup' must be a JSON object.")
    for key in ("clear_vanish", "unlink_fields", "clear_ref_bookmarks"):
        val = raw_cleanup.get(key)
        if val is not None and not isinstance(val, bool):
            raise TypeError(f"'document_cleanup.{key}' must be a boolean.")
    spec = DocumentCleanupSpec(
        clear_vanish=bool(raw_cleanup.get("clear_vanish", False)),
        unlink_fields=bool(raw_cleanup.get("unlink_fields", False)),
        clear_ref_bookmarks=bool(raw_cleanup.get("clear_ref_bookmarks", False)),
    )
    if not (spec.clear_vanish or spec.unlink_fields or spec.clear_ref_bookmarks):
        raise ValueError("'document_cleanup' must enable at least one cleanup flag.")
    return spec
