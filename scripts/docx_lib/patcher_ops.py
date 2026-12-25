"""Anchor resolution and per-operation PatchOp handlers for docx_lib.patcher."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import TYPE_CHECKING

from docx_lib.comments import (
    CommentSpec,
    attach_comment,
    attach_table_comment,
    remove_paragraph_comments,
)
from docx_lib.constants import M, W
from docx_lib.header_footer import delete_header_footer_part
from docx_lib.markup import (
    has_drawing_nodes,
    has_non_drawing_protected_nodes,
    has_protected_nodes,
    match_rule_on_element,
    normalize_text,
    paragraph_text,
)
from docx_lib.media import (
    MediaDocContext,
    MediaReplaceOptions,
    collect_element_rids,
    replace_paragraph_media,
    resize_paragraph_drawing,
)
from docx_lib.models import (
    AnchorMatchError,
    DocxPatchError,
    MediaWrite,
    PatchOp,
    ProtectedNodeError,
)
from docx_lib.paragraph_format import (
    apply_paragraph_format,
    format_equation_paragraph_tabs,
    format_ppr_signature,
)
from docx_lib.table_ops import apply_table_op
from docx_lib.tables import insert_table_after, replace_paragraph_with_table
from docx_lib.text_ops import (
    apply_substring_replacements,
    insert_paragraph_after,
    replace_paragraph,
)

if TYPE_CHECKING:
    from collections.abc import Callable

    from lxml import etree

    from docx_lib.models import EditSpec, MediaInput, PatchManifest

_NON_PARAGRAPH_OPS = frozenset(
    {
        PatchOp.DELETE_HEADER_FOOTER,
        PatchOp.DELETE_TABLE,
        PatchOp.DELETE_TABLE_ROW,
        PatchOp.MERGE_TABLE_ROWS,
        PatchOp.SET_TABLE_CELL,
    }
)


@dataclass(frozen=True)
class ResolvedEdit:
    """Edit specification bound to its resolved target paragraph index and element."""

    spec: EditSpec
    paragraph_index: int
    element: etree._Element | None


@dataclass
class PatchState:
    """Mutable counters and collected artifacts accumulated during patching."""

    next_comment_id: int
    comments_added: int = 0
    comments_removed: int = 0
    inserted_count: int = 0
    deleted_count: int = 0
    tables_inserted: int = 0
    tables_deleted: int = 0
    drawings_added: int = 0
    drawings_removed: int = 0
    omath_removed: int = 0
    ole_objects_removed: int = 0
    media_replaced: int = 0
    removed_rids: list[str] = field(default_factory=list)
    media_writes: list[MediaWrite] = field(default_factory=list)
    dropped_parts: list[str] = field(default_factory=list)
    applied_log: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class PatchRuntime:
    """Immutable XML roots and manifest parameters shared across edit handlers."""

    doc_root: etree._Element
    ct_root: etree._Element
    rels_root: etree._Element
    comments_root: etree._Element
    printable_width: int
    manifest: PatchManifest
    timestamp_iso: str
    media_inputs: dict[str, MediaInput] | None


def _validate_mutated_target(
    spec: EditSpec,
    target_edit: ResolvedEdit,
    mutated_ids: dict[int, PatchOp],
) -> None:
    if (
        spec.op not in (PatchOp.REPLACE, PatchOp.DELETE, PatchOp.REPLACE_WITH_TABLE)
        or target_edit.element is None
    ):
        return
    if target_edit.paragraph_index in mutated_ids:
        prev_op = mutated_ids[target_edit.paragraph_index]
        raise AnchorMatchError(
            f"Conflicting operations on paragraph p#{target_edit.paragraph_index}: "
            f"{prev_op} and {spec.op} ({spec.edit_id})"
        )
    mutated_ids[target_edit.paragraph_index] = spec.op
    if spec.op is PatchOp.REPLACE_WITH_TABLE:
        if has_non_drawing_protected_nodes(target_edit.element):
            raise ProtectedNodeError(
                f"Edit {spec.edit_id} targets protected paragraph "
                f"p#{target_edit.paragraph_index} (oMath or OLE object)."
            )
        if has_drawing_nodes(target_edit.element) and not spec.allow_drawing_replacement:
            raise ProtectedNodeError(
                f"Edit {spec.edit_id} targets drawing/pict paragraph "
                f"p#{target_edit.paragraph_index} without allow_drawing_replacement."
            )
    elif spec.op is PatchOp.DELETE:
        if has_protected_nodes(target_edit.element) and not spec.allow_protected_delete:
            raise ProtectedNodeError(
                f"Edit {spec.edit_id} targets protected paragraph "
                f"p#{target_edit.paragraph_index} (oMath, OLE object, or drawing) "
                "without allow_protected_delete."
            )
    elif has_protected_nodes(target_edit.element):
        raise ProtectedNodeError(
            f"Edit {spec.edit_id} targets protected paragraph "
            f"p#{target_edit.paragraph_index} (oMath, OLE object, or drawing)."
        )


def resolve_edits(
    paragraphs: list[etree._Element],
    edits: tuple[EditSpec, ...],
) -> list[ResolvedEdit]:
    """Resolve every EditSpec anchor against document paragraphs and check conflicts."""
    resolved: list[ResolvedEdit] = []
    mutated_ids: dict[int, PatchOp] = {}
    for spec in edits:
        if spec.op in _NON_PARAGRAPH_OPS:
            resolved.append(ResolvedEdit(spec=spec, paragraph_index=-1, element=None))
            continue
        if spec.match is None:
            raise ValueError(f"Edit {spec.edit_id}: op={spec.op} requires 'match'.")
        rule = spec.match
        hits = [
            ResolvedEdit(spec=spec, paragraph_index=idx, element=p)
            for idx, p in enumerate(paragraphs)
            if match_rule_on_element(rule, p)
        ]
        if spec.match.occurrence is None:
            if len(hits) != 1:
                raise AnchorMatchError(
                    f"Anchor mismatch for {spec.edit_id} ({spec.op}): "
                    f"expected 1 match, got {len(hits)}"
                )
            target_edit = next(iter(hits))
        else:
            if spec.match.occurrence > len(hits):
                raise AnchorMatchError(
                    f"Anchor mismatch for {spec.edit_id} ({spec.op}): "
                    f"requested occurrence #{spec.match.occurrence}, got {len(hits)} match(es)"
                )
            target_edit = next(
                item for pos, item in enumerate(hits, start=1) if pos == spec.match.occurrence
            )
        _validate_mutated_target(spec, target_edit, mutated_ids)
        resolved.append(target_edit)
    return resolved


def _make_comment_spec(rt: PatchRuntime, state: PatchState, text: str) -> CommentSpec:
    spec = CommentSpec(
        comment_id=state.next_comment_id,
        text=text,
        author=rt.manifest.comment_author,
        initials=rt.manifest.comment_initials,
        timestamp_iso=rt.timestamp_iso,
    )
    state.next_comment_id += 1
    state.comments_added += 1
    return spec


def _maybe_strip_comments(
    p_el: etree._Element,
    spec: EditSpec,
    rt: PatchRuntime,
    state: PatchState,
) -> None:
    if spec.replace_existing_comments:
        state.comments_removed += remove_paragraph_comments(p_el, rt.comments_root)


def _require_para(item: ResolvedEdit) -> etree._Element:
    if item.element is None:
        raise DocxPatchError(f"Edit {item.spec.edit_id}: op={item.spec.op} requires a paragraph.")
    return item.element


def _op_replace(item: ResolvedEdit, rt: PatchRuntime, state: PatchState) -> None:
    spec, p_idx, p_el = item.spec, item.paragraph_index, _require_para(item)
    if spec.markup is None:
        raise ValueError(f"Edit {spec.edit_id}: replace requires markup.")
    _maybe_strip_comments(p_el, spec, rt, state)
    state.removed_rids.extend(replace_paragraph(p_el, spec.markup))
    if spec.comment is not None:
        attach_comment(p_el, rt.comments_root, _make_comment_spec(rt, state, spec.comment))
    if spec.p_format is not None:
        apply_paragraph_format(p_el, spec.p_format)
    if spec.center_tab_equation:
        format_equation_paragraph_tabs(p_el, edit_id=spec.edit_id, p_idx=p_idx)
    state.applied_log.append(
        f"[{spec.edit_id} replace @ p#{p_idx}] {normalize_text(paragraph_text(p_el))}"
    )


def _op_replace_substring(item: ResolvedEdit, rt: PatchRuntime, state: PatchState) -> None:
    spec, p_idx, p_el = item.spec, item.paragraph_index, _require_para(item)
    _maybe_strip_comments(p_el, spec, rt, state)
    if spec.p_format is not None:
        apply_paragraph_format(p_el, spec.p_format)
    sub_cnt = apply_substring_replacements(
        p_el, spec.replacements, edit_id=spec.edit_id, p_idx=p_idx
    )
    if spec.comment is not None:
        attach_comment(p_el, rt.comments_root, _make_comment_spec(rt, state, spec.comment))
    state.applied_log.append(
        f"[{spec.edit_id} replace_substring({sub_cnt}) @ p#{p_idx}] "
        f"{normalize_text(paragraph_text(p_el))}"
    )


def _op_comment_only(item: ResolvedEdit, rt: PatchRuntime, state: PatchState) -> None:
    spec, p_idx, p_el = item.spec, item.paragraph_index, _require_para(item)
    if spec.comment is None and not spec.replace_existing_comments:
        raise ValueError(
            f"Edit {spec.edit_id}: comment_only requires comment or replace_existing_comments."
        )
    _maybe_strip_comments(p_el, spec, rt, state)
    if spec.comment is not None:
        attach_comment(p_el, rt.comments_root, _make_comment_spec(rt, state, spec.comment))
    if spec.p_format is not None:
        apply_paragraph_format(p_el, spec.p_format)
    state.applied_log.append(
        f"[{spec.edit_id} comment_only @ p#{p_idx}] {normalize_text(paragraph_text(p_el))[:90]}..."
    )


def _op_insert_after(item: ResolvedEdit, rt: PatchRuntime, state: PatchState) -> None:
    spec, p_idx, p_el = item.spec, item.paragraph_index, _require_para(item)
    if spec.markup is None:
        raise ValueError(f"Edit {spec.edit_id}: insert_after requires markup.")
    new_p = insert_paragraph_after(p_el, spec.markup)
    state.inserted_count += 1
    if spec.comment is not None:
        attach_comment(new_p, rt.comments_root, _make_comment_spec(rt, state, spec.comment))
    if spec.p_format is not None:
        apply_paragraph_format(new_p, spec.p_format)
    state.applied_log.append(
        f"[{spec.edit_id} insert_after @ p#{p_idx}] {normalize_text(paragraph_text(new_p))}"
    )


def _op_insert_table_after(item: ResolvedEdit, rt: PatchRuntime, state: PatchState) -> None:
    spec, p_idx, p_el = item.spec, item.paragraph_index, _require_para(item)
    if spec.table is None:
        raise ValueError(f"Edit {spec.edit_id}: insert_table_after requires table.")
    tbl_out = insert_table_after(p_el, spec.table, printable_width=rt.printable_width)
    state.inserted_count += tbl_out.created_paragraphs
    state.tables_inserted += 1
    if spec.comment is not None:
        c_spec = _make_comment_spec(rt, state, spec.comment)
        if not attach_table_comment(tbl_out.table, rt.comments_root, c_spec):
            state.next_comment_id -= 1
            state.comments_added -= 1
    state.applied_log.append(
        f"[{spec.edit_id} insert_table_after @ p#{p_idx}] "
        f"rows={len(spec.table.headers) + len(spec.table.rows)}"
    )


def _op_format_only(item: ResolvedEdit, rt: PatchRuntime, state: PatchState) -> None:
    spec, p_idx, p_el = item.spec, item.paragraph_index, _require_para(item)
    if spec.p_format is None and spec.target_width_cm is None:
        raise ValueError(f"Edit {spec.edit_id}: format_only requires p_format or target_width_cm.")
    _maybe_strip_comments(p_el, spec, rt, state)
    if spec.p_format is not None:
        apply_paragraph_format(p_el, spec.p_format)
    if spec.target_width_cm is not None:
        resize_paragraph_drawing(
            p_el,
            target_width_cm=spec.target_width_cm,
            edit_id=spec.edit_id,
            paragraph_index=p_idx,
        )
    if spec.center_tab_equation:
        format_equation_paragraph_tabs(p_el, edit_id=spec.edit_id, p_idx=p_idx)
    if spec.comment is not None:
        attach_comment(p_el, rt.comments_root, _make_comment_spec(rt, state, spec.comment))
    state.applied_log.append(
        f"[{spec.edit_id} format_only @ p#{p_idx}] {format_ppr_signature(p_el.find(f'{W}pPr'))}"
    )


def _op_delete(item: ResolvedEdit, rt: PatchRuntime, state: PatchState) -> None:
    spec, p_idx, p_el = item.spec, item.paragraph_index, _require_para(item)
    parent = p_el.getparent()
    if parent is None:
        raise DocxPatchError(f"Edit {spec.edit_id}: paragraph p#{p_idx} has no parent.")
    _maybe_strip_comments(p_el, spec, rt, state)
    state.removed_rids.extend(collect_element_rids(p_el))
    state.omath_removed += len(p_el.findall(f".//{M}oMath"))
    state.ole_objects_removed += len(p_el.findall(f".//{W}object"))
    state.drawings_removed += len(p_el.findall(f".//{W}drawing"))
    parent.remove(p_el)
    state.deleted_count += 1
    state.applied_log.append(f"[{spec.edit_id} delete @ p#{p_idx}] <deleted>")


def _op_replace_with_table(item: ResolvedEdit, rt: PatchRuntime, state: PatchState) -> None:
    spec, p_idx, p_el = item.spec, item.paragraph_index, _require_para(item)
    if spec.table is None:
        raise ValueError(f"Edit {spec.edit_id}: replace_with_table requires table.")
    _maybe_strip_comments(p_el, spec, rt, state)
    pre_rids = collect_element_rids(p_el)
    tbl_out = replace_paragraph_with_table(
        p_el,
        spec.table,
        printable_width=rt.printable_width,
        allow_drawing_replacement=spec.allow_drawing_replacement,
    )
    state.removed_rids.extend(pre_rids)
    state.removed_rids.extend(tbl_out.removed_rids)
    state.inserted_count += tbl_out.created_paragraphs
    state.deleted_count += 1
    state.tables_inserted += 1
    state.drawings_removed += tbl_out.drawings_removed
    if spec.comment is not None:
        c_spec = _make_comment_spec(rt, state, spec.comment)
        if not attach_table_comment(tbl_out.table, rt.comments_root, c_spec):
            state.next_comment_id -= 1
            state.comments_added -= 1
    state.applied_log.append(
        f"[{spec.edit_id} replace_with_table @ p#{p_idx}] "
        f"rows={len(spec.table.headers) + len(spec.table.rows)}"
    )


def _op_replace_media(item: ResolvedEdit, rt: PatchRuntime, state: PatchState) -> None:
    spec, p_idx, p_el = item.spec, item.paragraph_index, _require_para(item)
    if rt.media_inputs is None or spec.edit_id not in rt.media_inputs:
        raise FileNotFoundError(
            f"Edit {spec.edit_id}: missing media payload for {spec.media_path!r}."
        )
    _maybe_strip_comments(p_el, spec, rt, state)
    media_out = replace_paragraph_media(
        p_el,
        ctx=MediaDocContext(
            doc_root=rt.doc_root,
            rels_root=rt.rels_root,
            ct_root=rt.ct_root,
            edit_id=spec.edit_id,
            paragraph_index=p_idx,
        ),
        media_in=rt.media_inputs[spec.edit_id],
        options=MediaReplaceOptions(
            preserve_aspect_ratio=spec.preserve_aspect_ratio,
            target_width_cm=spec.target_width_cm,
            clear_src_rect=spec.clear_src_rect,
            clear_pic_descr=spec.clear_pic_descr,
            allow_object_to_drawing=spec.allow_object_to_drawing,
        ),
    )
    state.media_writes.extend(media_out.writes)
    state.removed_rids.extend(media_out.removed_rids)
    state.drawings_added += media_out.drawings_added
    state.ole_objects_removed += media_out.ole_objects_removed
    state.media_replaced += 1
    if spec.comment is not None:
        attach_comment(p_el, rt.comments_root, _make_comment_spec(rt, state, spec.comment))
    targets_str = ", ".join(mw.archive_path for mw in media_out.writes)
    state.applied_log.append(f"[{spec.edit_id} replace_media @ p#{p_idx}] -> {targets_str}")


def _op_delete_header_footer(item: ResolvedEdit, rt: PatchRuntime, state: PatchState) -> None:
    spec = item.spec
    if spec.header_footer is None:
        raise ValueError(f"Edit {spec.edit_id}: delete_header_footer requires header_footer.")
    res = delete_header_footer_part(
        doc_root=rt.doc_root,
        rels_root=rt.rels_root,
        ct_root=rt.ct_root,
        kind=spec.header_footer.kind,
        ref_type=spec.header_footer.ref_type,
        part_name=spec.header_footer.part_name,
        edit_id=spec.edit_id,
    )
    state.dropped_parts.extend(res.dropped_parts)
    state.applied_log.append(
        f"[{spec.edit_id} delete_header_footer] dropped={list(res.dropped_parts)}"
    )


def _op_table_struct(item: ResolvedEdit, rt: PatchRuntime, state: PatchState) -> None:
    spec = item.spec
    out = apply_table_op(rt.doc_root, spec.op, spec.table_op, edit_id=spec.edit_id)
    state.tables_deleted += out.tables_deleted
    state.inserted_count += out.inserted_paragraphs
    state.deleted_count += out.deleted_paragraphs
    state.omath_removed += out.omath_removed
    state.ole_objects_removed += out.ole_objects_removed
    state.drawings_removed += out.drawings_removed
    state.applied_log.append(f"[{spec.edit_id} {spec.op}] {out.summary}")


_OP_HANDLERS: dict[PatchOp, Callable[[ResolvedEdit, PatchRuntime, PatchState], None]] = {
    PatchOp.REPLACE: _op_replace,
    PatchOp.REPLACE_SUBSTRING: _op_replace_substring,
    PatchOp.COMMENT_ONLY: _op_comment_only,
    PatchOp.INSERT_AFTER: _op_insert_after,
    PatchOp.INSERT_TABLE_AFTER: _op_insert_table_after,
    PatchOp.FORMAT_ONLY: _op_format_only,
    PatchOp.DELETE: _op_delete,
    PatchOp.REPLACE_WITH_TABLE: _op_replace_with_table,
    PatchOp.REPLACE_MEDIA: _op_replace_media,
    PatchOp.DELETE_HEADER_FOOTER: _op_delete_header_footer,
    PatchOp.DELETE_TABLE: _op_table_struct,
    PatchOp.DELETE_TABLE_ROW: _op_table_struct,
    PatchOp.MERGE_TABLE_ROWS: _op_table_struct,
    PatchOp.SET_TABLE_CELL: _op_table_struct,
}


def apply_resolved_edit(
    item: ResolvedEdit,
    rt: PatchRuntime,
    state: PatchState,
) -> None:
    """Dispatch one resolved EditSpec to its corresponding handler."""
    _OP_HANDLERS[item.spec.op](item, rt, state)
