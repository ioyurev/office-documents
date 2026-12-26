"""Manifest JSON parser, validator, and self-contradiction checks."""

from __future__ import annotations

import json
from dataclasses import dataclass
from typing import TYPE_CHECKING

from docx_lib.manifest_fields import (
    parse_document_cleanup,
    parse_p_format,
    parse_style_normalization,
    parse_table_spec,
)
from docx_lib.markup import parse_markup
from docx_lib.models import (
    AssertionsSpec,
    EditSpec,
    HeaderFooterTarget,
    MatchRule,
    PatchManifest,
    PatchOp,
    SubstringReplacement,
    TableOpSpec,
)

_TABLE_STRUCT_OPS = frozenset(
    {
        PatchOp.DELETE_TABLE,
        PatchOp.DELETE_TABLE_ROW,
        PatchOp.MERGE_TABLE_ROWS,
        PatchOp.SET_TABLE_CELL,
    }
)
_NON_PARAGRAPH_OPS = _TABLE_STRUCT_OPS | {PatchOp.DELETE_HEADER_FOOTER}

if TYPE_CHECKING:
    from pathlib import Path


def _parse_contains(raw: object, *, edit_id: str) -> tuple[str, ...]:
    if raw is None:
        return ()
    if isinstance(raw, str):
        return (raw,)
    if isinstance(raw, list):
        return tuple(str(x) for x in raw)
    raise TypeError(f"Edit {edit_id}: 'contains' must be string or list.")


def _parse_match_rule(m_raw: object, *, edit_id: str) -> MatchRule:
    if not isinstance(m_raw, dict):
        raise TypeError(f"Edit {edit_id}: 'match' must be a JSON object.")
    contains = _parse_contains(m_raw.get("contains"), edit_id=edit_id)
    occ_raw = m_raw.get("occurrence")
    if occ_raw is not None and (
        not isinstance(occ_raw, int) or isinstance(occ_raw, bool) or occ_raw <= 0
    ):
        raise ValueError(f"Edit {edit_id}: 'occurrence' must be a positive integer.")
    has_drawing_raw = m_raw.get("has_drawing")
    if has_drawing_raw is not None and not isinstance(has_drawing_raw, bool):
        raise TypeError(f"Edit {edit_id}: 'has_drawing' must be a boolean.")
    rule = MatchRule(
        equals=str(m_raw["equals"]) if "equals" in m_raw else None,
        startswith=str(m_raw["startswith"]) if "startswith" in m_raw else None,
        contains=contains,
        occurrence=occ_raw,
        has_drawing=has_drawing_raw,
    )
    if rule.equals is None and rule.startswith is None and not rule.contains:
        raise ValueError(f"Edit {edit_id}: 'match' cannot be empty.")
    return rule


@dataclass(frozen=True)
class _RepPayload:
    new: str | None
    markup: str | None


def _parse_rep_payload(
    r_item: dict[str, object],
    *,
    edit_id: str,
    r_idx: int,
) -> _RepPayload:
    new_val = r_item.get("new")
    markup_val = r_item.get("markup")
    if (new_val is None) == (markup_val is None):
        raise ValueError(
            f"Edit {edit_id}: replacement #{r_idx} requires exactly one of 'new' or 'markup'."
        )
    if new_val is not None and not isinstance(new_val, str):
        raise TypeError(f"Edit {edit_id}: replacement #{r_idx} requires string 'new'.")
    if markup_val is not None:
        if not isinstance(markup_val, str):
            raise TypeError(f"Edit {edit_id}: replacement #{r_idx} requires string 'markup'.")
        parse_markup(markup_val)
    return _RepPayload(
        new=new_val if isinstance(new_val, str) else None,
        markup=markup_val if isinstance(markup_val, str) else None,
    )


def _parse_rep_opt_bool(
    r_item: dict[str, object],
    key: str,
    *,
    edit_id: str,
    r_idx: int,
) -> bool | None:
    raw = r_item.get(key)
    if raw is not None and not isinstance(raw, bool):
        raise TypeError(f"Edit {edit_id}: replacement #{r_idx} {key!r} must be boolean.")
    return raw


def _parse_rep_flag(
    r_item: dict[str, object],
    key: str,
    *,
    edit_id: str,
    r_idx: int,
) -> bool:
    raw = r_item.get(key, False)
    if not isinstance(raw, bool):
        raise TypeError(f"Edit {edit_id}: replacement #{r_idx} {key!r} must be boolean.")
    return raw


def _parse_single_replacement(
    r_item: object,
    *,
    edit_id: str,
    r_idx: int,
) -> SubstringReplacement:
    if not isinstance(r_item, dict):
        raise TypeError(f"Edit {edit_id}: replacement #{r_idx} must be a JSON object.")
    old_val = r_item.get("old")
    if not isinstance(old_val, str) or not old_val:
        raise ValueError(f"Edit {edit_id}: replacement #{r_idx} requires non-empty string 'old'.")
    payload = _parse_rep_payload(r_item, edit_id=edit_id, r_idx=r_idx)
    exp_cnt = r_item.get("expected_count")
    if exp_cnt is not None and (
        not isinstance(exp_cnt, int) or isinstance(exp_cnt, bool) or exp_cnt <= 0
    ):
        raise ValueError(f"Edit {edit_id}: 'expected_count' must be a positive integer.")
    sb_raw = _parse_rep_opt_bool(r_item, "set_bold", edit_id=edit_id, r_idx=r_idx)
    si_raw = _parse_rep_opt_bool(r_item, "set_italic", edit_id=edit_id, r_idx=r_idx)
    cva_val = _parse_rep_flag(r_item, "clear_vert_align", edit_id=edit_id, r_idx=r_idx)
    ws_val = _parse_rep_flag(r_item, "whole_segment", edit_id=edit_id, r_idx=r_idx)
    in_math_val = _parse_rep_flag(r_item, "in_math", edit_id=edit_id, r_idx=r_idx)
    has_rpr_flags = cva_val or sb_raw is not None or si_raw is not None
    if payload.markup is not None and has_rpr_flags:
        raise ValueError(
            f"Edit {edit_id}: replacement #{r_idx} cannot combine 'markup' with "
            "'clear_vert_align', 'set_bold', or 'set_italic'."
        )
    if in_math_val and (payload.markup is not None or has_rpr_flags):
        raise ValueError(
            f"Edit {edit_id}: replacement #{r_idx} cannot combine 'in_math' with "
            "'markup', 'clear_vert_align', 'set_bold', or 'set_italic'."
        )
    return SubstringReplacement(
        old=old_val,
        new=payload.new,
        markup=payload.markup,
        expected_count=exp_cnt,
        clear_vert_align=cva_val,
        set_bold=sb_raw,
        set_italic=si_raw,
        whole_segment=ws_val,
        in_math=in_math_val,
    )


def _parse_replacements(
    raw_reps: object,
    *,
    edit_id: str,
) -> tuple[SubstringReplacement, ...]:
    if raw_reps is None:
        return ()
    if not isinstance(raw_reps, list):
        raise TypeError(f"Edit {edit_id}: 'replacements' must be a list.")
    return tuple(
        _parse_single_replacement(r_item, edit_id=edit_id, r_idx=r_idx)
        for r_idx, r_item in enumerate(raw_reps)
    )


def _parse_opt_nonempty_str(
    raw_val: object,
    *,
    edit_id: str,
    field_name: str,
) -> str | None:
    if raw_val is None:
        return None
    if not isinstance(raw_val, str) or not raw_val.strip():
        raise ValueError(f"Edit {edit_id}: '{field_name}' must be a non-empty string.")
    return raw_val.strip()


def _parse_opt_pos_float(
    raw_val: object,
    *,
    edit_id: str,
    field_name: str,
) -> float | None:
    if raw_val is None:
        return None
    if not isinstance(raw_val, (int, float)) or isinstance(raw_val, bool) or raw_val <= 0:
        raise ValueError(f"Edit {edit_id}: '{field_name}' must be a positive number.")
    return float(raw_val)


def _validate_edit_spec(spec: EditSpec) -> None:
    if spec.op in (PatchOp.REPLACE, PatchOp.INSERT_AFTER) and spec.markup is None:
        raise ValueError(f"Edit {spec.edit_id}: op={spec.op} requires 'markup'.")
    if (
        spec.op is PatchOp.COMMENT_ONLY
        and spec.comment is None
        and not spec.replace_existing_comments
    ):
        raise ValueError(
            f"Edit {spec.edit_id}: op=comment_only requires 'comment' or "
            "replace_existing_comments=True."
        )
    if spec.op is PatchOp.REPLACE_SUBSTRING and not spec.replacements:
        raise ValueError(
            f"Edit {spec.edit_id}: op=replace_substring requires non-empty 'replacements'."
        )
    if spec.op in (PatchOp.INSERT_TABLE_AFTER, PatchOp.REPLACE_WITH_TABLE) and spec.table is None:
        raise ValueError(f"Edit {spec.edit_id}: op={spec.op} requires 'table'.")
    if spec.op is PatchOp.FORMAT_ONLY and spec.p_format is None and spec.target_width_cm is None:
        raise ValueError(
            f"Edit {spec.edit_id}: op=format_only requires 'p_format' or 'target_width_cm'."
        )
    if spec.op is PatchOp.REPLACE_MEDIA and spec.media_path is None:
        raise ValueError(f"Edit {spec.edit_id}: op=replace_media requires 'media_path'.")
    _validate_op_target(spec)


def _validate_op_target(spec: EditSpec) -> None:
    if spec.op is PatchOp.DELETE_HEADER_FOOTER:
        if spec.header_footer is None:
            raise ValueError(
                f"Edit {spec.edit_id}: op=delete_header_footer requires 'header_footer'."
            )
    elif spec.op in _TABLE_STRUCT_OPS:
        if spec.table_op is None:
            raise ValueError(f"Edit {spec.edit_id}: op={spec.op} requires 'table_op'.")
    elif spec.match is None:
        raise ValueError(f"Edit {spec.edit_id}: op={spec.op} requires 'match'.")


def _parse_opt_non_neg_int(raw: object, key: str, *, edit_id: str) -> int | None:
    if raw is None:
        return None
    if not isinstance(raw, int) or isinstance(raw, bool) or raw < 0:
        raise ValueError(f"Edit {edit_id}: 'table_op.{key}' must be a non-negative integer.")
    return raw


def _parse_markup_list(raw: object, key: str, *, edit_id: str) -> tuple[str, ...]:
    if raw is None:
        return ()
    if not isinstance(raw, list):
        raise TypeError(f"Edit {edit_id}: 'table_op.{key}' must be a list of strings.")
    out: list[str] = []
    for item in raw:
        if not isinstance(item, str):
            raise TypeError(f"Edit {edit_id}: 'table_op.{key}' entries must be strings.")
        parse_markup(item)
        out.append(item)
    return tuple(out)


def _parse_table_op(raw_to: object, *, edit_id: str) -> TableOpSpec:
    if not isinstance(raw_to, dict):
        raise TypeError(f"Edit {edit_id}: 'table_op' must be a JSON object.")
    t_idx = _parse_opt_non_neg_int(raw_to.get("table_index"), "table_index", edit_id=edit_id)
    if t_idx is None:
        raise ValueError(f"Edit {edit_id}: 'table_op.table_index' is required.")
    return TableOpSpec(
        table_index=t_idx,
        row_index=_parse_opt_non_neg_int(raw_to.get("row_index"), "row_index", edit_id=edit_id),
        merge_row_index=_parse_opt_non_neg_int(
            raw_to.get("merge_row_index"), "merge_row_index", edit_id=edit_id
        ),
        col_index=_parse_opt_non_neg_int(raw_to.get("col_index"), "col_index", edit_id=edit_id),
        right_markups=_parse_markup_list(
            raw_to.get("right_markups"), "right_markups", edit_id=edit_id
        ),
        cell_markups=_parse_markup_list(
            raw_to.get("cell_markups"), "cell_markups", edit_id=edit_id
        ),
    )


def _parse_header_footer_target(raw_hf: object, *, edit_id: str) -> HeaderFooterTarget:
    if not isinstance(raw_hf, dict):
        raise TypeError(f"Edit {edit_id}: 'header_footer' must be a JSON object.")
    kind = str(raw_hf.get("kind", "")).strip()
    if kind not in {"header", "footer"}:
        raise ValueError(f"Edit {edit_id}: 'header_footer.kind' must be 'header' or 'footer'.")
    ref_type = _parse_opt_nonempty_str(
        raw_hf.get("ref_type"), edit_id=edit_id, field_name="header_footer.ref_type"
    )
    part_name = _parse_opt_nonempty_str(
        raw_hf.get("part_name"), edit_id=edit_id, field_name="header_footer.part_name"
    )
    if ref_type is None and part_name is None:
        raise ValueError(f"Edit {edit_id}: 'header_footer' requires 'ref_type' or 'part_name'.")
    return HeaderFooterTarget(kind=kind, ref_type=ref_type, part_name=part_name)


def _parse_edit_item(item: object, *, idx: int) -> EditSpec:
    if not isinstance(item, dict):
        raise TypeError(f"Edit entry #{idx} must be a JSON object.")
    edit_id = str(item.get("id", f"E-{idx + 1:02d}"))
    op = PatchOp(str(item["op"]))
    rule = (
        None
        if op in _NON_PARAGRAPH_OPS and item.get("match") is None
        else _parse_match_rule(item.get("match"), edit_id=edit_id)
    )
    hf_raw = item.get("header_footer")
    hf_target = _parse_header_footer_target(hf_raw, edit_id=edit_id) if hf_raw is not None else None
    to_raw = item.get("table_op")
    table_op_spec = _parse_table_op(to_raw, edit_id=edit_id) if to_raw is not None else None
    markup = str(item["markup"]) if "markup" in item else None
    if markup is not None:
        parse_markup(markup)
    comment = str(item["comment"]) if "comment" in item else None
    replacements = _parse_replacements(item.get("replacements"), edit_id=edit_id)
    table_raw = item.get("table")
    table_spec = parse_table_spec(table_raw, edit_id=edit_id) if table_raw is not None else None
    p_fmt_raw = item.get("p_format")
    p_fmt = parse_p_format(p_fmt_raw, edit_id=edit_id) if p_fmt_raw is not None else None
    spec = EditSpec(
        edit_id=edit_id,
        op=op,
        match=rule,
        markup=markup,
        comment=comment,
        replace_existing_comments=bool(item.get("replace_existing_comments", False)),
        replacements=replacements,
        table=table_spec,
        allow_drawing_replacement=bool(item.get("allow_drawing_replacement", False)),
        allow_protected_delete=bool(item.get("allow_protected_delete", False)),
        media_path=_parse_opt_nonempty_str(
            item.get("media_path"), edit_id=edit_id, field_name="media_path"
        ),
        svg_path=_parse_opt_nonempty_str(
            item.get("svg_path"), edit_id=edit_id, field_name="svg_path"
        ),
        preserve_aspect_ratio=bool(item.get("preserve_aspect_ratio", True)),
        target_width_cm=_parse_opt_pos_float(
            item.get("target_width_cm"), edit_id=edit_id, field_name="target_width_cm"
        ),
        clear_src_rect=bool(item.get("clear_src_rect", False)),
        clear_pic_descr=bool(item.get("clear_pic_descr", False)),
        allow_object_to_drawing=bool(item.get("allow_object_to_drawing", False)),
        center_tab_equation=bool(item.get("center_tab_equation", False)),
        p_format=p_fmt,
        header_footer=hf_target,
        table_op=table_op_spec,
    )
    _validate_edit_spec(spec)
    return spec


def _parse_assertions(a_raw: object) -> AssertionsSpec:
    if a_raw is None:
        return AssertionsSpec()
    if not isinstance(a_raw, dict):
        raise TypeError("Manifest 'assertions' must be a JSON object.")
    forb_raw = a_raw.get("forbidden_substrings", [])
    req_raw = a_raw.get("required_substrings", [])
    if not isinstance(forb_raw, list) or not isinstance(req_raw, list):
        raise TypeError("Assertion substring fields must be lists.")
    max_hl_raw = _parse_opt_non_neg_int(
        a_raw.get("max_removed_hyperlinks"), "max_removed_hyperlinks", edit_id="assertions"
    )
    max_hidden_raw = _parse_opt_non_neg_int(
        a_raw.get("max_hidden_runs"), "max_hidden_runs", edit_id="assertions"
    )
    max_fields_raw = _parse_opt_non_neg_int(
        a_raw.get("max_fields"), "max_fields", edit_id="assertions"
    )
    return AssertionsSpec(
        forbidden_substrings=tuple(str(x) for x in forb_raw),
        required_substrings=tuple(str(x) for x in req_raw),
        max_removed_hyperlinks=max_hl_raw,
        max_hidden_runs=max_hidden_raw,
        max_fields=max_fields_raw,
    )


def _iter_edit_plain_texts(edit: EditSpec) -> list[str]:
    texts: list[str] = []
    if edit.markup is not None:
        texts.append("".join(seg.text for seg in parse_markup(edit.markup)))
    for rep in edit.replacements:
        if rep.markup is not None:
            texts.append("".join(seg.text for seg in parse_markup(rep.markup)))
        elif rep.new is not None:
            texts.append(rep.new)
    if edit.table is not None:
        texts.extend(
            "".join(seg.text for seg in parse_markup(cell.markup))
            for row in edit.table.headers + edit.table.rows
            for cell in row
        )
        if edit.table.note is not None:
            texts.append("".join(seg.text for seg in parse_markup(edit.table.note)))
    return texts


def _validate_manifest_assertions(
    edits: tuple[EditSpec, ...],
    assertions: AssertionsSpec,
) -> None:
    for forb in assertions.forbidden_substrings:
        for req in assertions.required_substrings:
            if forb in req:
                raise ValueError(
                    f"Self-contradictory manifest: forbidden substring {forb!r} "
                    f"appears inside required substring {req!r}."
                )
        for edit in edits:
            for chunk in _iter_edit_plain_texts(edit):
                if forb in chunk:
                    raise ValueError(
                        f"Self-contradictory manifest: forbidden substring {forb!r} "
                        f"appears inside edit {edit.edit_id} payload."
                    )


def parse_manifest_data(raw: object) -> PatchManifest:
    """Validate and deserialize raw JSON object into a typed PatchManifest."""
    if not isinstance(raw, dict):
        raise TypeError("Manifest root must be a JSON object.")

    author = str(raw.get("comment_author", "Reviewer")).strip() or "Reviewer"
    initials = str(raw.get("comment_initials", "R")).strip() or "R"

    norm_raw = raw.get("style_normalization")
    style_norm = parse_style_normalization(norm_raw) if norm_raw is not None else None
    cleanup_raw = raw.get("document_cleanup")
    doc_cleanup = parse_document_cleanup(cleanup_raw) if cleanup_raw is not None else None

    raw_edits = raw.get("edits", [])
    if not isinstance(raw_edits, list) or (
        not raw_edits and style_norm is None and doc_cleanup is None
    ):
        raise ValueError(
            "Manifest must contain a non-empty 'edits' list, "
            "'style_normalization', or 'document_cleanup'."
        )

    edits = tuple(_parse_edit_item(item, idx=idx) for idx, item in enumerate(raw_edits))
    assertions = _parse_assertions(raw.get("assertions"))
    _validate_manifest_assertions(edits, assertions)
    return PatchManifest(
        comment_author=author,
        comment_initials=initials,
        edits=edits,
        assertions=assertions,
        style_normalization=style_norm,
        document_cleanup=doc_cleanup,
    )


def load_manifest(path: Path) -> PatchManifest:
    """Load and validate a PatchManifest from a JSON file on disk."""
    raw: object = json.loads(path.read_text(encoding="utf-8"))
    return parse_manifest_data(raw)
