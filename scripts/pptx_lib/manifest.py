"""JSON manifest parser and validator for lossless .pptx patching."""

from __future__ import annotations

import json
from typing import TYPE_CHECKING

from pptx_lib.models import (
    PptxAssertionsSpec,
    PptxEditSpec,
    PptxPatchManifest,
    PptxPatchOp,
)

if TYPE_CHECKING:
    from pathlib import Path


def _require_non_neg_int(raw: object, *, field_name: str, edit_id: str) -> int:
    if not isinstance(raw, int) or isinstance(raw, bool) or raw < 0:
        raise ValueError(f"Edit {edit_id}: '{field_name}' must be a non-negative integer.")
    return raw


def _parse_replace_text(item: dict[str, object], *, edit_id: str, slide: int) -> PptxEditSpec:
    old_val = item.get("old")
    new_val = item.get("new")
    exp_cnt = item.get("expected_count")
    shape_name_raw = item.get("shape_name")
    if not isinstance(old_val, str) or not old_val:
        raise ValueError(f"Edit {edit_id}: replace_text requires non-empty string 'old'.")
    if not isinstance(new_val, str):
        raise TypeError(f"Edit {edit_id}: replace_text requires string 'new'.")
    if exp_cnt is not None and (
        not isinstance(exp_cnt, int) or isinstance(exp_cnt, bool) or exp_cnt <= 0
    ):
        raise ValueError(f"Edit {edit_id}: 'expected_count' must be a positive integer.")
    return PptxEditSpec(
        edit_id=edit_id,
        op=PptxPatchOp.REPLACE_TEXT,
        slide=slide,
        old=old_val,
        new=new_val,
        expected_count=exp_cnt,
        shape_name=str(shape_name_raw) if shape_name_raw is not None else None,
    )


def _parse_replace_table_cell(item: dict[str, object], *, edit_id: str, slide: int) -> PptxEditSpec:
    old_val = item.get("old")
    new_val = item.get("new")
    if not isinstance(new_val, str):
        raise TypeError(f"Edit {edit_id}: replace_table_cell requires string 'new'.")
    if old_val is not None and (not isinstance(old_val, str) or not old_val):
        raise ValueError(f"Edit {edit_id}: optional 'old' must be a non-empty string.")
    return PptxEditSpec(
        edit_id=edit_id,
        op=PptxPatchOp.REPLACE_TABLE_CELL,
        slide=slide,
        old=old_val,
        new=new_val,
        table_index=_require_non_neg_int(
            item.get("table_index", 0), field_name="table_index", edit_id=edit_id
        ),
        row_index=_require_non_neg_int(
            item.get("row_index"), field_name="row_index", edit_id=edit_id
        ),
        col_index=_require_non_neg_int(
            item.get("col_index"), field_name="col_index", edit_id=edit_id
        ),
    )


def _parse_edit(item: object, *, idx: int) -> PptxEditSpec:
    if not isinstance(item, dict):
        raise TypeError(f"Edit #{idx} must be a JSON object.")
    edit_id = str(item.get("id", f"P-{idx + 1:02d}"))
    op = PptxPatchOp(str(item.get("op", "")))
    slide_raw = item.get("slide")
    if not isinstance(slide_raw, int) or isinstance(slide_raw, bool) or slide_raw < 1:
        raise ValueError(f"Edit {edit_id}: 'slide' must be a positive 1-based integer.")

    if op is PptxPatchOp.REPLACE_TEXT:
        return _parse_replace_text(item, edit_id=edit_id, slide=slide_raw)
    if op is PptxPatchOp.REPLACE_TABLE_CELL:
        return _parse_replace_table_cell(item, edit_id=edit_id, slide=slide_raw)

    notes_raw = item.get("notes_text")
    if not isinstance(notes_raw, str):
        raise TypeError(f"Edit {edit_id}: set_notes requires string 'notes_text'.")
    return PptxEditSpec(edit_id=edit_id, op=op, slide=slide_raw, notes_text=notes_raw)


def _parse_assertions(raw_assert: object) -> PptxAssertionsSpec:
    if raw_assert is None:
        return PptxAssertionsSpec()
    if not isinstance(raw_assert, dict):
        raise TypeError("Manifest 'assertions' must be a JSON object.")
    forb = raw_assert.get("forbidden_substrings", [])
    req = raw_assert.get("required_substrings", [])
    if not isinstance(forb, list) or not isinstance(req, list):
        raise TypeError("Assertion substring fields must be lists.")
    return PptxAssertionsSpec(
        forbidden_substrings=tuple(str(x) for x in forb),
        required_substrings=tuple(str(x) for x in req),
        preserve_slide_order=bool(raw_assert.get("preserve_slide_order", True)),
        preserve_media=bool(raw_assert.get("preserve_media", True)),
    )


def parse_manifest_data(raw: object) -> PptxPatchManifest:
    """Validate and deserialize raw JSON object into a PptxPatchManifest."""
    if not isinstance(raw, dict):
        raise TypeError("Manifest root must be a JSON object.")
    raw_edits = raw.get("edits")
    if not isinstance(raw_edits, list) or not raw_edits:
        raise ValueError("Manifest must contain a non-empty 'edits' list.")
    edits = tuple(_parse_edit(item, idx=idx) for idx, item in enumerate(raw_edits))
    assertions = _parse_assertions(raw.get("assertions"))
    return PptxPatchManifest(edits=edits, assertions=assertions)


def load_manifest(path: Path) -> PptxPatchManifest:
    """Load and validate a PptxPatchManifest from a JSON file on disk."""
    raw: object = json.loads(path.read_text(encoding="utf-8"))
    return parse_manifest_data(raw)
