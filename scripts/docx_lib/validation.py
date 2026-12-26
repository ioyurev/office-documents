"""Post-patch OOXML structural invariant, comment integrity, and text validation."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

from docx_lib.constants import COMMENTS_REL_TYPE, CT, REL, W
from docx_lib.fields import inspect_fields_and_hidden
from docx_lib.markup import count_stats, paragraph_text
from docx_lib.models import AssertionsSpec, DocxStats, InvariantViolationError

if TYPE_CHECKING:
    from lxml import etree


@dataclass(frozen=True)
class ValidationXmlParts:
    """Serialized/parsed XML roots validated after applying a PatchManifest."""

    doc_root: etree._Element
    ct_root: etree._Element
    rels_root: etree._Element
    comm_root: etree._Element | None
    styles_root: etree._Element | None = None


@dataclass(frozen=True)
class ValidationExpected:
    """Expected structural deltas and substring assertions for post-patch validation."""

    before_stats: DocxStats
    inserted: int
    deleted: int
    comments_before: int
    comments_added: int
    comments_removed: int
    assertions: AssertionsSpec
    tables_inserted: int = 0
    tables_deleted: int = 0
    drawings_added: int = 0
    drawings_removed: int = 0
    omath_removed: int = 0
    ole_objects_removed: int = 0


def _validate_structural_counts(
    after_stats: DocxStats,
    expected: ValidationExpected,
) -> None:
    before = expected.before_stats
    exp_paras = before.paragraphs + expected.inserted - expected.deleted
    if after_stats.paragraphs != exp_paras:
        raise InvariantViolationError(
            f"Paragraph count mismatch: expected {exp_paras}, got {after_stats.paragraphs}"
        )
    exp_tables = before.tables + expected.tables_inserted - expected.tables_deleted
    if after_stats.tables != exp_tables:
        raise InvariantViolationError(
            f"Table count mismatch: expected {exp_tables}, got {after_stats.tables}"
        )
    exp_drawings = before.drawings + expected.drawings_added - expected.drawings_removed
    if after_stats.drawings != exp_drawings:
        raise InvariantViolationError(
            f"Drawing count mismatch: expected {exp_drawings}, got {after_stats.drawings}"
        )
    if after_stats.omath != before.omath - expected.omath_removed:
        raise InvariantViolationError(
            f"Protected counter 'omath' mismatch: expected "
            f"{before.omath - expected.omath_removed}, got {after_stats.omath}"
        )
    if after_stats.ole_objects != before.ole_objects - expected.ole_objects_removed:
        raise InvariantViolationError(
            f"Protected counter 'ole_objects' mismatch: expected "
            f"{before.ole_objects - expected.ole_objects_removed}, got {after_stats.ole_objects}"
        )
    removed_hl = before.hyperlinks - after_stats.hyperlinks
    max_hl = expected.assertions.max_removed_hyperlinks
    if max_hl is not None and removed_hl > max_hl:
        raise InvariantViolationError(f"Removed {removed_hl} hyperlinks, max allowed is {max_hl}")


def _validate_comments_integrity(
    after_stats: DocxStats,
    parts: ValidationXmlParts,
    expected: ValidationExpected,
) -> None:
    exp_comments = expected.comments_before - expected.comments_removed + expected.comments_added
    for field_name in ("comment_starts", "comment_ends", "comment_refs"):
        a_val = getattr(after_stats, field_name)
        if a_val != exp_comments:
            raise InvariantViolationError(
                f"Comment marker '{field_name}' mismatch: expected {exp_comments}, got {a_val}"
            )
    if parts.comm_root is None:
        return
    actual_comm = len(parts.comm_root.findall(f"{W}comment"))
    if actual_comm != exp_comments:
        raise InvariantViolationError(
            f"comments.xml count mismatch: expected {exp_comments}, got {actual_comm}"
        )
    if not any(
        el.get("PartName") == "/word/comments.xml" for el in parts.ct_root.findall(f"{CT}Override")
    ):
        raise InvariantViolationError("Missing /word/comments.xml in [Content_Types].xml")
    if not any(
        el.get("Type") == COMMENTS_REL_TYPE for el in parts.rels_root.findall(f"{REL}Relationship")
    ):
        raise InvariantViolationError(
            "Missing comments relationship in word/_rels/document.xml.rels"
        )


def validate_ooxml_outcome(
    parts: ValidationXmlParts,
    expected: ValidationExpected,
) -> DocxStats:
    """Verify structural invariants, comment markers, and substring assertions."""
    after_stats = count_stats(parts.doc_root)
    _validate_structural_counts(after_stats, expected)
    _validate_comments_integrity(after_stats, parts, expected)

    v_full_text = "\n".join(paragraph_text(p) for p in parts.doc_root.iter(f"{W}p"))
    for forbidden in expected.assertions.forbidden_substrings:
        if forbidden in v_full_text:
            raise InvariantViolationError(f"Forbidden substring still present: {forbidden!r}")
    for required in expected.assertions.required_substrings:
        if required not in v_full_text:
            raise InvariantViolationError(f"Required substring missing: {required!r}")

    if (
        expected.assertions.max_hidden_runs is not None
        or expected.assertions.max_fields is not None
    ):
        audit = inspect_fields_and_hidden(parts.doc_root, parts.styles_root)
        if (
            expected.assertions.max_hidden_runs is not None
            and len(audit.hidden_runs) > expected.assertions.max_hidden_runs
        ):
            raise InvariantViolationError(
                f"Hidden runs count ({len(audit.hidden_runs)}) exceeds "
                f"max_hidden_runs ({expected.assertions.max_hidden_runs})."
            )
        if (
            expected.assertions.max_fields is not None
            and audit.total_fields > expected.assertions.max_fields
        ):
            raise InvariantViolationError(
                f"Fields count ({audit.total_fields}) exceeds "
                f"max_fields ({expected.assertions.max_fields})."
            )
    return after_stats
