"""Data contracts, enums, and domain errors for pptx_lib."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import StrEnum


class PptxOutputFormat(StrEnum):
    """CLI output format for inspection and patch reports."""

    JSON = "json"
    MARKDOWN = "markdown"


class PptxPatchOp(StrEnum):
    """Supported lossless edit operations for .pptx decks."""

    REPLACE_TEXT = "replace_text"
    REPLACE_TABLE_CELL = "replace_table_cell"
    SET_NOTES = "set_notes"


class PptxPatchError(RuntimeError):
    """Base domain error for .pptx OOXML processing failures."""


class PptxLockError(PptxPatchError):
    """Raised when a PowerPoint lock file (~$...) is present."""


class SlideNotFoundError(PptxPatchError):
    """Raised when a manifest targets a slide index outside the presentation."""


class AnchorMatchError(PptxPatchError):
    """Raised when a text or table cell target is missing or count mismatches."""


class InvariantViolationError(PptxPatchError):
    """Raised when post-patch slide order, media, or text assertions fail."""


@dataclass(frozen=True)
class ShapeSummary:
    """Read-only summary of one shape or table frame on a slide."""

    shape_id: str
    name: str
    kind: str
    text_paragraphs: tuple[str, ...] = ()
    table_rows: int = 0
    table_cols: int = 0


@dataclass(frozen=True)
class SlideInfo:
    """Read-only structural summary of a single presentation slide."""

    number: int
    xml_path: str
    layout_name: str | None
    title: str | None
    shapes: tuple[ShapeSummary, ...]
    notes_text: str | None
    image_count: int
    chart_count: int
    ole_count: int


@dataclass(frozen=True)
class PptxInspectReport:
    """Full read-only inspection report for a .pptx presentation."""

    target: str
    size_bytes: int
    width_cm: float | None
    height_cm: float | None
    slide_count: int
    layouts: tuple[str, ...]
    media_files: tuple[str, ...]
    slides: tuple[SlideInfo, ...]


@dataclass(frozen=True)
class PptxEditSpec:
    """Single declarative edit item from a .pptx patch manifest."""

    edit_id: str
    op: PptxPatchOp
    slide: int
    old: str | None = None
    new: str | None = None
    expected_count: int | None = None
    shape_name: str | None = None
    table_index: int = 0
    row_index: int = 0
    col_index: int = 0
    notes_text: str | None = None


@dataclass(frozen=True)
class PptxAssertionsSpec:
    """Post-patch structural and text assertions for a .pptx deck."""

    forbidden_substrings: tuple[str, ...] = ()
    required_substrings: tuple[str, ...] = ()
    preserve_slide_order: bool = True
    preserve_media: bool = True


@dataclass(frozen=True)
class PptxPatchManifest:
    """Validated top-level .pptx patch manifest."""

    edits: tuple[PptxEditSpec, ...]
    assertions: PptxAssertionsSpec = field(default_factory=PptxAssertionsSpec)


@dataclass(frozen=True)
class PptxPatchReport:
    """CLI/API report emitted after dry-run or committed .pptx patching."""

    target: str
    dry_run: bool
    size_bytes: int
    slides_count: int
    replacements_applied: int
    notes_updated: int
    media_count_before: int
    media_count_after: int
    applied: tuple[str, ...]
