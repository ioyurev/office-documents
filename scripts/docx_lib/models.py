"""Data contracts, enums, and domain errors for docx_lib."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import StrEnum
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from docx_lib.fields import DocumentCleanupSpec, FieldIssue, HiddenRunInfo


class PatchOp(StrEnum):
    """Supported manifest edit operations for .docx paragraphs and media."""

    REPLACE = "replace"
    REPLACE_SUBSTRING = "replace_substring"
    COMMENT_ONLY = "comment_only"
    FORMAT_ONLY = "format_only"
    DELETE = "delete"
    INSERT_AFTER = "insert_after"
    INSERT_TABLE_AFTER = "insert_table_after"
    REPLACE_WITH_TABLE = "replace_with_table"
    REPLACE_MEDIA = "replace_media"
    DELETE_HEADER_FOOTER = "delete_header_footer"
    DELETE_TABLE = "delete_table"
    DELETE_TABLE_ROW = "delete_table_row"
    MERGE_TABLE_ROWS = "merge_table_rows"
    SET_TABLE_CELL = "set_table_cell"


class TableBorderStyle(StrEnum):
    """Supported Word table border presets."""

    GRID = "grid"
    ACADEMIC = "academic"


class TableVMerge(StrEnum):
    """Vertical cell merge directive."""

    RESTART = "restart"
    CONTINUE = "continue"


class TableCellAlign(StrEnum):
    """Horizontal alignment of a table cell paragraph."""

    LEFT = "left"
    CENTER = "center"
    RIGHT = "right"


class OutputFormat(StrEnum):
    """CLI output format for inspection and patch reports."""

    JSON = "json"
    MARKDOWN = "markdown"


class DocxPatchError(RuntimeError):
    """Base domain error for OOXML patching failures."""


class DocxLockError(DocxPatchError):
    """Raised when a Microsoft Word lock file (~$...) is present."""


class AnchorMatchError(DocxPatchError):
    """Raised when an edit anchor matches zero or multiple paragraphs."""


class ProtectedNodeError(DocxPatchError):
    """Raised when a destructive edit targets oMath, OLE, or drawing nodes."""


class InvariantViolationError(DocxPatchError):
    """Raised when post-patch archive or XML invariant validation fails."""


@dataclass(frozen=True)
class TableCellSpec:
    """Declarative specification for one table cell."""

    markup: str
    bold: bool = False
    align: TableCellAlign = TableCellAlign.CENTER
    v_merge: TableVMerge | None = None
    col_span: int = 1


@dataclass(frozen=True)
class TableSpec:
    """Declarative specification for inserting or replacing a table."""

    headers: tuple[tuple[TableCellSpec, ...], ...]
    rows: tuple[tuple[TableCellSpec, ...], ...]
    col_widths_dxa: tuple[int, ...] = ()
    borders: TableBorderStyle = TableBorderStyle.GRID
    font_name: str = "Times New Roman"
    font_size_pt: float = 12.0
    note: str | None = None


@dataclass(frozen=True)
class MatchRule:
    """Anchor matching predicate for a target paragraph."""

    equals: str | None = None
    startswith: str | None = None
    contains: tuple[str, ...] = ()
    occurrence: int | None = None
    has_drawing: bool | None = None

    def matches(self, normalized_text: str) -> bool:
        """Return True if normalized_text satisfies all configured text predicates."""
        if self.equals is not None and normalized_text != self.equals:
            return False
        if self.startswith is not None and not normalized_text.startswith(self.startswith):
            return False
        return all(part in normalized_text for part in self.contains)


@dataclass(frozen=True)
class SubstringReplacement:
    """Single cross-run substring replacement within a paragraph."""

    old: str
    new: str | None = None
    markup: str | None = None
    expected_count: int | None = None
    clear_vert_align: bool = False
    set_bold: bool | None = None
    set_italic: bool | None = None
    whole_segment: bool = False
    in_math: bool = False


@dataclass(frozen=True)
class TabStopSpec:
    """Custom tab stop position and alignment."""

    val: str
    pos_dxa: int


@dataclass(frozen=True)
class ParagraphFormatSpec:
    """Paragraph and run formatting overrides."""

    style: str | None = None
    align: str | None = None
    first_line_dxa: int | None = None
    left_dxa: int | None = None
    hanging_dxa: int | None = None
    space_before_dxa: int | None = None
    space_after_dxa: int | None = None
    line_dxa: int | None = None
    clear_run_bold: bool = False
    clear_run_italic: bool = False
    font_size_pt: float | None = None
    clear_num_pr: bool = False
    clear_direct_ppr: bool = False
    set_bold: bool | None = None
    set_italic: bool | None = None
    keep_next: bool = False
    keep_lines: bool = False
    clear_caps: bool = False
    clear_tabs: bool = False
    tab_stops: tuple[TabStopSpec, ...] = ()
    display_name: str | None = None
    based_on: str | None = None


@dataclass(frozen=True)
class StyleNormalizationSpec:
    """Global style and run normalization directives across the document."""

    font_name: str = "Times New Roman"
    body_font_size_pt: float = 12.0
    body_line_dxa: int = 360
    body_space_before_dxa: int = 0
    body_space_after_dxa: int = 0
    body_first_line_dxa: int = 709
    body_align: str = "both"
    table_font_size_pt: float = 10.0
    table_line_dxa: int = 240
    style_overrides: dict[str, ParagraphFormatSpec] = field(default_factory=dict)
    rename_styles: dict[str, str] = field(default_factory=dict)
    clear_direct_color: bool = False
    clear_direct_highlight: bool = False
    clear_direct_shading: bool = False
    use_style_inheritance: bool = False
    strip_non_math_rfonts: bool = False
    remove_empty_paragraphs: bool = False
    keep_tables_together: bool = False


@dataclass(frozen=True)
class HeaderFooterTarget:
    """Target specification for deleting a header or footer part."""

    kind: str
    ref_type: str | None = None
    part_name: str | None = None


@dataclass(frozen=True)
class TableOpSpec:
    """Target and payload for structural table edits (delete/merge/set cell)."""

    table_index: int
    row_index: int | None = None
    merge_row_index: int | None = None
    col_index: int | None = None
    right_markups: tuple[str, ...] = ()
    cell_markups: tuple[str, ...] = ()


@dataclass(frozen=True)
class EditSpec:
    """Single declarative edit item from a patch manifest."""

    edit_id: str
    op: PatchOp
    match: MatchRule | None = None
    markup: str | None = None
    comment: str | None = None
    replace_existing_comments: bool = False
    replacements: tuple[SubstringReplacement, ...] = ()
    table: TableSpec | None = None
    allow_drawing_replacement: bool = False
    allow_protected_delete: bool = False
    media_path: str | None = None
    svg_path: str | None = None
    preserve_aspect_ratio: bool = True
    target_width_cm: float | None = None
    clear_src_rect: bool = False
    clear_pic_descr: bool = False
    allow_object_to_drawing: bool = False
    center_tab_equation: bool = False
    p_format: ParagraphFormatSpec | None = None
    header_footer: HeaderFooterTarget | None = None
    table_op: TableOpSpec | None = None


@dataclass(frozen=True)
class AssertionsSpec:
    """Post-patch structural and text assertions."""

    forbidden_substrings: tuple[str, ...] = ()
    required_substrings: tuple[str, ...] = ()
    max_removed_hyperlinks: int | None = None
    max_hidden_runs: int | None = None
    max_fields: int | None = None


@dataclass(frozen=True)
class PatchManifest:
    """Validated top-level patch manifest."""

    comment_author: str
    comment_initials: str
    edits: tuple[EditSpec, ...]
    assertions: AssertionsSpec
    style_normalization: StyleNormalizationSpec | None = None
    document_cleanup: DocumentCleanupSpec | None = None


@dataclass(frozen=True)
class RunSegment:
    """Parsed flat segment of inline markup."""

    text: str
    bold: bool
    italic: bool
    vert_align: str | None
    highlight: str | None = None


@dataclass(frozen=True)
class ImageDimensions:
    """Pixel dimensions extracted from PNG, TIFF, or JPEG headers."""

    width: int
    height: int


@dataclass(frozen=True)
class MediaInput:
    """Replacement media payload loaded from disk."""

    extension: str
    data: bytes
    svg_data: bytes | None = None


@dataclass(frozen=True)
class MediaWrite:
    """Media file write instruction targeting an archive path."""

    archive_path: str
    data: bytes


@dataclass(frozen=True)
class MediaReplaceOutcome:
    """Result of replacing a drawing or embedded OLE object media target."""

    writes: tuple[MediaWrite, ...]
    removed_rids: tuple[str, ...] = ()
    drawings_added: int = 0
    ole_objects_removed: int = 0


@dataclass(frozen=True)
class DocxStats:
    """Structural OOXML counters collected from word/document.xml."""

    paragraphs: int
    tables: int
    omath: int
    ole_objects: int
    drawings: int
    hyperlinks: int
    comment_starts: int
    comment_ends: int
    comment_refs: int
    vert_aligns: int


@dataclass(frozen=True)
class OoxmlParts:
    """In-memory XML parts of a .docx archive."""

    document_xml: bytes
    content_types_xml: bytes
    rels_xml: bytes
    comments_xml: bytes | None = None
    styles_xml: bytes | None = None


@dataclass(frozen=True)
class CommentInfo:
    """Summary of one Word comment extracted during inspection."""

    comment_id: str
    author: str
    text: str
    paragraph_indices: tuple[int, ...]


@dataclass(frozen=True)
class HeaderFooterInfo:
    """Summary of one header or footer XML part inside a .docx archive."""

    part_name: str
    kind: str
    ref_type: str | None
    rel_id: str | None
    text: str
    fields: tuple[str, ...] = ()
    drawings: int = 0


@dataclass(frozen=True)
class TableInfo:
    """Summary of one Word table extracted during inspection."""

    index: int
    rows: int
    cols_first_row: int


@dataclass(frozen=True)
class ParagraphInfo:
    """Summary of one paragraph extracted during inspection."""

    index: int
    in_table: bool
    style: str | None
    protected_tags: tuple[str, ...]
    hyperlinks: int
    comment_ids: tuple[str, ...]
    drawing_rids: tuple[str, ...]
    text: str
    segments: tuple[str, ...] = ()
    ppr_sig: str = ""
    rpr_sigs: tuple[str, ...] = ()


@dataclass(frozen=True)
class DocxInspectReport:
    """Full read-only inspection report for a .docx document."""

    target: str
    size_bytes: int
    stats: DocxStats
    media: tuple[str, ...]
    comments: tuple[CommentInfo, ...]
    tables: tuple[TableInfo, ...]
    paragraphs: tuple[ParagraphInfo, ...]
    doc_defaults_rpr: str = ""
    doc_defaults_ppr: str = ""
    normal_style_sig: str = ""
    ppr_summary: dict[str, int] = field(default_factory=dict)
    rpr_summary: dict[str, int] = field(default_factory=dict)
    superscript_citations: tuple[str, ...] = ()
    inline_citations_count: int = 0
    headers_footers: tuple[HeaderFooterInfo, ...] = ()
    has_title_pg: bool = False
    lock_file: str | None = None
    pdf_page_count: int | None = None
    pdf_chars_per_page: tuple[int, ...] = ()
    fields_count: int = 0
    hidden_runs: tuple[HiddenRunInfo, ...] = ()
    field_issues: tuple[FieldIssue, ...] = ()


@dataclass(frozen=True)
class OoxmlPatchOutcome:
    """In-memory outcome of applying a PatchManifest to OOXML parts."""

    parts: OoxmlParts
    before_stats: DocxStats
    after_stats: DocxStats
    inserted: int
    deleted: int
    comments_before: int
    comments_added: int
    applied: tuple[str, ...]
    comments_removed: int = 0
    tables_inserted: int = 0
    tables_deleted: int = 0
    drawings_added: int = 0
    drawings_removed: int = 0
    omath_removed: int = 0
    ole_objects_removed: int = 0
    media_replaced: int = 0
    media_writes: tuple[MediaWrite, ...] = ()
    removed_media_paths: tuple[str, ...] = ()
    dropped_parts: tuple[str, ...] = ()
    vanish_cleared: int = 0
    fields_unlinked: int = 0


@dataclass(frozen=True)
class PatchReport:
    """CLI/API report emitted after dry-run or committed archive patching."""

    target: str
    dry_run: bool
    size_bytes: int
    before_stats: DocxStats
    after_stats: DocxStats
    inserted: int
    deleted: int
    comments_added: int
    applied: tuple[str, ...]
    comments_removed: int = 0
    tables_inserted: int = 0
    drawings_added: int = 0
    drawings_removed: int = 0
    omath_removed: int = 0
    ole_objects_removed: int = 0
    media_replaced: int = 0
    media_removed: int = 0
    vanish_cleared: int = 0
    fields_unlinked: int = 0
