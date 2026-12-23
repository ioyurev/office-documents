"""Data contracts, enums, and domain errors for xlsx_lib."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import StrEnum


class XlsxOutputFormat(StrEnum):
    """CLI output format for inspection and patch reports."""

    JSON = "json"
    MARKDOWN = "markdown"


class CellValueKind(StrEnum):
    """Supported cell write payload kinds for lossless .xlsx patching."""

    STRING = "string"
    NUMBER = "number"
    FORMULA = "formula"
    BOOL = "bool"
    CLEAR = "clear"


class RecalcMode(StrEnum):
    """Formula cache recalculation strategy after lossless patching."""

    NONE = "none"
    LIBREOFFICE = "libreoffice"
    AUTO = "auto"


class XlsxPatchError(RuntimeError):
    """Base domain error for .xlsx OOXML processing failures."""


class XlsxLockError(XlsxPatchError):
    """Raised when a Microsoft Excel lock file (~$...) is present."""


class SheetNotFoundError(XlsxPatchError):
    """Raised when a manifest targets a worksheet missing from workbook.xml."""


class RecalcError(XlsxPatchError):
    """Raised when headless formula recalculation fails or is unavailable."""


class InvariantViolationError(XlsxPatchError):
    """Raised when post-patch archive or XML invariant assertions fail."""


@dataclass(frozen=True)
class CellCoord:
    """Parsed spreadsheet cell coordinate."""

    col: str
    row: int
    ref: str


@dataclass(frozen=True)
class QualifiedCellRef:
    """Sheet-qualified cell reference parsed from 'Sheet!A1'."""

    sheet: str
    cell: str


@dataclass(frozen=True)
class CellWriteSpec:
    """Single cell write instruction for a worksheet."""

    sheet: str
    cell: str
    kind: CellValueKind
    value: str | None = None
    copy_style_from: str | None = None


@dataclass(frozen=True)
class PrintAreaSpec:
    """Worksheet Print_Area override."""

    sheet: str
    range_ref: str


@dataclass(frozen=True)
class CalcOptionsSpec:
    """Workbook calculation and formula cache directives."""

    full_calc_on_load: bool = False
    clear_formula_cache_sheets: tuple[str, ...] = ()


@dataclass(frozen=True)
class XlsxAssertionsSpec:
    """Post-patch structural and value invariants."""

    max_formula_errors: int = 0
    preserve_x14_validations: bool = True
    preserve_printer_settings: bool = True
    preserve_sheets: bool = True
    expected_values: dict[str, str] = field(default_factory=dict)


@dataclass(frozen=True)
class XlsxPatchManifest:
    """Validated top-level .xlsx patch manifest."""

    writes: tuple[CellWriteSpec, ...] = ()
    print_areas: tuple[PrintAreaSpec, ...] = ()
    calc_options: CalcOptionsSpec = field(default_factory=CalcOptionsSpec)
    recalc_mode: RecalcMode = RecalcMode.NONE
    recalc_timeout_s: int = 60
    assertions: XlsxAssertionsSpec = field(default_factory=XlsxAssertionsSpec)


@dataclass(frozen=True)
class RecalcOutcome:
    """Summary of formula recalculation executed during patching."""

    ran: bool
    engine: str
    duration_s: float
    updated_cells: int
    note: str


@dataclass(frozen=True)
class XlsxPatchReport:
    """CLI/API report emitted after dry-run or committed .xlsx patching."""

    target: str
    dry_run: bool
    size_bytes: int
    cells_written: int
    print_areas_updated: int
    x14_validations_before: int
    x14_validations_after: int
    printer_settings_before: int
    printer_settings_after: int
    formula_errors_after: int
    recalc: RecalcOutcome


@dataclass(frozen=True)
class SheetRef:
    """Mapping from workbook sheet metadata to its worksheet XML archive path."""

    name: str
    sheet_id: str
    state: str
    xml_path: str


@dataclass(frozen=True)
class FormulaErrorInfo:
    """Single detected Excel formula error cell."""

    sheet: str
    cell: str
    token: str


@dataclass(frozen=True)
class SheetInfo:
    """Read-only structural summary of one worksheet."""

    name: str
    sheet_id: str
    state: str
    xml_path: str
    max_row: int
    max_col: int
    formula_count: int
    formula_error_count: int
    std_validation_count: int
    x14_validation_count: int
    ext_lst_count: int
    merged_cell_count: int
    print_area: str | None


@dataclass(frozen=True)
class XlsxInspectReport:
    """Full read-only inspection report for an .xlsx workbook."""

    target: str
    size_bytes: int
    sheets: tuple[SheetInfo, ...]
    defined_names: dict[str, str] = field(default_factory=dict)
    calc_pr_attrs: dict[str, str] = field(default_factory=dict)
    printer_settings: tuple[str, ...] = ()
    formula_errors: tuple[FormulaErrorInfo, ...] = ()
    has_vba: bool = False
    has_pivot_tables: bool = False
    has_charts: bool = False
    has_external_links: bool = False
    total_x14_validations: int = 0
