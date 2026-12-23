"""Data contracts, enums, and domain errors for xlsx_lib."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import StrEnum


class XlsxOutputFormat(StrEnum):
    """CLI output format for inspection reports."""

    JSON = "json"
    MARKDOWN = "markdown"


class XlsxPatchError(RuntimeError):
    """Base domain error for .xlsx OOXML processing failures."""


class XlsxLockError(XlsxPatchError):
    """Raised when a Microsoft Excel lock file (~$...) is present."""


@dataclass(frozen=True)
class CellCoord:
    """Parsed spreadsheet cell coordinate."""

    col: str
    row: int
    ref: str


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
