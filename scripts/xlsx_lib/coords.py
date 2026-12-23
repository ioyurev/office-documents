"""SpreadsheetML XML namespaces and cell coordinate utilities."""

from __future__ import annotations

import re

from xlsx_lib.models import CellCoord, QualifiedCellRef, XlsxPatchError

SML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

SML = f"{{{SML_NS}}}"
REL = f"{{{REL_NS}}}"
PKG_REL = f"{{{PKG_REL_NS}}}"
X14 = f"{{{X14_NS}}}"

EXCEL_ERROR_TOKENS = frozenset(
    {
        "#REF!",
        "#DIV/0!",
        "#VALUE!",
        "#NAME?",
        "#N/A",
        "#NUM!",
        "#NULL!",
    }
)

_CELL_REF_RE = re.compile(r"^\$?([A-Za-z]+)\$?(\d+)$")
_ALPHA_BASE = 26


def col_letters_to_index(col: str) -> int:
    """Convert Excel column letters (e.g. 'A', 'AA') to a 1-based column index."""
    cleaned = col.strip().upper()
    if not cleaned or not cleaned.isalpha():
        raise XlsxPatchError(f"Invalid Excel column letters: {col!r}")
    index = 0
    for ch in cleaned:
        index = index * _ALPHA_BASE + (ord(ch) - ord("A") + 1)
    return index


def split_cell_coord(ref: str) -> CellCoord:
    """Parse an A1-style cell reference into a normalized CellCoord."""
    match = _CELL_REF_RE.match(ref.strip())
    if match is None:
        raise XlsxPatchError(f"Invalid Excel cell reference: {ref!r}")
    col = match.group(1).upper()
    row = int(match.group(2))
    if row <= 0:
        raise XlsxPatchError(f"Excel row index must be positive: {ref!r}")
    return CellCoord(col=col, row=row, ref=f"{col}{row}")


_MIN_QUOTED_SHEET_LEN = 2


def parse_qualified_cell_ref(qualified: str) -> QualifiedCellRef:
    """Parse 'Sheet!A1' (optionally single-quoted sheet name) into QualifiedCellRef."""
    sep_idx = qualified.rfind("!")
    if sep_idx < 0:
        raise XlsxPatchError(f"Expected 'Sheet!Cell' reference, got: {qualified!r}")
    sheet_part = qualified[:sep_idx]
    cell_part = qualified[sep_idx + 1 :]
    sheet_name = sheet_part.strip()
    if (
        len(sheet_name) >= _MIN_QUOTED_SHEET_LEN
        and sheet_name.startswith("'")
        and sheet_name.endswith("'")
    ):
        sheet_name = sheet_name[1:-1].replace("''", "'")
    if not sheet_name:
        raise XlsxPatchError(f"Empty sheet name in reference: {qualified!r}")
    coord = split_cell_coord(cell_part)
    return QualifiedCellRef(sheet=sheet_name, cell=coord.ref)


def quote_sheet_name(name: str) -> str:
    """Quote an Excel sheet name if it contains spaces or formula punctuation."""
    escaped = name.replace("'", "''")
    if re.fullmatch(r"[A-Za-z0-9_]+", name):
        return escaped
    return f"'{escaped}'"
