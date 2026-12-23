"""SpreadsheetML XML namespaces and cell coordinate utilities."""

from __future__ import annotations

import re

from xlsx_lib.models import CellCoord, XlsxPatchError

SML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"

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
