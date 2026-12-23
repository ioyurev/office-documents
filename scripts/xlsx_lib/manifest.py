"""JSON manifest parser and validator for lossless .xlsx patching."""

from __future__ import annotations

import json
import re
from typing import TYPE_CHECKING

from xlsx_lib.coords import parse_qualified_cell_ref, split_cell_coord
from xlsx_lib.models import (
    CalcOptionsSpec,
    CellValueKind,
    CellWriteSpec,
    PrintAreaSpec,
    RecalcMode,
    XlsxAssertionsSpec,
    XlsxPatchManifest,
)

if TYPE_CHECKING:
    from pathlib import Path

_RANGE_REF_RE = re.compile(r"^\$?[A-Za-z]+\$?\d+:\$?[A-Za-z]+\$?\d+$")


def _parse_cell_value(raw_val: object, *, kind: CellValueKind, idx: int) -> str | None:
    if kind is CellValueKind.CLEAR:
        if raw_val is not None:
            raise ValueError(f"Write #{idx}: kind='clear' must not provide a 'value'.")
        return None
    if raw_val is None:
        raise ValueError(f"Write #{idx}: kind='{kind.value}' requires a non-null 'value'.")
    if kind is CellValueKind.BOOL:
        if isinstance(raw_val, bool):
            return "1" if raw_val else "0"
        if isinstance(raw_val, str) and raw_val.strip().lower() in {"true", "false", "1", "0"}:
            return "1" if raw_val.strip().lower() in {"true", "1"} else "0"
        raise ValueError(f"Write #{idx}: invalid bool value {raw_val!r}.")
    if isinstance(raw_val, bool):
        raise TypeError(f"Write #{idx}: bool payload is only valid with kind='bool'.")
    if isinstance(raw_val, (int, float, str)):
        return str(raw_val)
    raise TypeError(f"Write #{idx}: unsupported value type {type(raw_val).__name__}.")


def _parse_writes(raw_writes: object) -> tuple[CellWriteSpec, ...]:
    if raw_writes is None:
        return ()
    if not isinstance(raw_writes, list):
        raise TypeError("Manifest 'writes' must be a list.")
    parsed: list[CellWriteSpec] = []
    for idx, item in enumerate(raw_writes):
        if not isinstance(item, dict):
            raise TypeError(f"Write #{idx} must be a JSON object.")
        sheet = str(item.get("sheet", "")).strip()
        if not sheet:
            raise ValueError(f"Write #{idx}: 'sheet' must be a non-empty string.")
        coord = split_cell_coord(str(item.get("cell", "")))
        kind = CellValueKind(str(item.get("kind", "")))
        value = _parse_cell_value(item.get("value"), kind=kind, idx=idx)
        style_raw = item.get("copy_style_from")
        style_ref = split_cell_coord(str(style_raw)).ref if style_raw is not None else None
        parsed.append(
            CellWriteSpec(
                sheet=sheet,
                cell=coord.ref,
                kind=kind,
                value=value,
                copy_style_from=style_ref,
            )
        )
    return tuple(parsed)


def _parse_print_areas(raw_areas: object) -> tuple[PrintAreaSpec, ...]:
    if raw_areas is None:
        return ()
    if not isinstance(raw_areas, list):
        raise TypeError("Manifest 'print_areas' must be a list.")
    out: list[PrintAreaSpec] = []
    for idx, item in enumerate(raw_areas):
        if not isinstance(item, dict):
            raise TypeError(f"Print area #{idx} must be a JSON object.")
        sheet = str(item.get("sheet", "")).strip()
        range_ref = str(item.get("range", "")).strip()
        if not sheet or not _RANGE_REF_RE.match(range_ref):
            raise ValueError(
                f"Print area #{idx}: requires non-empty 'sheet' and A1:B2 'range', got {item!r}."
            )
        out.append(PrintAreaSpec(sheet=sheet, range_ref=range_ref))
    return tuple(out)


def _parse_calc_options(raw_opts: object) -> CalcOptionsSpec:
    if raw_opts is None:
        return CalcOptionsSpec()
    if not isinstance(raw_opts, dict):
        raise TypeError("Manifest 'calc_options' must be a JSON object.")
    raw_clear = raw_opts.get("clear_formula_cache_sheets", [])
    if not isinstance(raw_clear, list):
        raise TypeError("'calc_options.clear_formula_cache_sheets' must be a list.")
    return CalcOptionsSpec(
        full_calc_on_load=bool(raw_opts.get("full_calc_on_load", False)),
        clear_formula_cache_sheets=tuple(str(s) for s in raw_clear),
    )


def _parse_assertions(raw_assert: object) -> XlsxAssertionsSpec:
    if raw_assert is None:
        return XlsxAssertionsSpec()
    if not isinstance(raw_assert, dict):
        raise TypeError("Manifest 'assertions' must be a JSON object.")
    max_err = raw_assert.get("max_formula_errors", 0)
    if not isinstance(max_err, int) or isinstance(max_err, bool) or max_err < 0:
        raise ValueError("'assertions.max_formula_errors' must be a non-negative integer.")
    exp_raw = raw_assert.get("expected_values", {})
    if not isinstance(exp_raw, dict):
        raise TypeError("'assertions.expected_values' must be a JSON object.")
    expected_values: dict[str, str] = {}
    for qref, val in exp_raw.items():
        parsed_ref = parse_qualified_cell_ref(str(qref))
        expected_values[f"{parsed_ref.sheet}!{parsed_ref.cell}"] = str(val)
    return XlsxAssertionsSpec(
        max_formula_errors=max_err,
        preserve_x14_validations=bool(raw_assert.get("preserve_x14_validations", True)),
        preserve_printer_settings=bool(raw_assert.get("preserve_printer_settings", True)),
        preserve_sheets=bool(raw_assert.get("preserve_sheets", True)),
        expected_values=expected_values,
    )


def parse_manifest_data(raw: object) -> XlsxPatchManifest:
    """Validate and deserialize raw JSON object into an XlsxPatchManifest."""
    if not isinstance(raw, dict):
        raise TypeError("Manifest root must be a JSON object.")
    writes = _parse_writes(raw.get("writes"))
    print_areas = _parse_print_areas(raw.get("print_areas"))
    calc_options = _parse_calc_options(raw.get("calc_options"))
    recalc_mode = RecalcMode(str(raw.get("recalc_mode", RecalcMode.NONE.value)))
    timeout_raw = raw.get("recalc_timeout_s", 60)
    if not isinstance(timeout_raw, int) or isinstance(timeout_raw, bool) or timeout_raw <= 0:
        raise ValueError("'recalc_timeout_s' must be a positive integer.")
    assertions = _parse_assertions(raw.get("assertions"))
    return XlsxPatchManifest(
        writes=writes,
        print_areas=print_areas,
        calc_options=calc_options,
        recalc_mode=recalc_mode,
        recalc_timeout_s=timeout_raw,
        assertions=assertions,
    )


def load_manifest(path: Path) -> XlsxPatchManifest:
    """Load and validate an XlsxPatchManifest from a JSON file on disk."""
    raw: object = json.loads(path.read_text(encoding="utf-8"))
    return parse_manifest_data(raw)
