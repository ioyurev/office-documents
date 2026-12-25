"""Mutable Shell for atomic lossless .xlsx patching, recalc merging, and assertions."""

from __future__ import annotations

import shutil
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING

from ooxml_common.archive import (
    OoxmlArchiveError,
    ZipEntry,
    find_office_lock,
    read_zip_entries,
    verify_zip_integrity,
    write_zip_entries,
)
from ooxml_common.libreoffice import find_soffice_binary
from ooxml_common.xml_utils import parse_xml_bytes, serialize_xml

from xlsx_lib.coords import parse_qualified_cell_ref
from xlsx_lib.inspector import (
    extract_cell_text,
    inspect_xlsx_entries,
    read_shared_strings,
    resolve_sheet_map,
)
from xlsx_lib.models import (
    InvariantViolationError,
    RecalcMode,
    RecalcOutcome,
    XlsxInspectReport,
    XlsxLockError,
    XlsxPatchManifest,
    XlsxPatchReport,
)
from xlsx_lib.patcher import apply_manifest_to_entries, merge_recalc_values, set_full_calc_on_load
from xlsx_lib.recalc import run_libreoffice_recalc

if TYPE_CHECKING:
    from collections.abc import Mapping


@dataclass(frozen=True)
class XlsxApplyOptions:
    """Execution options for applying an XlsxPatchManifest on disk."""

    candidate_path: Path | None = None
    dry_run: bool = False
    recalc_override: RecalcMode | None = None


def _run_recalc_step(
    entries: Mapping[str, ZipEntry],
    overrides: dict[str, bytes],
    *,
    mode: RecalcMode,
    timeout_s: int,
) -> RecalcOutcome:
    if mode is RecalcMode.NONE:
        return RecalcOutcome(
            ran=False, engine="none", duration_s=0.0, updated_cells=0, note="skipped"
        )
    soffice = find_soffice_binary()
    if soffice is None and mode is RecalcMode.AUTO:
        wb_base = overrides.get("xl/workbook.xml", entries["xl/workbook.xml"].data)
        wb_root = parse_xml_bytes(wb_base)
        set_full_calc_on_load(wb_root, enabled=True)
        overrides["xl/workbook.xml"] = serialize_xml(wb_root)
        return RecalcOutcome(
            ran=False,
            engine="fullCalcOnLoad",
            duration_s=0.0,
            updated_cells=0,
            note="LibreOffice unavailable; set fullCalcOnLoad=1",
        )
    with tempfile.TemporaryDirectory(prefix="xlsx_recalc_") as tmp_str:
        recalc_res = run_libreoffice_recalc(
            entries,
            overrides,
            timeout_s=timeout_s,
            work_dir=Path(tmp_str),
            soffice_path=soffice,
        )
        updated = merge_recalc_values(entries, overrides, recalc_res.entries)
    return RecalcOutcome(
        ran=True,
        engine=recalc_res.engine,
        duration_s=recalc_res.duration_s,
        updated_cells=updated,
        note="ok",
    )


def _check_expected_values(
    entries: Mapping[str, ZipEntry],
    expected_values: Mapping[str, str],
) -> None:
    if not expected_values:
        return
    shared = read_shared_strings(entries)
    by_name = {sh.name: sh.xml_path for sh in resolve_sheet_map(entries)}
    for qref, expected in expected_values.items():
        parsed = parse_qualified_cell_ref(qref)
        xml_path = by_name.get(parsed.sheet)
        if xml_path is None:
            raise InvariantViolationError(f"Expected value sheet missing: {parsed.sheet!r}")
        ws_root = parse_xml_bytes(entries[xml_path].data)
        actual: str | None = None
        for c_el in ws_root.iter():
            if (
                isinstance(c_el.tag, str)
                and c_el.tag.endswith("}c")
                and c_el.get("r") == parsed.cell
            ):
                actual = extract_cell_text(c_el, shared)
                break
        if actual != expected:
            raise InvariantViolationError(
                f"Assertion failed for {qref}: expected {expected!r}, got {actual!r}"
            )


def _verify_assertions(
    before: XlsxInspectReport,
    after: XlsxInspectReport,
    after_entries: Mapping[str, ZipEntry],
    manifest: XlsxPatchManifest,
) -> None:
    assertions = manifest.assertions
    if assertions.preserve_sheets:
        before_names = [s.name for s in before.sheets]
        after_names = [s.name for s in after.sheets]
        if before_names != after_names:
            raise InvariantViolationError(
                f"Sheet list changed: before={before_names}, after={after_names}"
            )
    if (
        assertions.preserve_x14_validations
        and after.total_x14_validations < before.total_x14_validations
    ):
        raise InvariantViolationError(
            "x14:dataValidation count dropped: "
            f"before={before.total_x14_validations}, after={after.total_x14_validations}"
        )
    if assertions.preserve_printer_settings and len(after.printer_settings) < len(
        before.printer_settings
    ):
        raise InvariantViolationError(
            "printerSettings count dropped: "
            f"before={len(before.printer_settings)}, after={len(after.printer_settings)}"
        )
    if len(after.formula_errors) > assertions.max_formula_errors:
        raise InvariantViolationError(
            f"Formula errors ({len(after.formula_errors)}) exceed "
            f"max_formula_errors ({assertions.max_formula_errors})"
        )
    _check_expected_values(after_entries, assertions.expected_values)


def apply_patch(
    target_xlsx: Path,
    manifest: XlsxPatchManifest,
    *,
    options: XlsxApplyOptions | None = None,
) -> XlsxPatchReport:
    """Apply an XlsxPatchManifest losslessly with optional headless recalculation."""
    opts = options if options is not None else XlsxApplyOptions()
    if not target_xlsx.is_file():
        raise FileNotFoundError(f"Target .xlsx not found: {target_xlsx}")
    if find_office_lock(target_xlsx) is not None:
        raise XlsxLockError(
            f"Excel lock file (~$...) detected next to {target_xlsx.name}. "
            "Close the workbook in Microsoft Excel before patching."
        )

    entries = read_zip_entries(target_xlsx)
    before_report = inspect_xlsx_entries(
        entries, target=str(target_xlsx), size_bytes=target_xlsx.stat().st_size
    )
    patch_out = apply_manifest_to_entries(entries, manifest)
    effective_mode = (
        opts.recalc_override if opts.recalc_override is not None else manifest.recalc_mode
    )
    recalc_out = _run_recalc_step(
        entries,
        patch_out.overrides,
        mode=effective_mode,
        timeout_s=manifest.recalc_timeout_s,
    )

    own_tmp: tempfile.TemporaryDirectory[str] | None = None
    if opts.candidate_path is None:
        own_tmp = tempfile.TemporaryDirectory(prefix="xlsx_patch_")
        cand_out = Path(own_tmp.name) / "candidate.xlsx"
    else:
        cand_out = opts.candidate_path
        cand_out.parent.mkdir(parents=True, exist_ok=True)

    try:
        write_zip_entries(
            cand_out,
            entries,
            overrides=patch_out.overrides,
            dropped=patch_out.dropped,
        )
        try:
            verify_zip_integrity(cand_out)
        except OoxmlArchiveError as exc:
            raise InvariantViolationError(str(exc)) from exc
        after_entries = read_zip_entries(cand_out)
        after_report = inspect_xlsx_entries(
            after_entries, target=str(target_xlsx), size_bytes=cand_out.stat().st_size
        )
        _verify_assertions(before_report, after_report, after_entries, manifest)
        if not opts.dry_run:
            shutil.copyfile(cand_out, target_xlsx)
        return XlsxPatchReport(
            target=str(target_xlsx),
            dry_run=opts.dry_run,
            size_bytes=target_xlsx.stat().st_size,
            cells_written=patch_out.cells_written,
            print_areas_updated=patch_out.print_areas_updated,
            x14_validations_before=before_report.total_x14_validations,
            x14_validations_after=after_report.total_x14_validations,
            printer_settings_before=len(before_report.printer_settings),
            printer_settings_after=len(after_report.printer_settings),
            formula_errors_after=len(after_report.formula_errors),
            recalc=recalc_out,
        )
    finally:
        if own_tmp is not None:
            own_tmp.cleanup()


def render_patch_report_markdown(report: XlsxPatchReport) -> str:
    """Format an XlsxPatchReport as human-readable Markdown."""
    mode = "DRY-RUN" if report.dry_run else "COMMITTED"
    return "\n".join(
        [
            f"# XLSX PATCH REPORT ({mode})",
            "",
            f"Target: {report.target}",
            f"Size (bytes): {report.size_bytes}",
            f"Cells written: {report.cells_written}, Print areas updated: {report.print_areas_updated}",
            (
                f"x14 validations: {report.x14_validations_before} -> {report.x14_validations_after}, "
                f"printerSettings: {report.printer_settings_before} -> {report.printer_settings_after}, "
                f"formula errors: {report.formula_errors_after}"
            ),
            (
                f"Recalc: ran={report.recalc.ran}, engine={report.recalc.engine}, "
                f"updated_cells={report.recalc.updated_cells}, "
                f"duration_s={report.recalc.duration_s:.3f}, note={report.recalc.note}"
            ),
        ]
    )
