"""Mutable Shell for atomic lossless .pptx patching and integrity verification."""

from __future__ import annotations

import shutil
import tempfile
from dataclasses import dataclass
from pathlib import Path

from ooxml_common.archive import (
    OoxmlArchiveError,
    find_office_lock,
    read_zip_entries,
    verify_zip_integrity,
    write_zip_entries,
)

from pptx_lib.inspector import resolve_slide_paths
from pptx_lib.models import (
    InvariantViolationError,
    PptxLockError,
    PptxPatchManifest,
    PptxPatchReport,
)
from pptx_lib.patcher import apply_manifest_to_entries


@dataclass(frozen=True)
class PptxApplyOptions:
    """Execution options for applying a PptxPatchManifest on disk."""

    candidate_path: Path | None = None
    dry_run: bool = False


def apply_patch(
    target_pptx: Path,
    manifest: PptxPatchManifest,
    *,
    options: PptxApplyOptions | None = None,
) -> PptxPatchReport:
    """Apply a PptxPatchManifest losslessly to a .pptx archive on disk."""
    opts = options if options is not None else PptxApplyOptions()
    if not target_pptx.is_file():
        raise FileNotFoundError(f"Target .pptx not found: {target_pptx}")
    if find_office_lock(target_pptx) is not None:
        raise PptxLockError(
            f"PowerPoint lock file (~$...) detected next to {target_pptx.name}. "
            "Close the presentation in Microsoft PowerPoint before patching."
        )

    entries = read_zip_entries(target_pptx)
    slides_before = resolve_slide_paths(entries)
    media_before = sorted(n for n in entries if n.startswith("ppt/media/"))
    outcome = apply_manifest_to_entries(entries, manifest)

    own_tmp: tempfile.TemporaryDirectory[str] | None = None
    if opts.candidate_path is None:
        own_tmp = tempfile.TemporaryDirectory(prefix="pptx_patch_")
        cand_out = Path(own_tmp.name) / "candidate.pptx"
    else:
        cand_out = opts.candidate_path
        cand_out.parent.mkdir(parents=True, exist_ok=True)

    try:
        write_zip_entries(cand_out, entries, overrides=outcome.overrides)
        try:
            verify_zip_integrity(cand_out)
        except OoxmlArchiveError as exc:
            raise InvariantViolationError(str(exc)) from exc

        after_entries = read_zip_entries(cand_out)
        slides_after = resolve_slide_paths(after_entries)
        media_after = sorted(n for n in after_entries if n.startswith("ppt/media/"))
        if manifest.assertions.preserve_slide_order and slides_after != slides_before:
            raise InvariantViolationError("Slide order changed unexpectedly during patching.")
        if manifest.assertions.preserve_media and media_after != media_before:
            raise InvariantViolationError("Media file set changed unexpectedly during patching.")

        if not opts.dry_run:
            shutil.copyfile(cand_out, target_pptx)
        return PptxPatchReport(
            target=str(target_pptx),
            dry_run=opts.dry_run,
            size_bytes=target_pptx.stat().st_size,
            slides_count=outcome.slides_count,
            replacements_applied=outcome.replacements_applied,
            notes_updated=outcome.notes_updated,
            media_count_before=len(media_before),
            media_count_after=len(media_after),
            applied=outcome.applied,
        )
    finally:
        if own_tmp is not None:
            own_tmp.cleanup()


def render_patch_report_markdown(report: PptxPatchReport) -> str:
    """Format a PptxPatchReport as human-readable Markdown."""
    mode = "DRY-RUN" if report.dry_run else "COMMITTED"
    lines = [
        f"# PPTX PATCH REPORT ({mode})",
        "",
        f"Target: {report.target}",
        f"Size (bytes): {report.size_bytes}",
        (
            f"Slides: {report.slides_count}, Replacements: {report.replacements_applied}, "
            f"Notes updated: {report.notes_updated}, "
            f"Media: {report.media_count_before} -> {report.media_count_after}"
        ),
        "",
        "## Applied edits",
        *report.applied,
    ]
    return "\n".join(lines)
