"""Mutable Shell for atomic .docx ZIP archive reading, patching, and media cleanup."""

from __future__ import annotations

import shutil
import tempfile
import zipfile
from dataclasses import asdict, dataclass
from datetime import UTC, datetime
from pathlib import Path
from typing import TYPE_CHECKING

from docx_lib.models import (
    DocxLockError,
    InvariantViolationError,
    MediaInput,
    OoxmlParts,
    PatchManifest,
    PatchOp,
    PatchReport,
)
from docx_lib.patcher import patch_ooxml_parts

if TYPE_CHECKING:
    from docx_lib.models import OoxmlPatchOutcome


@dataclass(frozen=True)
class _ZipEntry:
    info: zipfile.ZipInfo
    data: bytes


@dataclass(frozen=True)
class ApplyOptions:
    """Execution options for applying a PatchManifest to a .docx archive on disk."""

    candidate_path: Path | None = None
    dry_run: bool = False
    timestamp_iso: str | None = None
    manifest_dir: Path | None = None


def _resolve_media_file(raw_path: str, *, manifest_dir: Path | None) -> Path:
    raw_p = Path(raw_path)
    if raw_p.is_absolute():
        return raw_p
    if manifest_dir is not None and (manifest_dir / raw_p).is_file():
        return manifest_dir / raw_p
    return raw_p


def _load_media_inputs(
    manifest: PatchManifest,
    *,
    manifest_dir: Path | None,
) -> dict[str, MediaInput]:
    loaded: dict[str, MediaInput] = {}
    for spec in manifest.edits:
        if spec.op is not PatchOp.REPLACE_MEDIA or spec.media_path is None:
            continue
        resolved_p = _resolve_media_file(spec.media_path, manifest_dir=manifest_dir)
        if not resolved_p.is_file():
            raise FileNotFoundError(
                f"Edit {spec.edit_id}: replacement media file not found: {resolved_p}"
            )
        ext = resolved_p.suffix.lower()
        if not ext:
            raise ValueError(
                f"Edit {spec.edit_id}: replacement media file has no extension: {resolved_p}"
            )
        svg_bytes: bytes | None = None
        if spec.svg_path is not None:
            resolved_svg = _resolve_media_file(spec.svg_path, manifest_dir=manifest_dir)
            if not resolved_svg.is_file():
                raise FileNotFoundError(
                    f"Edit {spec.edit_id}: replacement SVG file not found: {resolved_svg}"
                )
            if resolved_svg.suffix.lower() != ".svg":
                raise ValueError(
                    f"Edit {spec.edit_id}: 'svg_path' must point to a .svg file: {resolved_svg}"
                )
            svg_bytes = resolved_svg.read_bytes()
        loaded[spec.edit_id] = MediaInput(
            extension=ext,
            data=resolved_p.read_bytes(),
            svg_data=svg_bytes,
        )
    return loaded


def _write_and_verify_candidate(
    cand_out: Path,
    entries: dict[str, _ZipEntry],
    updated_bytes: dict[str, bytes],
    outcome: OoxmlPatchOutcome,
    expected_media: list[str],
) -> None:
    dropped_media = set(outcome.removed_media_paths)
    with zipfile.ZipFile(cand_out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for fname, entry in entries.items():
            if fname in dropped_media:
                continue
            data = updated_bytes.get(fname, entry.data)
            new_info = zipfile.ZipInfo(filename=fname, date_time=entry.info.date_time)
            new_info.compress_type = entry.info.compress_type
            new_info.external_attr = entry.info.external_attr
            zout.writestr(new_info, data)
        if outcome.parts.comments_xml is not None and "word/comments.xml" not in entries:
            zout.writestr("word/comments.xml", outcome.parts.comments_xml)
        for mw in outcome.media_writes:
            if mw.archive_path not in entries:
                zout.writestr(mw.archive_path, mw.data)

    with zipfile.ZipFile(cand_out, "r") as zchk:
        bad = zchk.testzip()
        if bad is not None:
            raise InvariantViolationError(f"Corrupted ZIP entry in candidate archive: {bad}")
        chk_media = sorted(k for k in zchk.namelist() if k.startswith("word/media/"))
        if chk_media != expected_media:
            raise InvariantViolationError(
                "Media file list mismatch during archive repackaging: "
                f"expected {expected_media}, got {chk_media}."
            )


def apply_patch(
    target_docx: Path,
    manifest: PatchManifest,
    *,
    options: ApplyOptions | None = None,
) -> PatchReport:
    """Apply a PatchManifest to a .docx archive on disk with candidate validation."""
    opts = options if options is not None else ApplyOptions()
    if not target_docx.is_file():
        raise FileNotFoundError(f"Target .docx not found: {target_docx}")
    lock_short = target_docx.parent / f"~${target_docx.name[2:]}"
    lock_full = target_docx.parent / f"~${target_docx.name}"
    if lock_short.exists() or lock_full.exists():
        raise DocxLockError(
            f"Word lock file (~$...) detected next to {target_docx.name}. "
            "Close the document in Microsoft Word before patching."
        )

    media_inputs = _load_media_inputs(manifest, manifest_dir=opts.manifest_dir)

    with zipfile.ZipFile(target_docx, "r") as zf:
        entries = {
            info.filename: _ZipEntry(info=info, data=zf.read(info.filename))
            for info in zf.infolist()
        }

    before_media = sorted(k for k in entries if k.startswith("word/media/"))
    comm_entry = entries.get("word/comments.xml")
    styles_entry = entries.get("word/styles.xml")
    extra_rels = tuple(
        entry.data
        for name, entry in entries.items()
        if name.startswith("word/")
        and name.endswith(".rels")
        and name != "word/_rels/document.xml.rels"
    )
    in_parts = OoxmlParts(
        document_xml=entries["word/document.xml"].data,
        content_types_xml=entries["[Content_Types].xml"].data,
        rels_xml=entries["word/_rels/document.xml.rels"].data,
        comments_xml=comm_entry.data if comm_entry is not None else None,
        styles_xml=styles_entry.data if styles_entry is not None else None,
    )

    effective_ts = (
        opts.timestamp_iso
        if opts.timestamp_iso is not None
        else datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
    )
    outcome = patch_ooxml_parts(
        in_parts,
        manifest,
        timestamp_iso=effective_ts,
        media_inputs=media_inputs,
        extra_rels_xmls=extra_rels,
    )

    updated_bytes: dict[str, bytes] = {
        "word/document.xml": outcome.parts.document_xml,
        "[Content_Types].xml": outcome.parts.content_types_xml,
        "word/_rels/document.xml.rels": outcome.parts.rels_xml,
    }
    if outcome.parts.comments_xml is not None:
        updated_bytes["word/comments.xml"] = outcome.parts.comments_xml
    if outcome.parts.styles_xml is not None:
        updated_bytes["word/styles.xml"] = outcome.parts.styles_xml
    for mw in outcome.media_writes:
        updated_bytes[mw.archive_path] = mw.data

    expected_media = sorted(
        (set(before_media) - set(outcome.removed_media_paths))
        | {mw.archive_path for mw in outcome.media_writes}
    )

    own_tmp_dir: tempfile.TemporaryDirectory[str] | None = None
    if opts.candidate_path is None:
        own_tmp_dir = tempfile.TemporaryDirectory(prefix="docx_patch_")
        cand_out = Path(own_tmp_dir.name) / "candidate.docx"
    else:
        cand_out = opts.candidate_path
        cand_out.parent.mkdir(parents=True, exist_ok=True)

    try:
        _write_and_verify_candidate(cand_out, entries, updated_bytes, outcome, expected_media)
        if not opts.dry_run:
            shutil.copyfile(cand_out, target_docx)

        return PatchReport(
            target=str(target_docx),
            dry_run=opts.dry_run,
            size_bytes=target_docx.stat().st_size,
            before_stats=outcome.before_stats,
            after_stats=outcome.after_stats,
            inserted=outcome.inserted,
            deleted=outcome.deleted,
            comments_added=outcome.comments_added,
            applied=outcome.applied,
            comments_removed=outcome.comments_removed,
            tables_inserted=outcome.tables_inserted,
            drawings_added=outcome.drawings_added,
            drawings_removed=outcome.drawings_removed,
            omath_removed=outcome.omath_removed,
            ole_objects_removed=outcome.ole_objects_removed,
            media_replaced=outcome.media_replaced,
            media_removed=len(outcome.removed_media_paths),
        )
    finally:
        if own_tmp_dir is not None:
            own_tmp_dir.cleanup()


def render_report_markdown(report: PatchReport) -> str:
    """Format a PatchReport as human-readable Markdown."""
    mode = "DRY-RUN" if report.dry_run else "COMMITTED"
    lines = [
        f"# DOCX PATCH REPORT ({mode})",
        "",
        f"Target: {report.target}",
        f"Target size (bytes): {report.size_bytes}",
        f"Before: {asdict(report.before_stats)}",
        f"After:  {asdict(report.after_stats)}",
        (
            f"Inserted: {report.inserted}, Deleted: {report.deleted}, "
            f"Tables inserted: {report.tables_inserted}, "
            f"Drawings removed: {report.drawings_removed}, "
            f"oMath removed: {report.omath_removed}, "
            f"Media replaced: {report.media_replaced}, "
            f"Media removed: {report.media_removed}, "
            f"Comments added: {report.comments_added}, "
            f"Comments removed: {report.comments_removed}"
        ),
        "",
        "## Applied edits",
        *report.applied,
    ]
    return "\n".join(lines)
