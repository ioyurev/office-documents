"""Shared ZIP archive I/O, lock-file detection, and integrity checks for OOXML."""

from __future__ import annotations

import zipfile
from dataclasses import dataclass
from pathlib import PurePosixPath
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from collections.abc import Mapping
    from pathlib import Path


class OoxmlArchiveError(RuntimeError):
    """Raised when an OOXML ZIP container fails safety or integrity validation."""


@dataclass(frozen=True)
class ZipEntry:
    """In-memory ZIP member preserving its original ZipInfo metadata."""

    info: zipfile.ZipInfo
    data: bytes


def find_office_lock(target: Path) -> Path | None:
    """Return an adjacent Office lock file (~$...) path if present, else None."""
    lock_full = target.parent / f"~${target.name}"
    if lock_full.exists():
        return lock_full
    lock_short = target.parent / f"~${target.name[2:]}"
    if lock_short.exists():
        return lock_short
    return None


def _validate_zip_member_name(member_name: str) -> None:
    normalized = member_name.replace("\\", "/")
    posix_path = PurePosixPath(normalized)
    if normalized.startswith("/") or posix_path.is_absolute() or ".." in posix_path.parts:
        raise OoxmlArchiveError(f"Unsafe ZIP member path blocked: {member_name!r}")


def read_zip_entries(archive_path: Path) -> dict[str, ZipEntry]:
    """Read all ZIP members into memory after blocking unsafe member paths."""
    with zipfile.ZipFile(archive_path, "r") as zf:
        entries: dict[str, ZipEntry] = {}
        for info in zf.infolist():
            _validate_zip_member_name(info.filename)
            entries[info.filename] = ZipEntry(info=info, data=zf.read(info.filename))
    return entries


def write_zip_entries(
    out_path: Path,
    entries: Mapping[str, ZipEntry],
    *,
    overrides: Mapping[str, bytes] | None = None,
    added: Mapping[str, bytes] | None = None,
    dropped: frozenset[str] = frozenset(),
) -> None:
    """Write a ZIP archive preserving original ZipInfo metadata for unchanged members."""
    effective_overrides = overrides if overrides is not None else {}
    effective_added = added if added is not None else {}
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for fname, entry in entries.items():
            if fname in dropped:
                continue
            data = effective_overrides.get(fname, entry.data)
            new_info = zipfile.ZipInfo(filename=fname, date_time=entry.info.date_time)
            new_info.compress_type = entry.info.compress_type
            new_info.external_attr = entry.info.external_attr
            zout.writestr(new_info, data)
        for fname, data in effective_added.items():
            if fname in entries or fname in dropped:
                continue
            _validate_zip_member_name(fname)
            zout.writestr(fname, data)


def verify_zip_integrity(archive_path: Path) -> None:
    """Verify CRC and structure of all ZIP entries in archive_path."""
    with zipfile.ZipFile(archive_path, "r") as zchk:
        bad = zchk.testzip()
        if bad is not None:
            raise OoxmlArchiveError(f"Corrupted ZIP entry in candidate archive: {bad}")
