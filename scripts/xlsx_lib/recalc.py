"""Windows-safe headless LibreOffice formula recalculation on temporary copies."""

from __future__ import annotations

import shutil
import subprocess
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING

from ooxml_common.archive import ZipEntry, read_zip_entries, write_zip_entries
from ooxml_common.xml_utils import parse_xml_bytes, serialize_xml

from xlsx_lib.inspector import resolve_sheet_map
from xlsx_lib.models import RecalcError
from xlsx_lib.patcher import clear_formula_caches

if TYPE_CHECKING:
    from collections.abc import Mapping


@dataclass(frozen=True)
class LoRecalcResult:
    """Recalculated workbook archive entries produced by headless LibreOffice."""

    entries: dict[str, ZipEntry]
    engine: str
    duration_s: float


def find_soffice_binary() -> Path | None:
    """Locate console-subsystem LibreOffice launcher (soffice.com on Windows)."""
    if sys.platform == "win32":
        from_path = shutil.which("soffice.com")
        if from_path is not None:
            return Path(from_path)
        for candidate in (
            Path(r"C:\Program Files\LibreOffice\program\soffice.com"),
            Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.com"),
        ):
            if candidate.is_file():
                return candidate
        return None

    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found is not None:
            return Path(found)
    mac_path = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    return mac_path if mac_path.is_file() else None


def _prepare_cache_cleared_copy(
    entries: Mapping[str, ZipEntry],
    overrides: Mapping[str, bytes],
    tmp_input: Path,
) -> None:
    merged_overrides = dict(overrides)
    for sh in resolve_sheet_map(entries):
        base_data = merged_overrides.get(sh.xml_path, entries[sh.xml_path].data)
        ws_root = parse_xml_bytes(base_data)
        if clear_formula_caches(ws_root) > 0:
            merged_overrides[sh.xml_path] = serialize_xml(ws_root)
    write_zip_entries(tmp_input, entries, overrides=merged_overrides)


def run_libreoffice_recalc(
    entries: Mapping[str, ZipEntry],
    overrides: Mapping[str, bytes],
    *,
    timeout_s: int,
    work_dir: Path,
    soffice_path: Path | None = None,
) -> LoRecalcResult:
    """Recalculate all formulas on a temp copy without opening any GUI window."""
    soffice = soffice_path if soffice_path is not None else find_soffice_binary()
    if soffice is None:
        raise RecalcError("LibreOffice console launcher (soffice.com / soffice) not found.")

    tmp_input = work_dir / "input.xlsx"
    out_dir = work_dir / "out"
    profile_dir = work_dir / "profile"
    out_dir.mkdir(parents=True, exist_ok=True)
    profile_dir.mkdir(parents=True, exist_ok=True)
    _prepare_cache_cleared_copy(entries, overrides, tmp_input)

    cmd = [
        str(soffice),
        "--headless",
        "--norestore",
        "--nologo",
        "--nodefault",
        "--nolockcheck",
        "--nofirststartwizard",
        f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
        "--convert-to",
        "xlsx",
        "--outdir",
        str(out_dir),
        str(tmp_input),
    ]
    creationflags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
    t0 = time.perf_counter()
    try:
        proc = subprocess.run(  # noqa: S603 -- validated soffice launcher path and static args
            cmd,
            capture_output=True,
            timeout=timeout_s,
            check=False,
            creationflags=creationflags,
        )
    except subprocess.TimeoutExpired as exc:
        raise RecalcError(f"LibreOffice recalculation timed out after {timeout_s}s.") from exc
    duration_s = time.perf_counter() - t0

    if proc.returncode != 0:
        stderr_txt = proc.stderr.decode("utf-8", errors="replace").strip()
        raise RecalcError(f"LibreOffice exited with code {proc.returncode}: {stderr_txt}")

    out_xlsx = out_dir / "input.xlsx"
    if not out_xlsx.is_file():
        raise RecalcError(f"LibreOffice exited 0 but output missing: {out_xlsx}")
    return LoRecalcResult(
        entries=read_zip_entries(out_xlsx),
        engine=soffice.name,
        duration_s=duration_s,
    )
