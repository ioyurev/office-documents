"""Shared headless LibreOffice launcher, PDF conversion, and PDF page counter."""

from __future__ import annotations

import shutil
import subprocess
import sys
import time
from dataclasses import dataclass
from pathlib import Path


class LibreOfficeError(RuntimeError):
    """Raised when headless LibreOffice conversion or PDF inspection fails."""


@dataclass(frozen=True)
class PdfPagesInfo:
    """Page count and per-page extracted character lengths for a rendered PDF."""

    page_count: int
    chars_per_page: tuple[int, ...]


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


def convert_to_pdf(
    input_path: Path,
    *,
    timeout_s: int = 60,
    work_dir: Path,
    soffice_path: Path | None = None,
) -> Path:
    """Convert an office document to PDF inside work_dir using headless LibreOffice."""
    if not input_path.is_file():
        raise FileNotFoundError(f"Input document not found: {input_path}")
    soffice = soffice_path if soffice_path is not None else find_soffice_binary()
    if soffice is None:
        raise LibreOfficeError("LibreOffice console launcher (soffice.com / soffice) not found.")

    out_dir = work_dir / "pdf_out"
    profile_dir = work_dir / "lo_profile"
    out_dir.mkdir(parents=True, exist_ok=True)
    profile_dir.mkdir(parents=True, exist_ok=True)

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
        "pdf",
        "--outdir",
        str(out_dir),
        str(input_path),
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
        raise LibreOfficeError(f"LibreOffice PDF export timed out after {timeout_s}s.") from exc
    _elapsed = time.perf_counter() - t0

    if proc.returncode != 0:
        stderr_txt = proc.stderr.decode("utf-8", errors="replace").strip()
        raise LibreOfficeError(f"LibreOffice exited with code {proc.returncode}: {stderr_txt}")

    pdf_path = out_dir / f"{input_path.stem}.pdf"
    if not pdf_path.is_file():
        raise LibreOfficeError(f"LibreOffice exited 0 but PDF output missing: {pdf_path}")
    return pdf_path


def count_pdf_pages(pdf_path: Path) -> PdfPagesInfo:
    """Count pages and extracted character counts per page using pypdf."""
    from pypdf import PdfReader  # noqa: PLC0415 -- optional heavy import only when --pdf-pages used

    reader = PdfReader(str(pdf_path))
    chars = tuple(len((page.extract_text() or "").strip()) for page in reader.pages)
    return PdfPagesInfo(page_count=len(chars), chars_per_page=chars)
