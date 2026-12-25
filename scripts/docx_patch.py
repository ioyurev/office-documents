# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "lxml>=5.0.0",
#     "pypdf>=5.0.0",
# ]
# ///
"""CLI entrypoint for deterministic OOXML .docx inspection and patching."""

from __future__ import annotations

import argparse
import io
import json
import sys
import zipfile
from dataclasses import asdict
from pathlib import Path
from typing import TYPE_CHECKING

from docx_lib.archive import ApplyOptions, apply_patch, render_report_markdown
from docx_lib.inspector import inspect_docx_file, render_inspect_markdown
from docx_lib.manifest import load_manifest
from docx_lib.models import (
    AnchorMatchError,
    DocxLockError,
    DocxPatchError,
    InvariantViolationError,
    OutputFormat,
    ProtectedNodeError,
)
from lxml import etree
from ooxml_common.libreoffice import LibreOfficeError

if TYPE_CHECKING:
    from collections.abc import Sequence


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="docx_patch.py",
        description="Apply exact-anchor OOXML edits and native Word comments to a .docx file.",
        epilog=(
            "Exit codes: 0=ok, 2=invalid manifest/markup, "
            "3=file missing or Word lock present, "
            "4=anchor mismatch or protected node, 5=invariant violation."
        ),
    )
    parser.add_argument("target_docx", type=Path, help="Path to target .docx file.")
    parser.add_argument(
        "manifest_json",
        type=Path,
        nargs="?",
        default=None,
        help="Path to JSON patch manifest (omitted when using --inspect).",
    )
    parser.add_argument(
        "--inspect",
        action="store_true",
        help=(
            "Read-only inspection of target .docx (stats, headers/footers, "
            "lock status, comments, tables, media, paragraphs, and text segments)."
        ),
    )
    parser.add_argument(
        "--pdf-pages",
        action="store_true",
        help=(
            "With --inspect: convert a temp copy via headless LibreOffice "
            "(soffice.com) and report PDF page count and chars per page."
        ),
    )
    parser.add_argument(
        "--candidate",
        type=Path,
        default=None,
        help="Optional path to keep the validated intermediate candidate .docx.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Validate anchors, XML, and assertions without overwriting target .docx.",
    )
    parser.add_argument(
        "--format",
        dest="output_format",
        type=OutputFormat,
        choices=list(OutputFormat),
        default=OutputFormat.JSON,
        help="Output report format: json or markdown (default: json).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Optional path to write report instead of stdout.",
    )
    return parser


def _write_cli_output(rendered: str, output_path: Path | None) -> None:
    if output_path is not None:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_text(rendered + "\n", encoding="utf-8")
    else:
        sys.stdout.write(rendered + "\n")


def _run_inspect_cli(args: argparse.Namespace) -> int:
    try:
        inspect_report = inspect_docx_file(
            args.target_docx,
            include_pdf_pages=args.pdf_pages,
        )
    except FileNotFoundError as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 3
    except (zipfile.BadZipFile, etree.XMLSyntaxError, KeyError, LibreOfficeError) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 5
    rendered = (
        json.dumps(asdict(inspect_report), ensure_ascii=False, indent=2)
        if args.output_format is OutputFormat.JSON
        else render_inspect_markdown(inspect_report)
    )
    _write_cli_output(rendered, args.output)
    return 0


def _run_patch_cli(args: argparse.Namespace) -> int:
    try:
        manifest = load_manifest(args.manifest_json)
        report = apply_patch(
            args.target_docx,
            manifest,
            options=ApplyOptions(
                candidate_path=args.candidate,
                dry_run=args.dry_run,
                manifest_dir=args.manifest_json.parent,
            ),
        )
    except (ValueError, TypeError, json.JSONDecodeError) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 2
    except (FileNotFoundError, DocxLockError) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 3
    except (AnchorMatchError, ProtectedNodeError) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 4
    except (InvariantViolationError, DocxPatchError) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 5

    rendered = (
        json.dumps(asdict(report), ensure_ascii=False, indent=2)
        if args.output_format is OutputFormat.JSON
        else render_report_markdown(report)
    )
    _write_cli_output(rendered, args.output)
    return 0


def main(argv: Sequence[str] | None = None) -> int:
    """CLI entrypoint for .docx inspection and manifest patching."""
    for stream in (sys.stdout, sys.stderr):
        if isinstance(stream, io.TextIOWrapper):
            stream.reconfigure(encoding="utf-8", errors="replace")

    args = _build_parser().parse_args(argv)
    if args.inspect:
        return _run_inspect_cli(args)
    if args.manifest_json is None:
        sys.stderr.write("Error (ValueError): manifest_json is required unless --inspect is set.\n")
        return 2
    return _run_patch_cli(args)


if __name__ == "__main__":
    raise SystemExit(main())
