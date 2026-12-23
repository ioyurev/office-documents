# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "lxml>=5.0.0",
# ]
# ///
"""CLI entrypoint for deterministic lossless OOXML .xlsx inspection and patching."""

from __future__ import annotations

import argparse
import io
import json
import sys
import zipfile
from dataclasses import asdict
from pathlib import Path
from typing import TYPE_CHECKING

from lxml import etree
from ooxml_common.archive import OoxmlArchiveError
from xlsx_lib.archive import XlsxApplyOptions, apply_patch, render_patch_report_markdown
from xlsx_lib.inspector import inspect_xlsx_file, render_inspect_markdown
from xlsx_lib.manifest import load_manifest
from xlsx_lib.models import (
    InvariantViolationError,
    RecalcError,
    RecalcMode,
    SheetNotFoundError,
    XlsxLockError,
    XlsxOutputFormat,
    XlsxPatchError,
)

if TYPE_CHECKING:
    from collections.abc import Sequence


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="xlsx_patch.py",
        description="Lossless OOXML inspection and patching for .xlsx workbooks.",
        epilog=(
            "Exit codes: 0=ok, 2=invalid manifest/arguments, 3=file missing or Excel lock, "
            "4=sheet not found, 5=recalc/invariant/archive error."
        ),
    )
    parser.add_argument("target_xlsx", type=Path, help="Path to target .xlsx file.")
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
        help="Inspect sheets, formulas, validations (including x14), defined names, and errors.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Validate edits, recalculation, and assertions without overwriting target_xlsx.",
    )
    parser.add_argument(
        "--candidate",
        type=Path,
        default=None,
        help="Optional path to save the validated candidate .xlsx workbook.",
    )
    parser.add_argument(
        "--recalc",
        type=RecalcMode,
        choices=list(RecalcMode),
        default=None,
        help="Override manifest recalc_mode: none, libreoffice, or auto.",
    )
    parser.add_argument(
        "--format",
        dest="output_format",
        type=XlsxOutputFormat,
        choices=list(XlsxOutputFormat),
        default=XlsxOutputFormat.JSON,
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
        report = inspect_xlsx_file(args.target_xlsx)
    except FileNotFoundError as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 3
    except (zipfile.BadZipFile, etree.XMLSyntaxError, OoxmlArchiveError, XlsxPatchError) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 5
    rendered = (
        render_inspect_markdown(report)
        if args.output_format is XlsxOutputFormat.MARKDOWN
        else json.dumps(asdict(report), ensure_ascii=False, indent=2)
    )
    _write_cli_output(rendered, args.output)
    return 0


def _run_patch_cli(args: argparse.Namespace) -> int:
    try:
        manifest = load_manifest(args.manifest_json)
        report = apply_patch(
            args.target_xlsx,
            manifest,
            options=XlsxApplyOptions(
                candidate_path=args.candidate,
                dry_run=args.dry_run,
                recalc_override=args.recalc,
            ),
        )
    except (ValueError, TypeError, json.JSONDecodeError) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 2
    except (FileNotFoundError, XlsxLockError) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 3
    except SheetNotFoundError as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 4
    except (
        InvariantViolationError,
        RecalcError,
        OoxmlArchiveError,
        XlsxPatchError,
        zipfile.BadZipFile,
        etree.XMLSyntaxError,
    ) as exc:
        sys.stderr.write(f"Error ({type(exc).__name__}): {exc}\n")
        return 5

    rendered = (
        render_patch_report_markdown(report)
        if args.output_format is XlsxOutputFormat.MARKDOWN
        else json.dumps(asdict(report), ensure_ascii=False, indent=2)
    )
    _write_cli_output(rendered, args.output)
    return 0


def main(argv: Sequence[str] | None = None) -> int:
    """CLI entrypoint for .xlsx OOXML inspection and patching."""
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
