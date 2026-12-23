# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "lxml>=5.0.0",
# ]
# ///
"""CLI entrypoint for deterministic OOXML .xlsx inspection."""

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
from xlsx_lib.inspector import inspect_xlsx_file, render_inspect_markdown
from xlsx_lib.models import XlsxOutputFormat, XlsxPatchError

if TYPE_CHECKING:
    from collections.abc import Sequence


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="xlsx_patch.py",
        description="Read-only OOXML inspection for .xlsx workbooks.",
        epilog="Exit codes: 0=ok, 2=invalid arguments, 3=file missing, 5=archive/XML error.",
    )
    parser.add_argument("target_xlsx", type=Path, help="Path to target .xlsx file.")
    parser.add_argument(
        "--inspect",
        action="store_true",
        help="Inspect sheets, formulas, validations (including x14), defined names, and errors.",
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


def main(argv: Sequence[str] | None = None) -> int:
    """CLI entrypoint for .xlsx OOXML inspection."""
    for stream in (sys.stdout, sys.stderr):
        if isinstance(stream, io.TextIOWrapper):
            stream.reconfigure(encoding="utf-8", errors="replace")

    args = _build_parser().parse_args(argv)
    if not args.inspect:
        sys.stderr.write("Error (ValueError): --inspect is required in this version.\n")
        return 2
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


if __name__ == "__main__":
    raise SystemExit(main())
