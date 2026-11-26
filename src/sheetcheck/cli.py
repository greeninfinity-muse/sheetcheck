"""Command-line interface for sheetcheck."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import __version__
from .audit import audit
from .recalc import RecalcError
from .report import format_json, format_text


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="sheetcheck",
        description=(
            "Audit a spreadsheet workbook: recalculate it with LibreOffice "
            "and report formula errors."
        ),
    )
    parser.add_argument("file", help="Path to the .xlsx workbook to audit")
    parser.add_argument(
        "--sabotage",
        action="store_true",
        help="Also run sabotage scenarios (zero/blank the input cells) "
        "and report any errors they produce.",
    )
    parser.add_argument(
        "--cross-check",
        action="store_true",
        help="Compare each formula cell's cached value in the file against "
        "the recalculated value and flag mismatches.",
    )
    parser.add_argument(
        "--json",
        action="store_true",
        help="Print the report as JSON instead of human-readable text.",
    )
    parser.add_argument(
        "--soffice",
        default="soffice",
        help="LibreOffice executable to use (default: %(default)s).",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=120,
        help="Seconds to allow LibreOffice per recalculation "
        "(default: %(default)s).",
    )
    parser.add_argument(
        "--version", action="version", version=f"%(prog)s {__version__}"
    )
    return parser


def main(argv=None) -> int:
    """Entry point. Exit 0 on PASS, 1 on FAIL, 2 on tool errors."""
    args = build_parser().parse_args(argv)
    path = Path(args.file)
    if not path.exists():
        print(f"sheetcheck: no such file: {path}", file=sys.stderr)
        return 2
    try:
        result = audit(
            path,
            soffice=args.soffice,
            timeout=args.timeout,
            cross_check=args.cross_check,
            sabotage=args.sabotage,
        )
    except RecalcError as exc:
        print(f"sheetcheck: {exc}", file=sys.stderr)
        return 2
    except FileNotFoundError as exc:
        print(f"sheetcheck: {exc}", file=sys.stderr)
        return 2

    if args.json:
        print(format_json(result, str(path)), end="")
    else:
        print(format_text(result, str(path)), end="")
    return 0 if result.passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
