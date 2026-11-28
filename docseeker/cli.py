"""Command-line interface for DocSeeker.

Usage:
    python -m docseeker convert report.docx [-o report.md] [--safety] [--json]
    python -m docseeker batch ./inbox -o ./out [--recursive] [--no-safety]
    python -m docseeker formats
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .converters import (
    SUPPORTED_EXTENSIONS,
    UNSUPPORTED_EXTENSIONS,
    UnsupportedFormatError,
    convert_file,
)
from .core import batch_convert

EXIT_OK = 0
EXIT_UNSUPPORTED = 2
EXIT_ERROR = 1


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="docseeker",
        description="Convert files to Markdown — with a safety report for every file. Stdlib only, offline.",
    )
    parser.add_argument("--version", action="version", version=f"DocSeeker {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    p_convert = sub.add_parser("convert", help="Convert one file to Markdown.")
    p_convert.add_argument("input", type=Path, help="File to convert.")
    p_convert.add_argument("-o", "--output", type=Path, help="Write Markdown here (default: stdout).")
    p_convert.add_argument("--safety", action="store_true", help="Append the safety report to the Markdown output.")
    p_convert.add_argument("--json", action="store_true", help="Print the safety report as JSON on stderr.")
    p_convert.add_argument("--quiet", action="store_true", help="Suppress the safety verdict line on stderr.")

    p_batch = sub.add_parser("batch", help="Convert a whole directory.")
    p_batch.add_argument("input", type=Path, help="Directory of files to convert.")
    p_batch.add_argument("-o", "--output", type=Path, required=True, help="Directory for .md output + safety summary.")
    p_batch.add_argument("--recursive", action="store_true", help="Descend into subdirectories.")
    p_batch.add_argument("--no-safety", action="store_true", help="Do not append safety reports to the .md files.")

    sub.add_parser("formats", help="List supported and unsupported formats.")
    return parser


def _cmd_convert(args: argparse.Namespace) -> int:
    try:
        result = convert_file(args.input)
    except FileNotFoundError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return EXIT_ERROR
    except UnsupportedFormatError as exc:
        print(f"unsupported: {exc}", file=sys.stderr)
        print("DocSeeker reports this format instead of half-converting it.", file=sys.stderr)
        return EXIT_UNSUPPORTED
    except ValueError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return EXIT_ERROR

    markdown = result.with_safety_section() if args.safety else result.markdown
    if args.output:
        args.output.write_text(markdown, encoding="utf-8")
        print(f"wrote {args.output}", file=sys.stderr)
    else:
        sys.stdout.write(markdown)

    if args.json:
        print(json.dumps(result.report.to_dict(), indent=2), file=sys.stderr)
    if not args.quiet:
        print(
            f"safety: {result.report.verdict} (risk {result.report.risk_score}/100, "
            f"{len(result.report.findings)} finding(s))",
            file=sys.stderr,
        )
    return EXIT_OK


def _cmd_batch(args: argparse.Namespace) -> int:
    try:
        result = batch_convert(args.input, args.output, include_safety=not args.no_safety, recursive=args.recursive)
    except ValueError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return EXIT_ERROR
    print(
        f"batch done: {result.converted} converted, {result.unsupported} unsupported, "
        f"{result.failed} failed — see {args.output / 'SAFETY-SUMMARY.md'}",
        file=sys.stderr,
    )
    dangerous = [i for i in result.items if i.verdict == "dangerous"]
    if dangerous:
        print(f"warning: {len(dangerous)} file(s) flagged DANGEROUS — inspect before opening:", file=sys.stderr)
        for item in dangerous:
            print(f"  - {item.source}", file=sys.stderr)
    return EXIT_OK


def _cmd_formats() -> int:
    print("Supported (converted to Markdown):")
    for ext in sorted(SUPPORTED_EXTENSIONS):
        print(f"  {ext}")
    print("\nKnown but NOT supported (reported, never half-converted):")
    for ext, reason in sorted(UNSUPPORTED_EXTENSIONS.items()):
        print(f"  {ext} — {reason}")
    return EXIT_OK


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    if args.command == "convert":
        return _cmd_convert(args)
    if args.command == "batch":
        return _cmd_batch(args)
    if args.command == "formats":
        return _cmd_formats()
    return EXIT_ERROR
