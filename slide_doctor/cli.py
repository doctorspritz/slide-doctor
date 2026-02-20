"""CLI entrypoints for Slide Doctor."""
from __future__ import annotations

import argparse
from pathlib import Path
from typing import Optional

from slide_doctor.exporter import DeckExporter
from slide_doctor.formatter import Formatter
from slide_doctor.updater import DeckUpdater


def _resolve_output_path(input_path: str, suffix: str) -> Path:
    path = Path(input_path)
    return path.with_name(f"{path.stem}{suffix}.pptx")


def command_fix(args: argparse.Namespace) -> int:
    deck_path = Path(args.deck)
    if not deck_path.exists():
        print(f"Deck not found: {deck_path}")
        return 1
    if args.inplace and args.output:
        print("Cannot use --inplace with --output.")
        return 1
    output_path = deck_path if args.inplace else Path(args.output or _resolve_output_path(deck_path, "_fixed"))
    formatter = Formatter(str(deck_path))
    formatter.fix()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    formatter.save(str(output_path))
    print(formatter.summary())
    return 0


def command_update(args: argparse.Namespace) -> int:
    deck_path = Path(args.deck)
    if not deck_path.exists():
        print(f"Deck not found: {deck_path}")
        return 1
    metrics_file = Path(args.metrics)
    if not metrics_file.exists():
        print(f"Metrics file not found: {metrics_file}")
        return 1
    fund_file = Path(args.fund) if args.fund else None
    if fund_file and not fund_file.exists():
        print(f"Fund file not found: {fund_file}")
        return 1
    output_path = Path(args.output or _resolve_output_path(deck_path, "_updated"))
    updater = DeckUpdater(
        str(deck_path),
        metrics_path=str(metrics_file),
        fund_path=str(fund_file) if fund_file else None,
    )
    updater.update()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    updater.save(str(output_path))
    print(updater.summary())
    formatter = Formatter(str(output_path))
    formatter.fix()
    formatter.save(str(output_path))
    print(formatter.summary())
    return 0


def command_export(args: argparse.Namespace) -> int:
    deck_path = Path(args.deck)
    if not deck_path.exists():
        print(f"Deck not found: {deck_path}")
        return 1
    exporter = DeckExporter(args.deck)
    try:
        exporter.export_pdf(args.pdf)
    except RuntimeError as exc:
        print(f"Export failed: {exc}")
        return 1
    print(f"PDF exported to {args.pdf}")
    if args.compress:
        compressed = Path(args.pdf).with_name(f"{Path(args.pdf).stem}-compressed.pdf")
        try:
            exporter.compress_pdf(args.pdf, str(compressed))
            print(f"Compressed PDF saved to {compressed}")
        except RuntimeError as exc:
            print(f"Compression failed: {exc}")
            return 1
    if args.diff:
        compare_path = args.compare or args.deck
        if not Path(compare_path).exists():
            print(f"Cannot compare: {compare_path} does not exist.")
            return 1
        exporter.diff_report(compare_path, args.diff)
        print(f"Diff report written to {args.diff}")
    return 0


def command_audit(args: argparse.Namespace) -> int:
    deck_path = Path(args.deck)
    if not deck_path.exists():
        print(f"Deck not found: {deck_path}")
        return 1

    # Smart detection (overlaps, overflow, alignment clusters, spacing)
    from slide_doctor.detector import Detector
    detector = Detector(args.deck)
    detector.detect_all()
    print(detector.summary())

    # Also run legacy formatter audit for font/image checks
    formatter = Formatter(args.deck)
    font_issues = formatter.audit()
    if font_issues:
        print(f"\nFont/image fixes ({len(font_issues)} items):")
        for issue in font_issues[:10]:
            print(f"  - {issue}")
        if len(font_issues) > 10:
            print(f"  ... and {len(font_issues) - 10} more")

    return 0


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(prog="slide-doctor", description="Automated pitch deck formatter and updater.")
    subparsers = parser.add_subparsers(dest="command")

    parser_fix = subparsers.add_parser("fix", help="Fix formatting issues in place or in a copy.")
    parser_fix.add_argument("deck", help="Path to the .pptx deck to fix.")
    parser_fix.add_argument("--output", "-o", help="Path to write the fixed deck.")
    parser_fix.add_argument("--inplace", action="store_true", help="Overwrite the original deck.")

    parser_update = subparsers.add_parser("update", help="Update metrics and optionally fix formatting.")
    parser_update.add_argument("deck", help="Path to the .pptx deck to update.")
    parser_update.add_argument("--metrics", "-m", required=True, help="CSV file containing portfolio metrics.")
    parser_update.add_argument("--fund", "-f", help="CSV file containing fund overview metrics.")
    parser_update.add_argument("--output", "-o", help="Path to write the updated deck.")

    parser_export = subparsers.add_parser("export", help="Export a deck to PDF and generate cleanup outputs.")
    parser_export.add_argument("deck", help="Path to the deck to export.")
    parser_export.add_argument("--pdf", "-p", required=True, help="Destination PDF file.")
    parser_export.add_argument("--compress", "-c", action="store_true", help="Run Ghostscript compression on the exported PDF.")
    parser_export.add_argument("--diff", "-d", help="Path for the before/after diff report.")
    parser_export.add_argument("--compare", "-C", help="An alternate deck to compare for the diff report.")

    parser_audit = subparsers.add_parser("audit", help="Report formatting issues without making changes.")
    parser_audit.add_argument("deck", help="Path to the .pptx deck to audit.")

    args = parser.parse_args(argv)
    if args.command == "fix":
        return command_fix(args)
    if args.command == "update":
        return command_update(args)
    if args.command == "export":
        return command_export(args)
    if args.command == "audit":
        return command_audit(args)

    parser.print_help()
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
