"""
Command-line interface for docx-reference-manager.

Usage:
    docx-ref analyze  <input.docx>
    docx-ref reorder  <input.docx> [-o output.docx]
    docx-ref gui
"""

import argparse
import sys
import os

from .analyzer import CitationAnalyzer
from .reorder import ReferenceReorderer


def cmd_analyze(args):
    """Run citation analysis and print report."""
    analyzer = CitationAnalyzer(ref_headings=_parse_headings(args))
    report = analyzer.analyze_file(args.input)
    print(report.to_text())

    if args.json:
        import json
        data = {
            "total_citations": report.total_citations,
            "unique_citations": report.unique_citations,
            "total_references": report.total_references,
            "cited_refs": report.cited_refs,
            "uncited_refs": report.uncited_refs,
            "order_violations": report.order_violations,
            "is_sequential": report.is_sequential,
            "appearance_order": report.appearance_order,
        }
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        print(f"\nJSON report saved to: {args.json}")


def cmd_reorder(args):
    """Reorder citations and reference list."""
    reorderer = ReferenceReorderer(ref_headings=_parse_headings(args))
    output = args.output
    if output is None:
        base, ext = os.path.splitext(args.input)
        output = f"{base}_reordered{ext}"

    print(f"Processing: {args.input}")
    print(f"Output:     {output}")
    print()

    result = reorderer.reorder(args.input, output)

    print(f"Citations updated:   {result.citations_updated}")
    print(f"References reordered: {result.refs_reordered}")

    if result.uncited_refs:
        print(f"\nUncited references (appended at end):")
        for n in result.uncited_refs:
            print(f"  [{n}]")

    if args.verbose:
        print(f"\nNumber mapping (old -> new):")
        for old, new in sorted(result.old_to_new.items()):
            print(f"  [{old}] -> [{new}]")

    print(f"\nDone! Saved to: {output}")


def cmd_gui(args):
    """Launch the graphical interface."""
    try:
        from .gui import launch_gui
        launch_gui()
    except ImportError as e:
        print(f"GUI dependencies not available: {e}", file=sys.stderr)
        print("Install with: pip install docx-reference-manager[gui]")
        sys.exit(1)


def _parse_headings(args) -> list:
    """Parse custom reference headings from args."""
    if hasattr(args, "ref_heading") and args.ref_heading:
        return args.ref_heading
    return None


def main():
    parser = argparse.ArgumentParser(
        prog="docx-ref",
        description=(
            "Automated reference citation reordering for .docx documents. "
            "Renumbers [N]-style citations by first appearance and "
            "reorders the reference list accordingly."
        ),
    )
    parser.add_argument(
        "--version", action="version", version="%(prog)s 1.0.0"
    )

    subparsers = parser.add_subparsers(dest="command", help="Command")

    # --- analyze ---
    p_analyze = subparsers.add_parser(
        "analyze",
        help="Analyze citations and generate a report",
    )
    p_analyze.add_argument("input", help="Input .docx file path")
    p_analyze.add_argument(
        "--json", metavar="FILE",
        help="Save analysis report as JSON",
    )
    p_analyze.add_argument(
        "--ref-heading", action="append",
        help="Custom reference section heading (repeatable)",
    )
    p_analyze.set_defaults(func=cmd_analyze)

    # --- reorder ---
    p_reorder = subparsers.add_parser(
        "reorder",
        help="Reorder citations and reference list",
    )
    p_reorder.add_argument("input", help="Input .docx file path")
    p_reorder.add_argument(
        "-o", "--output", help="Output .docx file path",
    )
    p_reorder.add_argument(
        "-v", "--verbose", action="store_true",
        help="Show detailed mapping",
    )
    p_reorder.add_argument(
        "--ref-heading", action="append",
        help="Custom reference section heading (repeatable)",
    )
    p_reorder.set_defaults(func=cmd_reorder)

    # --- gui ---
    p_gui = subparsers.add_parser(
        "gui",
        help="Launch graphical interface",
    )
    p_gui.set_defaults(func=cmd_gui)

    args = parser.parse_args()

    if args.command is None:
        parser.print_help()
        sys.exit(0)

    try:
        args.func(args)
    except FileNotFoundError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)
    except ValueError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)
    except Exception as e:
        print(f"Unexpected error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
