from __future__ import annotations

import argparse
import json
import logging
import sys
from pathlib import Path
from typing import List

from .doc_parser import WordTemplateParser
from .excel_writer import ExcelTemplateRenderer


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Parse labelled copy from a Word document (.doc/.docx) and transfer it into "
            "an Excel template that contains {{placeholders}}."
        )
    )
    parser.add_argument(
        "--doc",
        required=True,
        help="Path to the Word .doc or .docx file that contains the copy.",
    )
    parser.add_argument(
        "--template",
        required=True,
        help="Path to the Excel workbook that will receive the copy.",
    )
    parser.add_argument(
        "--output",
        required=True,
        help="Path to write the populated Excel workbook.",
    )
    parser.add_argument(
        "--include-flat-sheet",
        action="store_true",
        help="Also append an 'ExtractedCopy' sheet with all parsed fields.",
    )
    parser.add_argument(
        "--log-level",
        default="INFO",
        help="Python logging level to use (default: INFO).",
    )
    parser.add_argument(
        "--dump-json",
        help="Optional path to save the parsed structure as JSON for debugging.",
    )
    parser.add_argument(
        "--list-fields",
        action="store_true",
        help="Print a table of extracted keys and values before writing Excel.",
    )
    return parser


def main(argv: List[str] | None = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    logging.basicConfig(
        level=getattr(logging, args.log_level.upper(), logging.INFO),
        format="%(levelname)s %(name)s: %(message)s",
    )

    copy_parser = WordTemplateParser()
    parsed_document = copy_parser.parse(args.doc)

    if args.dump_json:
        _dump_json(parsed_document, Path(args.dump_json))

    if args.list_fields:
        _print_fields(parsed_document)

    renderer = ExcelTemplateRenderer(include_flat_sheet=args.include_flat_sheet)
    report = renderer.render(parsed_document, args.template, args.output)

    _print_summary(report)
    return 0


def _dump_json(parsed_document, target_path: Path) -> None:
    serializable = {
        "source": str(parsed_document.source),
        "fields": [
            {"key": field.key, "label": field.label, "value": field.value, "section": field.section}
            for field in parsed_document.iter_fields()
        ],
    }
    target_path.parent.mkdir(parents=True, exist_ok=True)
    target_path.write_text(json.dumps(serializable, indent=2), encoding="utf-8")
    logging.info("Wrote parsed structure to %s", target_path)


def _print_fields(parsed_document) -> None:
    logging.info("Extracted %s fields from %s", len(list(parsed_document.iter_fields())), parsed_document.source)
    for field in parsed_document.iter_fields():
        section = field.section or "global"
        print(f"[{section}] {field.label} -> {{{{{field.key}}}}}")


def _print_summary(report) -> None:
    missing_msg = (
        f"{len(report.missing_placeholders)} placeholder(s) had no matching data: "
        f"{', '.join(sorted(report.missing_placeholders))}"
        if report.missing_placeholders
        else "All placeholders were resolved."
    )
    print(
        f"Populated workbook written to {report.output_path}\n"
        f"Total placeholders scanned: {report.total_placeholders}\n"
        f"Resolved placeholders: {len(report.replaced_keys)}\n"
        f"{missing_msg}"
    )


if __name__ == "__main__":
    sys.exit(main())
