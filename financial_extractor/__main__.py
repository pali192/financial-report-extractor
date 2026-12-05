"""Command-line entry point for Financial Report Extractor."""

import argparse
import sys
from pathlib import Path

from .calculations import calculate
from .exporter import LABELS, export_report
from .extractor import extract_report
from .parser import ReportError, read_pdf
from .validator import validate_report


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Extract financial statements from a local PDF."
    )
    parser.add_argument(
        "--input", type=Path, required=True, help="Local annual report PDF"
    )
    parser.add_argument(
        "--output-dir", type=Path, required=True, help="Folder for Excel and JSON"
    )
    parser.add_argument(
        "--overwrite", action="store_true", help="Replace existing output files"
    )
    args = parser.parse_args(argv)
    try:
        report = validate_report(extract_report(read_pdf(args.input)))
        report.calculations = calculate(report)
        paths = export_report(
            report, args.output_dir, args.input.stem, overwrite=args.overwrite
        )
    except (OSError, ReportError) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1

    print(f"Company: {report.company_name or 'Unavailable'}")
    print(f"Reporting years: {', '.join(map(str, report.reporting_years))}")
    print(f"Currency: {report.currency or 'Mixed or unavailable'}")
    print(f"Statement scope: {report.scope.title()}")
    for value in report.financial_values:
        result = (
            f"{value.currency} {value.amount:,f}"
            if value.amount is not None
            else value.status
        )
        print(f"  {LABELS[value.metric]} ({value.reporting_year}): {result}")
    print(f"Validation warnings: {len(report.warnings)}")
    for warning in report.warnings:
        subject = " ".join(
            str(part)
            for part in (warning.metric, warning.reporting_year)
            if part is not None
        )
        print(
            f"  [{warning.code}] {subject + ': ' if subject else ''}{warning.message}"
        )
    for path in paths:
        print(f"Generated {path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
