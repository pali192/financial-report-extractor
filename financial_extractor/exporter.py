"""Write a validated report to Excel and JSON."""

import os
from collections.abc import Iterable
from decimal import Decimal
from pathlib import Path
from shutil import copy2, rmtree
from stat import S_ISREG
from tempfile import TemporaryDirectory, mkdtemp

from openpyxl import Workbook
from openpyxl.cell import Cell
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.data_source import (
    AxDataSource,
    NumData,
    NumVal,
    StrData,
    StrRef,
    StrVal,
)
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .calculations import display_percentage
from .schemas import FinancialReport, FinancialValue, Metric, ReportingPeriod, Status
from .validator import MISSING_TOKENS, check_cell

NAVY = "183049"
GREY = "EBEFF3"
WARNING = "FFF0D5"
MONEY_FORMAT = "#,##0.00;(#,##0.00);0.00"
PERCENT_FORMAT = "0.00%;(0.00%);0.00%"
LABELS = {
    "revenue": "Revenue",
    "ebitda": "EBITDA",
    "ebit": "EBIT",
    "net_income": "Net income",
    "ebitda_margin": "EBITDA margin",
    "ebit_margin": "EBIT margin",
    "net_profit_margin": "Net profit margin",
    "revenue_growth": "Year-over-year revenue growth",
}


def _append(
    sheet: Worksheet, values: list[str | int | Decimal | None]
) -> tuple[Cell, ...]:
    sheet.append(values)
    cells = sheet[sheet.max_row]
    for cell in cells:
        if isinstance(cell.value, str):
            # An explicit XLSX string type preserves formula-like source text literally.
            cell.data_type = "s"
    return cells


def _fill(cells: Iterable[Cell], color: str) -> None:
    for cell in cells:
        cell.fill = PatternFill("solid", fgColor=color)


def _format_sheet(
    sheet: Worksheet, header_row: int, widths: list[int], *, filter_rows: bool = False
) -> None:
    sheet.freeze_panes = f"B{header_row + 1}"
    sheet.sheet_view.showGridLines = False
    sheet.row_dimensions[header_row].height = 25
    _fill(sheet[header_row], NAVY)
    for cell in sheet[header_row]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for index, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    if filter_rows:
        sheet.auto_filter.ref = sheet.dimensions


def _summary(sheet: Worksheet, report: FinancialReport) -> None:
    values = {
        (value.metric, value.reporting_year): value for value in report.financial_values
    }
    calculations = {
        (item.metric, item.reporting_year): item for item in report.calculations
    }
    years = report.reporting_years
    _append(sheet, ["Financial Summary"])
    sheet["A1"].font = Font(bold=True, color=NAVY, size=17)
    sheet.row_dimensions[1].height = 28
    _append(sheet, ["Company", report.company_name or "Unavailable"])
    sheet.merge_cells("B2:C2")
    _append(sheet, ["Reporting currency", report.currency or "Mixed or unavailable"])
    _append(sheet, ["Statement scope", report.scope.title()])
    _append(sheet, ["Monetary values", "Full currency units"])
    _append(sheet, ["Financial metric", *map(str, years)])
    for metric in Metric:
        period_values = [values[metric, year] for year in years]
        row = _append(
            sheet,
            [
                LABELS[metric],
                *(
                    value.amount if value.status == Status.EXTRACTED else value.status
                    for value in period_values
                ),
            ],
        )
        for cell, value in zip(row[1 : 1 + len(years)], period_values, strict=True):
            if value.amount is None:
                _fill([cell], WARNING)
            elif report.currency is None:
                cell.number_format = ";".join(
                    f'"{value.currency} " {section}'
                    for section in MONEY_FORMAT.split(";")
                )
            else:
                cell.number_format = MONEY_FORMAT

    for name in ("ebitda_margin", "ebit_margin", "net_profit_margin", "revenue_growth"):
        periods = [calculations.get((name, year)) for year in years]
        row = _append(
            sheet,
            [
                LABELS[name],
                *(
                    None if item is None else _percentage_cell(item.percentage)
                    for item in periods
                ),
            ],
        )
        for cell in row[1:]:
            cell.number_format = PERCENT_FORMAT
            if cell.value == "Unavailable":
                _fill([cell], WARNING)
    _format_sheet(sheet, 6, [34, 24, 24])
    _revenue_chart(sheet, [values[Metric.REVENUE, year] for year in reversed(years)])


def _percentage_cell(percentage: Decimal | None) -> str | Decimal:
    return (
        "Unavailable"
        if percentage is None
        else display_percentage(percentage).scaleb(-2)
    )


def _revenue_chart(sheet: Worksheet, values: list[FinancialValue]) -> None:
    comparable = [
        value.amount if value.period == ReportingPeriod.CALENDAR_YEAR else None
        for value in values
    ]
    currencies = {
        value.currency
        for value, amount in zip(values, comparable, strict=True)
        if amount is not None
    }
    currency = next(iter(currencies)) if len(currencies) == 1 else None
    amounts = comparable if currency else [None] * len(values)
    points = [
        NumVal(idx=index, v=amount)
        for index, amount in enumerate(amounts)
        if amount is not None and amount >= 0
    ]
    omissions = []
    if any(value.amount is not None and value.amount < 0 for value in values):
        omissions.append("negative revenue")
    if any(
        value.amount is not None and value.period != ReportingPeriod.CALENDAR_YEAR
        for value in values
    ):
        omissions.append("unverified periods")
    years = [str(value.reporting_year) for value in values]
    label_format = "#,##0"
    if any(
        amount is not None and amount != amount.to_integral_value()
        for amount in amounts
    ):
        label_format = "#,##0.00"

    sheet["M1"] = "Year"
    sheet["N1"] = "Revenue"
    for row, (year, amount) in enumerate(zip(years, amounts, strict=True), 2):
        sheet.cell(row, 13, year)
        # Missing values and values outside the axis range leave a gap.
        if amount is not None and amount >= 0:
            sheet.cell(row, 14, amount).number_format = label_format
    sheet.column_dimensions["M"].hidden = True
    sheet.column_dimensions["N"].hidden = True
    chart = BarChart()
    if omissions:
        chart.title = f"Revenue comparison ({' and '.join(omissions)} omitted)"
    else:
        chart.title = (
            "Revenue comparison" if points else "Revenue comparison unavailable"
        )
    chart.x_axis.axPos = "b"
    chart.x_axis.delete = False
    chart.x_axis.tickLblPos = "low"
    chart.y_axis.axPos = "l"
    chart.y_axis.delete = False
    chart.y_axis.title = (
        f"{currency} (full currency units)" if currency else "Full currency units"
    )
    chart.y_axis.scaling.min = 0
    chart.y_axis.tickLblPos = "nextTo"
    chart.y_axis.numFmt = (
        "#,##0.00" if points and max(point.v for point in points) < 10 else "#,##0"
    )
    chart.y_axis.tickLblPos = "nextTo"
    chart.dLbls = DataLabelList(showVal=True, dLblPos="outEnd", numFmt=label_format)
    chart.legend = None
    chart.visible_cells_only = False
    chart.add_data(
        Reference(sheet, min_col=14, min_row=1, max_row=len(values) + 1),
        titles_from_data=True,
    )
    series = chart.series[0]
    # Keep both worksheet references and cached points for spreadsheet importers.
    year_range = Reference(sheet, min_col=13, min_row=2, max_row=len(values) + 1)
    series.cat = AxDataSource(
        strRef=StrRef(
            f=str(year_range),
            strCache=StrData(
                ptCount=len(years),
                pt=[StrVal(idx=index, v=year) for index, year in enumerate(years)],
            ),
        )
    )
    series.val.numRef.numCache = NumData(
        formatCode=label_format, ptCount=len(years), pt=points
    )
    series.graphicalProperties.solidFill = NAVY
    chart.height = 9
    sheet.add_chart(chart, "A17")


def _source_sheet(sheet: Worksheet, report: FinancialReport) -> None:
    _append(
        sheet,
        [
            "Metric",
            "Reporting year",
            "Original value",
            "Normalized value",
            "Currency",
            "Original units",
            "PDF page",
            "Source excerpt",
            "Table header context",
            "Statement heading",
            "Status",
        ],
    )
    for value in report.financial_values:
        for source in value.evidence or [None]:
            token = None
            if source:
                try:
                    token = check_cell(source, value.metric, value.reporting_year)
                except ValueError:
                    # Keep the evidence row and header even when its cell is unverifiable.
                    pass
            amount = (
                value.amount
                if token is not None and token not in MISSING_TOKENS
                else None
            )
            row = _append(
                sheet,
                [
                    LABELS[value.metric],
                    value.reporting_year,
                    token,
                    amount,
                    source.currency if source else None,
                    source.original_units if source else None,
                    source.source_page if source else None,
                    source.source_excerpt if source else None,
                    source.source_context if source else None,
                    source.statement_heading if source else None,
                    value.status,
                ],
            )
            row[3].number_format = MONEY_FORMAT
            for cell in row[7:10]:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            sheet.row_dimensions[row[0].row].height = 32
            if value.status != Status.EXTRACTED:
                _fill([row[-1]], WARNING)
    _format_sheet(
        sheet, 1, [20, 17, 18, 22, 12, 19, 12, 50, 36, 40, 16], filter_rows=True
    )


def _validation_sheet(sheet: Worksheet, report: FinancialReport) -> None:
    _append(sheet, ["Validation status", "Metric", "Year", "PDF pages", "Explanation"])
    for warning in report.warnings:
        row = _append(
            sheet,
            [
                warning.code,
                LABELS[warning.metric] if warning.metric else None,
                warning.reporting_year,
                ", ".join(map(str, warning.source_pages)),
                warning.message,
            ],
        )
        _fill([row[0]], WARNING)
    for item in report.calculations:
        if item.explanation:
            row = _append(
                sheet,
                [
                    "CALCULATION UNAVAILABLE",
                    LABELS[item.metric],
                    item.reporting_year,
                    None,
                    item.explanation,
                ],
            )
            _fill([row[0]], WARNING)
    if sheet.max_row == 1:
        row = _append(
            sheet, ["PASSED", None, None, None, "Validation found no issues."]
        )
        _fill(row, GREY)
    for row in sheet.iter_rows(min_row=2):
        row[-1].alignment = Alignment(wrap_text=True, vertical="top")
        sheet.row_dimensions[row[0].row].height = 32
    _format_sheet(sheet, 1, [30, 34, 11, 16, 78], filter_rows=True)


def write_excel(report: FinancialReport, path: Path) -> None:
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Financial Summary"
    _summary(summary, report)
    _source_sheet(workbook.create_sheet("Source Evidence"), report)
    _validation_sheet(workbook.create_sheet("Validation Report"), report)
    with path.open("xb") as stream:
        workbook.save(stream)


def write_json(report: FinancialReport, path: Path) -> None:
    payload = report.model_dump_json(indent=2) + "\n"
    with path.open("x", encoding="utf-8") as stream:
        stream.write(payload)


def _existing_regular_outputs(targets: tuple[Path, Path]) -> list[Path]:
    existing = []
    for target in targets:
        try:
            mode = target.lstat().st_mode
        except FileNotFoundError:
            continue
        if not S_ISREG(mode):
            raise OSError(f"Cannot overwrite output {target}. Expected a regular file.")
        existing.append(target)
    return existing


def _replace_outputs(staged: list[Path], targets: tuple[Path, Path]) -> None:
    existing = _existing_regular_outputs(targets)
    backup_dir = Path(
        mkdtemp(prefix=".financial-extractor-backup-", dir=targets[0].parent)
    )
    backups = {target: backup_dir / target.name for target in existing}
    replaced = []
    keep_backups = False
    try:
        for target, backup in backups.items():
            copy2(target, backup)
        for source, target in zip(staged, targets, strict=True):
            source.replace(target)
            replaced.append(target)
    except OSError as error:
        failures = []
        for target in reversed(replaced):
            try:
                if target in backups:
                    backups[target].replace(target)
                else:
                    target.unlink(missing_ok=True)
            except OSError as recovery_error:
                failures.append(f"{target}: {recovery_error}")
        if failures:
            keep_backups = True
            raise OSError(
                f"Output replacement failed: {error}. Recovery failed for "
                f"{', '.join(failures)}. Recoverable backups are in {backup_dir}."
            ) from error
        raise
    finally:
        if not keep_backups:
            rmtree(backup_dir)


def export_report(
    report: FinancialReport, output_dir: Path, stem: str, *, overwrite: bool = False
) -> tuple[Path, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    targets = (output_dir / f"{stem}.xlsx", output_dir / f"{stem}.json")
    if overwrite:
        _existing_regular_outputs(targets)
    else:
        for target in targets:
            if target.exists() or target.is_symlink():
                raise FileExistsError(
                    f"Output already exists: {target}. Use --overwrite to replace it."
                )

    with TemporaryDirectory(dir=output_dir) as temporary_dir:
        staged = [Path(temporary_dir) / target.name for target in targets]
        write_excel(report, staged[0])
        write_json(report, staged[1])
        if overwrite:
            _replace_outputs(staged, targets)
            return targets
        linked = []
        try:
            for source, target in zip(staged, targets, strict=True):
                # Exclusive creation also protects files created during workbook generation.
                os.link(source, target)
                linked.append((source, target))
        except OSError:
            for source, target in linked:
                if target.exists() and source.samefile(target):
                    target.unlink()
            raise
    return targets
