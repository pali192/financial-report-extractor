import json
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook
from reportlab.pdfgen.canvas import Canvas

from financial_extractor.__main__ import main
from financial_extractor.exporter import write_excel
from financial_extractor.extractor import extract_report
from financial_extractor.parser import read_pdf
from financial_extractor.schemas import (
    ExtractedReport,
    FinancialReport,
    Metric,
    ReportingPeriod,
    Status,
)
from financial_extractor.validator import validate_report
from scripts.generate_demo_reports import (
    CALENDAR_YEARS,
    generate_report,
    generate_standard,
    statement,
)

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"
EXPECTED = json.loads((EXAMPLES / "expected-results.json").read_text(encoding="utf-8"))
SEGMENT_NOTE = Path(__file__).with_name("fixtures") / "segment-note.pdf"


@pytest.mark.parametrize("stem", EXPECTED)
def test_demo_pdf_to_json_and_excel(stem, tmp_path):
    reference = EXPECTED[stem]
    assert (
        main(["--input", str(EXAMPLES / f"{stem}.pdf"), "--output-dir", str(tmp_path)])
        == 0
    )
    payload = (tmp_path / f"{stem}.json").read_text(encoding="utf-8")
    report = FinancialReport.model_validate_json(payload)
    assert report.company_name == reference["company_name"]
    assert report.currency == reference["currency"]
    assert report.reporting_years == (2025, 2024)
    assert report.scope == "consolidated"
    assert [warning.code for warning in report.warnings] == reference["warnings"]
    workbook = load_workbook(tmp_path / f"{stem}.xlsx")
    assert workbook.sheetnames == [
        "Financial Summary",
        "Source Evidence",
        "Validation Report",
    ]
    summary = workbook["Financial Summary"]
    assert summary["B2"].value == report.company_name
    assert summary["B3"].value == report.currency
    assert summary["B5"].value == "Full currency units"
    assert summary.freeze_panes == "B7"
    assert len(summary._charts) == 1
    chart = summary._charts[0]
    assert chart.y_axis.scaling.min == 0
    assert chart.y_axis.numFmt.formatCode == "#,##0"
    assert chart.y_axis.tickLblPos == "nextTo"
    axis_title = chart.y_axis.title.tx.rich.p[0].r[0].t
    assert axis_title == f"{report.currency} (full currency units)"
    assert chart.dLbls.showVal
    assert chart.dLbls.dLblPos == "outEnd"
    cache = chart.series[0].val.numRef.numCache
    chart_amounts = {point.idx: point.v for point in cache.pt}
    assert chart_amounts == {
        index: amount
        for index, amount in enumerate(reversed(reference["amounts"]["revenue"]))
        if amount is not None
    }
    assert workbook["Source Evidence"].auto_filter.ref
    assert workbook["Validation Report"].auto_filter.ref

    for row, (metric, amounts) in enumerate(reference["amounts"].items(), 7):
        values = [value for value in report.financial_values if value.metric == metric]
        assert [value.amount for value in values] == amounts
        for column, value in enumerate(values, 2):
            cell = summary.cell(row, column)
            if value.amount is None:
                status = (
                    Status.MISSING
                    if stem == "missing-data-report"
                    else Status.AMBIGUOUS
                )
                assert value.status == status
                assert cell.value == status
            else:
                assert value.status == Status.EXTRACTED
                assert cell.data_type == "n"
                assert cell.value == value.amount
            for source in value.evidence:
                assert 2 <= source.source_page <= 3
                assert source.period == ReportingPeriod.CALENDAR_YEAR
                assert CALENDAR_YEARS in source.table_context
                assert source.header[source.column] == str(value.reporting_year)
                assert source.row[source.column] in source.source_excerpt
                assert source.unit_multiplier == (
                    1000000 if stem == "missing-data-report" else 1000
                )
                assert source.column == (
                    2
                    if (value.reporting_year == 2025) == (stem == "missing-data-report")
                    else 1
                )
    for row, (metric, expected) in enumerate(reference["percentages"].items(), 11):
        values = [item for item in report.calculations if item.metric == metric]
        for column, (item, percentage) in enumerate(
            zip(values, expected, strict=True), 2
        ):
            cell = summary.cell(row, column)
            if percentage is None:
                assert item.percentage is None
                assert item.explanation
                assert cell.value == "Unavailable"
            else:
                assert item.percentage == pytest.approx(
                    Decimal(percentage), abs=Decimal("0.005")
                )
                assert cell.value == pytest.approx(float(Decimal(percentage) / 100))
                assert "%" in cell.number_format
    if stem == "sample-annual-report":
        data = json.loads(payload)["financial_values"][0]
        assert data["amount"] == "48200000"
        assert data["original_amount"] == "48200"
        assert workbook["Source Evidence"]["H2"].value == "Revenue | 48,200 | 42,500"
        assert workbook["Source Evidence"]["I2"].value == "EUR thousands | 2025 | 2024"
    if stem == "ambiguous-report":
        revenue = report.financial_values[0]
        assert [source.source_page for source in revenue.evidence] == [2, 3]
        assert [source.row[source.column] for source in revenue.evidence] == [
            "72,400",
            "71,900",
        ]
        assert [
            warning.source_pages
            for warning in report.warnings
            if warning.code == "SCOPE_EXCLUDED"
        ] == [[4]]


def test_revenue_follows_pdf_contents(tmp_path):
    path = tmp_path / "sample-annual-report.pdf"
    generate_standard(path, revenue="49,876")
    report = validate_report(extract_report(read_pdf(path)))
    revenue = next(
        value for value in report.financial_values if value.metric == Metric.REVENUE
    )
    assert revenue.amount == Decimal("49876000")
    assert revenue.evidence[0].source_excerpt == "Revenue | 49,876 | 42,500"


def test_overwrite_requires_option_and_protects_the_pair(tmp_path, capsys):
    pdf = EXAMPLES / "sample-annual-report.pdf"
    args = ["--input", str(pdf), "--output-dir", str(tmp_path)]
    target = tmp_path / f"{pdf.stem}.json"
    target.write_text("existing output", encoding="utf-8")
    assert main(args) == 1
    assert "--overwrite" in capsys.readouterr().err
    assert target.read_text(encoding="utf-8") == "existing output"
    assert not (tmp_path / f"{pdf.stem}.xlsx").exists()
    assert main([*args, "--overwrite"]) == 0
    assert (
        json.loads(target.read_text(encoding="utf-8"))["company_name"]
        == "Nordwerk Industrial Systems"
    )


@pytest.mark.parametrize(
    "existing_extensions", [("xlsx", "json"), ("xlsx",), ("json",), ()]
)
def test_second_overwrite_failure_restores_previous_output_state(
    existing_extensions, tmp_path, monkeypatch, capsys
):
    pdf = EXAMPLES / "sample-annual-report.pdf"
    targets = {ext: tmp_path / f"{pdf.stem}.{ext}" for ext in ("xlsx", "json")}
    originals = {
        targets[ext]: f"original {ext}".encode() for ext in existing_extensions
    }
    for path, data in originals.items():
        path.write_bytes(data)
    replace = Path.replace

    def fail_second_replacement(source, target):
        if target == targets["json"]:
            raise PermissionError("could not replace second output")
        return replace(source, target)

    monkeypatch.setattr(Path, "replace", fail_second_replacement)
    args = ["--input", str(pdf), "--output-dir", str(tmp_path), "--overwrite"]
    assert main(args) == 1
    assert "could not replace second output" in capsys.readouterr().err
    assert {path: path.read_bytes() for path in tmp_path.iterdir()} == originals


def test_overwrite_rejects_directory_before_replacing_workbook(tmp_path, capsys):
    pdf = EXAMPLES / "sample-annual-report.pdf"
    workbook = tmp_path / f"{pdf.stem}.xlsx"
    workbook.write_bytes(b"existing workbook")
    json_target = tmp_path / f"{pdf.stem}.json"
    json_target.mkdir()
    args = ["--input", str(pdf), "--output-dir", str(tmp_path), "--overwrite"]
    assert main(args) == 1
    assert "Expected a regular file" in capsys.readouterr().err
    assert workbook.read_bytes() == b"existing workbook"
    assert set(tmp_path.iterdir()) == {workbook, json_target}


def test_successful_overwrite_replaces_both_outputs(tmp_path):
    pdf = tmp_path / "company.pdf"
    output = tmp_path / "output"
    args = ["--input", str(pdf), "--output-dir", str(output)]
    pdf.write_bytes((EXAMPLES / "sample-annual-report.pdf").read_bytes())
    assert main(args) == 0
    pdf.write_bytes((EXAMPLES / "missing-data-report.pdf").read_bytes())
    assert main([*args, "--overwrite"]) == 0
    workbook = load_workbook(output / "company.xlsx")
    payload = json.loads((output / "company.json").read_text())
    assert workbook["Financial Summary"]["B2"].value == "Harbor Vale Logistics"
    assert payload["company_name"] == "Harbor Vale Logistics"
    assert workbook["Financial Summary"]["B7"].value == 51400000
    assert payload["financial_values"][0]["amount"] == "51400000.0"
    assert sorted(p.name for p in output.iterdir()) == ["company.json", "company.xlsx"]


def test_failed_recovery_reports_preserved_backup(tmp_path, monkeypatch, capsys):
    pdf = EXAMPLES / "sample-annual-report.pdf"
    xlsx = tmp_path / f"{pdf.stem}.xlsx"
    json_target = tmp_path / f"{pdf.stem}.json"
    xlsx.write_bytes(b"existing workbook")
    json_target.write_bytes(b"existing report")
    replace = Path.replace

    def fail_replacement_and_recovery(source, target):
        if target == json_target:
            raise PermissionError("second output blocked")
        if source.parent.name.startswith(".financial-extractor-backup-"):
            raise PermissionError("restoring existing workbook blocked")
        return replace(source, target)

    monkeypatch.setattr(Path, "replace", fail_replacement_and_recovery)
    args = ["--input", str(pdf), "--output-dir", str(tmp_path), "--overwrite"]
    assert main(args) == 1
    (backup_dir,) = tmp_path.glob(".financial-extractor-backup-*")
    diagnostic = capsys.readouterr().err
    assert "second output blocked" in diagnostic
    assert "restoring existing workbook blocked" in diagnostic
    assert str(backup_dir) in diagnostic
    assert (backup_dir / xlsx.name).read_bytes() == b"existing workbook"
    assert json_target.read_bytes() == b"existing report"


def _read_cli_report(path, output_dir):
    assert main(["--input", str(path), "--output-dir", str(output_dir)]) == 0
    report = FinancialReport.model_validate_json(
        (output_dir / f"{path.stem}.json").read_bytes()
    )
    workbook = load_workbook(output_dir / f"{path.stem}.xlsx")
    return report, workbook


def test_annual_revenue_cannot_be_combined_with_interim_ebitda(tmp_path):
    pdf = tmp_path / "annual-and-interim.pdf"
    generate_report(
        pdf,
        "Review Company",
        "Fictional PDF for the review.",
        [
            statement(
                "Consolidated income statement",
                "EUR",
                ("2025", "2024"),
                [("Revenue", "100", "80")],
                period=CALENDAR_YEARS,
            ),
            statement(
                "Consolidated income statement - interim",
                "EUR",
                ("2025", "2024"),
                [("EBITDA", "9", "6")],
                "Six months ended 30 June.",
            ),
        ],
    )
    report, workbook = _read_cli_report(pdf, tmp_path / "out")
    margins = [c for c in report.calculations if c.metric == "ebitda_margin"]
    assert len(margins) == 2
    assert all(
        c.percentage is None and "full calendar-year" in c.explanation for c in margins
    )
    assert report.calculations[-1].percentage == Decimal("25")
    ebitda = report.financial_values[2]
    assert ebitda.amount == Decimal("9")
    assert ebitda.period == ReportingPeriod.INCOMPATIBLE
    assert "Six months ended 30 June." in ebitda.evidence[0].table_context
    assert [
        w.source_pages for w in report.warnings if w.code == "REPORTING_PERIOD"
    ] == [[3]]
    assert workbook["Financial Summary"]["B8"].value == 9
    assert workbook["Financial Summary"]["B11"].value == "Unavailable"


def test_six_month_revenue_cannot_be_compared_with_full_year_revenue(tmp_path):
    pdf = tmp_path / "mixed-growth-periods.pdf"
    generate_report(
        pdf,
        "Review Company",
        "Fictional PDF for the review.",
        [
            statement(
                "Consolidated income statement",
                "EUR",
                ("2025", "2024"),
                [("Revenue", "50", "80")],
                "2025 is six months ended 30 June. 2024 is twelve months ended 31 December.",
            )
        ],
    )
    report, workbook = _read_cli_report(pdf, tmp_path / "out")
    assert [v.amount for v in report.financial_values[:2]] == [50, 80]
    assert report.calculations[-1].percentage is None
    assert "full calendar-year" in report.calculations[-1].explanation
    assert [
        w.source_pages for w in report.warnings if w.code == "REPORTING_PERIOD"
    ] == [[2]]
    summary = workbook["Financial Summary"]
    assert summary["B14"].value == "Unavailable"
    chart = summary._charts[0]
    assert "unverified periods omitted" in chart.title.tx.rich.p[0].r[0].t
    assert chart.series[0].val.numRef.numCache.pt == []


def test_segment_note_pdf_cannot_supply_company_totals(tmp_path):
    report, workbook = _read_cli_report(SEGMENT_NOTE, tmp_path / "out")
    assert report.scope == "unknown"
    assert all(item.percentage is None for item in report.calculations)
    revenue = report.financial_values[0]
    assert revenue.status == Status.AMBIGUOUS
    assert revenue.amount is None
    assert revenue.evidence[0].row == ("Revenue", "30", "20")
    assert "North region segment only" in revenue.evidence[0].table_context
    assert [
        w.source_pages for w in report.warnings if w.code == "STATEMENT_IDENTITY"
    ] == [[2]]
    assert workbook["Financial Summary"]["B7"].value == "AMBIGUOUS"
    assert workbook["Source Evidence"]["C2"].value == "30"


def test_invalid_evidence_column_can_still_be_exported(tmp_path):
    draft = extract_report(read_pdf(EXAMPLES / "sample-annual-report.pdf")).model_dump()
    draft["disclosures"][0]["evidence"]["column"] = 99
    report = validate_report(ExtractedReport.model_validate(draft))
    path = tmp_path / "malformed-evidence.xlsx"
    write_excel(report, path)
    revenue = report.financial_values[0]
    assert revenue.status == Status.AMBIGUOUS
    assert any(w.code == "YEAR_COLUMN" for w in report.warnings)
    source = load_workbook(path)["Source Evidence"]
    assert source["C2"].value is None
    assert source["D2"].value is None
    assert source["H2"].value == "Revenue | 48,200 | 42,500"
    assert source["I2"].value == "EUR thousands | 2025 | 2024"
    assert source["K2"].value == "AMBIGUOUS"


@pytest.mark.parametrize(
    ("label", "token", "reason"),
    [
        ("Revenue", "9" * 310, "normalized magnitude"),
        ("EBITDA", "16.8049999999999999999999999999999999", "15 significant digits"),
    ],
)
def test_numeric_review_reproductions_are_rejected(label, token, reason, tmp_path):
    path = tmp_path / "numeric-range.pdf"
    canvas = Canvas(str(path))
    canvas.drawString(60, 785, "Company: Review Company")
    canvas.drawString(60, 750, "Consolidated income statement")
    canvas.drawString(60, 730, CALENDAR_YEARS)
    for x in (60, 160, 490, 540):
        canvas.line(x, 550, x, 700)
    for y in (550, 600, 650, 700):
        canvas.line(60, y, 540, y)
    rows = (("EUR", "2025", "2024"), ("Revenue", "100", "80"), ("EBITDA", "16", "6"))
    for y, (name, current, previous) in zip((675, 625, 575), rows, strict=True):
        canvas.drawString(70, y, name)
        canvas.drawString(500, y, previous)
        canvas.setFont("Helvetica", 1.8 if name == label == "Revenue" else 10)
        canvas.drawString(175, y, token if name == label else current)
        canvas.setFont("Helvetica", 10)
    canvas.save()

    report, workbook = _read_cli_report(path, tmp_path / "out")
    index = 0 if label == "Revenue" else 2
    value = report.financial_values[index]
    assert value.amount is None
    assert value.status == Status.AMBIGUOUS
    assert value.evidence[0].row[1] == token
    assert any(
        w.code == "NUMERIC_RANGE" and reason in w.message for w in report.warnings
    )
    assert report.calculations[0].percentage is None
    summary = workbook["Financial Summary"]
    assert summary.cell(7 + index // 2, 2).value == "AMBIGUOUS"
    assert summary["B11"].value == "Unavailable"
    if label == "Revenue":
        chart_points = summary._charts[0].series[0].val.numRef.numCache.pt
        assert {point.idx: point.v for point in chart_points} == {0: 80}


@pytest.mark.parametrize(
    ("kind", "message"),
    [
        ("missing", "Unable to read PDF"),
        ("broken", "Unable to read PDF"),
        ("blank", "OCR is unsupported"),
        ("text-only", "Unsupported document layout"),
    ],
)
def test_bad_input_exits_with_diagnostic(kind, message, tmp_path, capsys):
    path = tmp_path / f"{kind}.pdf"
    if kind == "broken":
        path.write_text("invalid PDF", encoding="utf-8")
    if kind in {"blank", "text-only"}:
        canvas = Canvas(str(path))
        if kind == "text-only":
            canvas.drawString(72, 720, "Revenue, EUR thousands, 2025 and 2024")
        canvas.showPage()
        canvas.save()
    assert main(["--input", str(path), "--output-dir", str(tmp_path / "out")]) == 1
    assert message in capsys.readouterr().err
    assert not (tmp_path / "out").exists()
