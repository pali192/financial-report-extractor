from decimal import Decimal

import pytest
from openpyxl import load_workbook

from financial_extractor.calculations import calculate, display_percentage
from financial_extractor.exporter import write_excel
from financial_extractor.extractor import extract_report, table_units
from financial_extractor.parser import PDFDocument, PDFTable
from financial_extractor.schemas import Metric, ReportingPeriod, Status
from financial_extractor.validator import parse_amount, validate_report


def table(
    *rows,
    units="EUR",
    years=("2025", "2024"),
    scope="Consolidated income statement",
    period="Years ended 31 December.",
    page=2,
):
    return PDFTable(page, f"{scope}\n{period}", ((units, *years), *rows))


def extract(*tables, company="Test Company"):
    return extract_report(PDFDocument((f"Company: {company}",), tables))


def value(report, metric, year=2025):
    return next(
        item
        for item in report.financial_values
        if (item.metric, item.reporting_year) == (metric, year)
    )


@pytest.mark.parametrize(
    ("token", "expected"),
    [
        ("48,200", "48200"),
        ("48.2", "48.2"),
        ("(1,500)", "-1500"),
        ("0", "0"),
        ("−42", "-42"),
        ("+42", "42"),
        ("", None),
        ("-", None),
        ("–", None),
        ("—", None),
    ],
)
def test_numeric_tokens(token, expected):
    assert parse_amount(token) == (None if expected is None else Decimal(expected))


@pytest.mark.parametrize(
    "token", ["48,2", "1.500,00", "1 500", "NaN", "1,23,456", "(-5)"]
)
def test_unsupported_numeric_tokens(token):
    with pytest.raises(ValueError, match="Unsupported numeric format"):
        parse_amount(token)


@pytest.mark.parametrize("currency", ["EUR", "USD"])
@pytest.mark.parametrize(
    ("scale", "multiplier"), [("", 1), (" thousands", 1000), (" millions", 1000000)]
)
def test_reporting_units(currency, scale, multiplier):
    assert table_units(currency + scale) == (currency, multiplier)


def test_controlled_labels_and_zero_distinct_from_missing():
    report = validate_report(
        extract(
            table(
                ("Revenue growth", "12", "9"),
                ("Turnover", "0", "-"),
                ("Operating profit", "4", "3"),
                ("Profit for the period", "2", ""),
            )
        )
    )
    assert value(report, Metric.REVENUE).amount == Decimal("0")
    assert value(report, Metric.REVENUE, 2024).status == Status.MISSING
    assert value(report, Metric.EBITDA).status == Status.MISSING
    assert value(report, Metric.EBIT).amount == 4
    assert value(report, Metric.NET_INCOME).amount == 2


def test_currency_mismatch_blocks_ratios():
    report = validate_report(
        extract(
            table(("Revenue", "10", "9")),
            table(("EBITDA", "1.5", "1"), units="USD", page=3),
        )
    )
    margin = calculate(report)[0]
    assert margin.percentage is None
    assert "currencies" in margin.explanation
    assert report.currency is None
    assert any(warning.code == "MIXED_CURRENCIES" for warning in report.warnings)


def test_duplicate_amounts_in_different_units_can_agree():
    report = validate_report(
        extract(
            table(("Revenue", "51.4", "48.2"), units="USD millions"),
            table(("Net sales", "51,400", "48,200"), units="USD thousands", page=3),
        )
    )
    revenue = value(report, Metric.REVENUE)
    assert revenue.amount == Decimal("51400000")
    assert revenue.original_amount == Decimal("51.4")
    assert revenue.unit_multiplier == 1000000
    assert {warning.code for warning in report.warnings} >= {"DUPLICATE", "MIXED_UNITS"}


def test_cross_currency_disclosures_for_same_value_are_ambiguous():
    report = validate_report(
        extract(
            table(("Revenue", "10", "9")),
            table(("Revenue", "10", "9"), units="USD", page=3),
        )
    )
    assert value(report, Metric.REVENUE).status == Status.AMBIGUOUS
    assert value(report, Metric.REVENUE).amount is None


@pytest.mark.parametrize(
    ("other", "code"),
    [
        (table(("Revenue", "12", "14"), years=("2025", "2025")), "YEAR_COLUMN"),
        (table(("Revenue", "12", None)), "YEAR_COLUMN"),
        (table(("Revenue", "12", "14"), units="EUR or USD"), "CURRENCY_OR_UNIT"),
        (table(("Revenue", "12", "14"), units="EUR billions"), "CURRENCY_OR_UNIT"),
        (table(("Revenue", "12,2", "14")), "NUMERIC_FORMAT"),
        (table(("Revenue", "1.500", "14")), "NUMERIC_FORMAT"),
    ],
)
def test_unresolved_disclosures_are_not_silently_discarded(other, code):
    report = validate_report(extract(table(("Revenue", "10", "9")), other))
    assert value(report, Metric.REVENUE).status == Status.AMBIGUOUS
    assert value(report, Metric.REVENUE).amount is None
    assert any(warning.code == code for warning in report.warnings)


def test_validator_checks_year_against_its_physical_column():
    draft = extract(table(("Revenue", "100", "80")))
    draft.disclosures[0].evidence.column = 2
    report = validate_report(draft)
    assert value(report, Metric.REVENUE).status == Status.AMBIGUOUS
    assert value(report, Metric.REVENUE, 2024).amount == 80
    assert any(warning.code == "YEAR_COLUMN" for warning in report.warnings)


def test_consolidated_missing_metric_is_not_filled_by_standalone_data():
    report = validate_report(
        extract(
            table(("Revenue", "100", "80")),
            table(("EBITDA", "20", "16"), scope="Standalone income statement", page=3),
        )
    )
    assert value(report, Metric.EBITDA).status == Status.MISSING
    assert value(report, Metric.EBITDA).evidence == []


@pytest.mark.parametrize(
    ("previous", "expected_reason"),
    [("0", "must be positive"), ("(10)", "must be positive"), ("-", "missing")],
)
def test_unavailable_growth(previous, expected_reason):
    report = validate_report(extract(table(("Revenue", "10", previous))))
    growth = calculate(report)[-1]
    assert growth.percentage is None
    assert expected_reason in growth.explanation


def test_zero_revenue_and_negative_margin():
    report = validate_report(
        extract(table(("Revenue", "0", "10"), ("Net income", "5", "(2)")))
    )
    net_margins = [
        item for item in calculate(report) if item.metric == "net_profit_margin"
    ]
    assert net_margins[0].percentage is None
    assert (
        net_margins[0].explanation == "Revenue must be positive to calculate a margin."
    )
    assert net_margins[1].percentage == Decimal("-20")
    assert display_percentage(Decimal("-1.235")) == Decimal("-1.24")


def test_unknown_scope_blocks_ratios():
    report = validate_report(
        extract(
            table(
                ("Revenue", "20", "10"), ("EBITDA", "5", "4"), scope="Income statement"
            )
        )
    )
    assert calculate(report)[0].percentage is None
    assert "scope" in calculate(report)[0].explanation
    revenue = value(report, Metric.REVENUE)
    assert revenue.status == Status.AMBIGUOUS
    assert revenue.amount is None
    assert revenue.evidence[0].row == ("Revenue", "20", "10")


@pytest.mark.parametrize(
    ("declaration", "period_status"),
    [
        ("", ReportingPeriod.UNKNOWN),
        ("Annual results", ReportingPeriod.UNKNOWN),
        ("Year ended 31 December.", ReportingPeriod.UNKNOWN),
        ("Half-year results", ReportingPeriod.INCOMPATIBLE),
        ("Years ended 30 June.", ReportingPeriod.INCOMPATIBLE),
        ("Years ended 31 December.\n53-week year", ReportingPeriod.INCOMPATIBLE),
        ("Years ended 31 December.\nInterim results", ReportingPeriod.INCOMPATIBLE),
        ("Years ended 31 December.", ReportingPeriod.CALENDAR_YEAR),
    ],
)
def test_reporting_period_evidence(declaration, period_status):
    report = validate_report(
        extract(
            table(("Revenue", "20", "10"), ("EBITDA", "5", "4"), period=declaration)
        )
    )
    revenue = value(report, Metric.REVENUE)
    assert revenue.amount == Decimal("20")
    assert revenue.period == period_status
    assert revenue.evidence[0].period == period_status
    if period_status == ReportingPeriod.CALENDAR_YEAR:
        assert calculate(report)[0].percentage == Decimal("25")
        assert all(w.code != "REPORTING_PERIOD" for w in report.warnings)
    else:
        assert calculate(report)[0].percentage is None
        assert {w.code for w in report.warnings} >= {"REPORTING_PERIOD"}


def test_segment_context_excludes_table_even_with_income_statement_heading():
    report = validate_report(
        extract(
            table(("Revenue", "100", "80"), ("EBITDA", "10", "8")),
            table(
                ("Revenue", "30", "20"),
                scope="Consolidated income statement\nNote 3. North region segment only.",
                page=3,
            ),
        )
    )
    assert value(report, Metric.REVENUE).amount == Decimal("100")
    assert calculate(report)[0].percentage == Decimal("10")
    assert [
        w.source_pages for w in report.warnings if w.code == "STATEMENT_IDENTITY"
    ] == [[3]]
    assert all(w.code != "CONFLICT" for w in report.warnings)


@pytest.mark.parametrize(
    ("current", "expected_growth", "chart_points"),
    [
        ("0", Decimal("-100"), {0: 80, 1: 0}),
        ("(100)", Decimal("-225"), {0: 80}),
    ],
)
def test_nonpositive_current_revenue(current, expected_growth, chart_points, tmp_path):
    report = validate_report(
        extract(
            table(
                ("Revenue", current, "80"),
                ("EBITDA", "(20)", "8"),
                ("EBIT", "(15)", "6"),
                ("Net income", "(10)", "4"),
            )
        )
    )
    report.calculations = calculate(report)
    assert value(report, Metric.REVENUE).amount == parse_amount(current)
    for calculation in report.calculations[:3]:
        assert calculation.percentage is None
        assert "Revenue must be positive" in calculation.explanation
    assert report.calculations[-1].percentage == expected_growth
    path = tmp_path / "nonpositive.xlsx"
    write_excel(report, path)
    sheet = load_workbook(path)["Financial Summary"]
    assert sheet["B7"].value == parse_amount(current)
    chart = sheet._charts[0]
    points = chart.series[0].val.numRef.numCache.pt
    assert {point.idx: point.v for point in points} == chart_points
    if current != "0":
        assert "negative revenue omitted" in chart.title.tx.rich.p[0].r[0].t


@pytest.mark.parametrize(
    ("token", "units", "expected"),
    [
        ("1000000000", "EUR millions", Decimal("1000000000000000")),
        ("1000000001", "EUR millions", None),
        ("0.000000001", "EUR thousands", Decimal("0.000001")),
        ("0.000000001", "EUR", None),
        ("0.000000000", "EUR", Decimal("0")),
        ("123456789012345", "EUR", Decimal("123456789012345")),
        ("123456789012345.1", "EUR", None),
    ],
)
def test_numeric_contract_applies_after_unit_normalization(token, units, expected):
    report = validate_report(extract(table(("Revenue", token, "80"), units=units)))
    revenue = value(report, Metric.REVENUE)
    assert revenue.amount == expected
    assert revenue.evidence[0].row[1] == token
    assert (revenue.status == Status.AMBIGUOUS) == (expected is None)
    assert any(w.code == "NUMERIC_RANGE" for w in report.warnings) == (expected is None)


def test_nonconsecutive_years_export_without_inventing_comparative(tmp_path):
    report = validate_report(
        extract(table(("Revenue", "20", "10"), years=("2025", "2023")))
    )
    assert report.reporting_years == (2025,)
    assert {warning.code for warning in report.warnings} >= {
        "YEAR_RANGE",
        "COMPARATIVE_YEAR",
    }
    report.calculations = calculate(report)
    assert report.calculations[-1].percentage is None
    path = tmp_path / "single.xlsx"
    write_excel(report, path)
    assert load_workbook(path)["Financial Summary"]["B7"].value == 20


@pytest.mark.parametrize("prefix", ["=", "+", "-", "@"])
def test_untrusted_spreadsheet_text_is_explicitly_a_string(prefix, tmp_path):
    text = f"{prefix}SUM(2,2)"
    report = validate_report(extract(table(("Revenue", text, "10")), company=text))
    report.calculations = calculate(report)
    path = tmp_path / "untrusted.xlsx"
    write_excel(report, path)
    workbook = load_workbook(path)
    for cell in (
        workbook["Financial Summary"]["B2"],
        workbook["Source Evidence"]["C2"],
    ):
        assert cell.value == text
        assert cell.data_type == "s"
