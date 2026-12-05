"""Compute percentages from validated financial values."""

from decimal import ROUND_HALF_UP, Decimal, localcontext

from .schemas import (
    Calculation,
    FinancialReport,
    FinancialValue,
    Metric,
    ReportingPeriod,
    Scope,
    Status,
)

MARGINS = (
    ("ebitda_margin", Metric.EBITDA),
    ("ebit_margin", Metric.EBIT),
    ("net_profit_margin", Metric.NET_INCOME),
)
# Allows exact subtraction across the supported amount scales before division.
CALCULATION_PRECISION = 60


def display_percentage(percentage: Decimal) -> Decimal:
    with localcontext() as context:
        context.prec = max(context.prec, percentage.adjusted() + 4)
        return percentage.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _comparable_amounts(
    first: FinancialValue | None, second: FinancialValue | None
) -> tuple[Decimal, Decimal] | str:
    if first is None or second is None:
        return "The required reporting period is unavailable."
    if first.scope == Scope.UNKNOWN or first.scope != second.scope:
        return "A common statement scope could not be established."
    for value in (first, second):
        if value.status != Status.EXTRACTED or value.amount is None:
            return f"{value.metric.value} for {value.reporting_year} is {value.status.lower()}."
        if value.period != ReportingPeriod.CALENDAR_YEAR:
            return (
                f"{value.metric.value} for {value.reporting_year} lacks a comparable "
                "full calendar-year reporting period."
            )
    if first.currency is None or first.currency != second.currency:
        return "The required amounts use different or unknown currencies."
    return first.amount, second.amount


def calculate(report: FinancialReport) -> list[Calculation]:
    values = {
        (value.metric, value.reporting_year): value for value in report.financial_values
    }
    results = []
    for year in report.reporting_years:
        revenue = values.get((Metric.REVENUE, year))
        for name, metric in MARGINS:
            numerator = values.get((metric, year))
            amounts = _comparable_amounts(numerator, revenue)
            percentage = None
            issue = None
            if isinstance(amounts, str):
                issue = amounts
            elif amounts[1] <= 0:
                issue = "Revenue must be positive to calculate a margin."
            else:
                with localcontext() as context:
                    context.prec = CALCULATION_PRECISION
                    percentage = amounts[0] * 100 / amounts[1]
            results.append(
                Calculation(
                    metric=name,
                    reporting_year=year,
                    percentage=percentage,
                    explanation=issue,
                )
            )

    latest = max(report.reporting_years)
    current = values.get((Metric.REVENUE, latest))
    previous = values.get((Metric.REVENUE, latest - 1))
    amounts = _comparable_amounts(current, previous)
    percentage = None
    issue = None
    if isinstance(amounts, str):
        issue = amounts
    elif amounts[1] <= 0:
        issue = "Previous-year revenue must be positive."
    else:
        current_amount, previous_amount = amounts
        with localcontext() as context:
            context.prec = CALCULATION_PRECISION
            percentage = (current_amount - previous_amount) * 100 / previous_amount
    results.append(
        Calculation(
            metric="revenue_growth",
            reporting_year=latest,
            percentage=percentage,
            explanation=issue,
        )
    )
    return results
