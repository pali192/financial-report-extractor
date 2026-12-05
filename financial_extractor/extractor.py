"""Map supported PDF table rows to financial disclosures with provenance."""

import re
from typing import cast

from .parser import PDFDocument, ReportError
from .schemas import (
    Currency,
    Disclosure,
    ExtractedReport,
    Metric,
    Multiplier,
    ReportingPeriod,
    Scope,
    SourceEvidence,
    ValidationWarning,
)

LABELS = {
    "revenue": Metric.REVENUE,
    "turnover": Metric.REVENUE,
    "net sales": Metric.REVENUE,
    "ebitda": Metric.EBITDA,
    "ebit": Metric.EBIT,
    "operating profit": Metric.EBIT,
    "operating income": Metric.EBIT,
    "net income": Metric.NET_INCOME,
    "net profit": Metric.NET_INCOME,
    "profit for the year": Metric.NET_INCOME,
    "profit for the period": Metric.NET_INCOME,
}
YEAR = re.compile(r"(?:19|20)[0-9]{2}")
UNITS = re.compile(r"(?:in )?(EUR|USD)(?: (thousands|millions))?", re.IGNORECASE)
SCOPE_HEADING = re.compile(
    r"^(consolidated|standalone|stand-alone|company-only) "
    r"(?:income statements?|statements? of (?:profit or loss|income))"
    r"(?:[ \t]*[-–—:][ \t]*(comparative[ \t]*\n[ \t]*schedules|.+))?$",
    re.IGNORECASE | re.MULTILINE,
)
PARTIAL_DISCLOSURE = re.compile(
    r"\b(?:segments?|regions?|regional|geograph(?:ic|ical)|divisions?|business units?|"
    r"notes? (?:[0-9]+|to)|pro forma|forecasts?|budgets?|"
    r"(?:discontinued|continuing) operations only)\b",
    re.IGNORECASE,
)
REPRODUCED_TOTALS = re.compile(
    r"\breproduces? the (?:group|consolidated) (?:revenue )?totals\b", re.IGNORECASE
)
PERIOD_QUALIFIERS = {"annual", "full-year", "interim", "half-year", "quarterly"}
CALENDAR_YEAR = re.compile(r"^(years?) ended 31 December\.?$", re.IGNORECASE)
OTHER_PERIOD = re.compile(
    r"\b(?:interim|half[- ]year(?:ly)?|(?:first|second) half|quarters?|quarterly|q[1-4]|"
    r"year[- ]to[- ]date|ytd|"
    r"(?:[1-9]|1[01]|one|two|three|four|five|six|seven|eight|nine|ten|eleven)[ -]+months?|"
    r"[0-9]{1,2}[ -]+weeks?|"
    r"years?\s+(?:ended|ending))\b",
    re.IGNORECASE,
)


def table_years(header: tuple[str, ...]) -> tuple[int, ...]:
    columns = header[1:]
    if not 1 <= len(columns) <= 2 or not all(YEAR.fullmatch(cell) for cell in columns):
        return ()
    years = tuple(map(int, columns))
    return years if len(set(years)) == len(years) else ()


def table_units(header: str) -> tuple[Currency | None, Multiplier | None]:
    match = UNITS.fullmatch(header)
    if not match:
        return None, None
    currency, scale = match.groups()
    multiplier = {None: 1, "thousands": 1000, "millions": 1000000}
    return cast(Currency, currency.upper()), cast(
        Multiplier, multiplier[scale and scale.lower()]
    )


def _statement_scope(context: str) -> tuple[Scope, str | None]:
    matches = list(SCOPE_HEADING.finditer(context))
    heading = " | ".join(" ".join(match[0].split()) for match in matches) or None
    if len(matches) != 1 or PARTIAL_DISCLOSURE.search(context):
        return Scope.UNKNOWN, heading
    match = matches[0]
    consolidated = match[1].casefold() == "consolidated"
    qualifier = " ".join((match[2] or "").casefold().split())
    if qualifier == "comparative schedules":
        if not consolidated or not REPRODUCED_TOTALS.search(context[match.end() :]):
            return Scope.UNKNOWN, heading
    elif qualifier and qualifier not in PERIOD_QUALIFIERS:
        return Scope.UNKNOWN, heading
    return (Scope.CONSOLIDATED if consolidated else Scope.STANDALONE), heading


def _reporting_period(context: str, years: tuple[int, ...]) -> ReportingPeriod:
    declarations = []
    remaining = []
    for line in context.splitlines():
        declaration = CALENDAR_YEAR.fullmatch(line.strip())
        if declaration:
            declarations.append(declaration[1].casefold())
        else:
            remaining.append(line)
    if OTHER_PERIOD.search(" ".join(remaining)):
        return ReportingPeriod.INCOMPATIBLE
    if declarations == ["years"] or (declarations == ["year"] and len(years) == 1):
        return ReportingPeriod.CALENDAR_YEAR
    return ReportingPeriod.UNKNOWN


def extract_report(document: PDFDocument) -> ExtractedReport:
    company_names = {
        match.strip()
        for page in document.page_texts
        for match in re.findall(
            r"^Company:[ \t]*([^\n]+)", page, re.MULTILINE | re.IGNORECASE
        )
        if match.strip()
    }
    company = next(iter(company_names)) if len(company_names) == 1 else None
    warnings = []
    disclosures = []
    if not company:
        warnings.append(
            ValidationWarning(
                code="COMPANY_NAME", message="No unique Company: line was found."
            )
        )

    for table in document.tables:
        if not table.rows:
            continue
        raw_header, *rows = table.rows
        if not raw_header:
            continue
        header = tuple(cell or "" for cell in raw_header)
        context = table.preceding_text
        scope, statement_heading = _statement_scope(context)
        years = table_years(header)
        period = _reporting_period(context, years)
        currency, multiplier = table_units(header[0])
        for raw_row in rows:
            row = tuple(cell or "" for cell in raw_row)
            metric = LABELS.get(row[0].casefold()) if row else None
            if metric is None:
                continue
            aligned = (
                years
                and len(row) == len(header)
                and None not in raw_header
                and None not in raw_row
            )
            columns = enumerate(years, 1) if aligned else [(None, None)]
            for column, year in columns:
                evidence = SourceEvidence(
                    source_page=table.page,
                    row=row,
                    header=header,
                    source_excerpt=" | ".join(row),
                    source_context=" | ".join(header),
                    statement_heading=statement_heading,
                    table_context=context,
                    period=period,
                    column=column,
                    scope=scope,
                    currency=currency,
                    original_units=header[0] or None,
                    unit_multiplier=multiplier,
                )
                disclosures.append(
                    Disclosure(metric=metric, reporting_year=year, evidence=evidence)
                )

    if not any(disclosure.reporting_year is not None for disclosure in disclosures):
        raise ReportError(
            "Unsupported document layout: no ruled financial table with a recognized metric "
            "and one or two distinct reporting-year columns was found."
        )
    return ExtractedReport(
        company_name=company, disclosures=disclosures, warnings=warnings
    )
