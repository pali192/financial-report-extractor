"""Validate provenance and reconcile comparable financial disclosures."""

import re
from collections import defaultdict
from decimal import Decimal, localcontext

from .extractor import LABELS, table_units
from .parser import ReportError
from .schemas import (
    Disclosure,
    ExtractedReport,
    FinancialReport,
    FinancialValue,
    Metric,
    ReportingPeriod,
    Scope,
    SourceEvidence,
    Status,
    ValidationWarning,
)

NUMBER = re.compile(r"(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)(?:\.[0-9]+)?")
AMBIGUOUS_DOT = re.compile(r"[1-9][0-9]{0,2}\.[0-9]{3}")
MISSING_TOKENS = {"", "-", "–", "—"}
MAX_SIGNIFICANT_DIGITS = 15
MIN_NONZERO_AMOUNT = Decimal("0.000001")
MAX_AMOUNT = Decimal("1000000000000000")


def parse_amount(token: str) -> Decimal | None:
    token = token.strip()
    if token in MISSING_TOKENS:
        return None
    negative = token.startswith(("-", "−")) or (
        token.startswith("(") and token.endswith(")")
    )
    if token.startswith("(") and token.endswith(")"):
        token = token[1:-1]
    elif token.startswith(("-", "−", "+")):
        token = token[1:]
    if AMBIGUOUS_DOT.fullmatch(token):
        raise ValueError(
            "A dot followed by three digits could be a grouping separator."
        )
    if not NUMBER.fullmatch(token):
        raise ValueError("Unsupported numeric format.")
    amount = Decimal(token.replace(",", ""))
    return amount.copy_negate() if negative else amount


def check_cell(source: SourceEvidence, metric: Metric, year: int) -> str:
    column = source.column
    if (
        column is None
        or not 1 <= column < len(source.header)
        or len(source.row) != len(source.header)
        or source.header[column] != str(year)
        or source.header.count(str(year)) != 1
        or LABELS.get(source.row[0].casefold()) != metric
    ):
        raise ValueError(
            "Unsupported table structure or mismatched label, column or year header."
        )
    return source.row[column]


def _normalize_amount(original: Decimal, multiplier: int) -> Decimal:
    digits = original.as_tuple().digits
    with localcontext() as context:
        context.prec = max(context.prec, len(digits) + 6)
        amount = original * multiplier
    magnitude = amount.copy_abs()
    if magnitude and not MIN_NONZERO_AMOUNT <= magnitude <= MAX_AMOUNT:
        raise ValueError(
            "The normalized magnitude must be zero or between 0.000001 and "
            "1,000,000,000,000,000 full currency units."
        )
    significant_digits = len("".join(map(str, digits)).rstrip("0"))
    if significant_digits > MAX_SIGNIFICANT_DIGITS:
        raise ValueError("The amount exceeds 15 significant digits.")
    return amount


def _resolve(
    metric: Metric,
    year: int,
    scope: Scope,
    sources: list[SourceEvidence],
    warnings: list[ValidationWarning],
) -> FinancialValue:
    def warn(code: str, message: str) -> None:
        warnings.append(
            ValidationWarning(
                code=code,
                message=message,
                metric=metric,
                reporting_year=year,
                source_pages=sorted({source.source_page for source in sources}),
            )
        )

    periods = {source.period for source in sources}
    period = ReportingPeriod.UNKNOWN
    if periods == {ReportingPeriod.CALENDAR_YEAR}:
        period = ReportingPeriod.CALENDAR_YEAR
    elif ReportingPeriod.INCOMPATIBLE in periods:
        period = ReportingPeriod.INCOMPATIBLE

    if scope == Scope.UNKNOWN and sources:
        return FinancialValue(
            metric=metric,
            reporting_year=year,
            scope=scope,
            period=period,
            status=Status.AMBIGUOUS,
            evidence=sources,
        )

    valid = []
    uncertain = False
    for source in sources:
        try:
            token = check_cell(source, metric, year)
        except ValueError as error:
            warn("YEAR_COLUMN", str(error))
            uncertain = True
            continue
        if (
            source.currency is None
            or source.unit_multiplier is None
            or table_units(source.header[0])
            != (source.currency, source.unit_multiplier)
        ):
            warn(
                "CURRENCY_OR_UNIT",
                f"Unsupported or ambiguous currency/units: {source.header[0]!r}.",
            )
            uncertain = True
            continue
        try:
            original = parse_amount(token)
        except ValueError as error:
            warn("NUMERIC_FORMAT", f"{error} Source cell: {token!r}.")
            uncertain = True
            continue
        if original is not None:
            try:
                amount = _normalize_amount(original, source.unit_multiplier)
            except ValueError as error:
                warn("NUMERIC_RANGE", str(error))
                uncertain = True
                continue
            valid.append((source, original, amount))

    distinct = {(source.currency, amount) for source, _, amount in valid}
    if len(distinct) > 1:
        warn("CONFLICT", "Disclosures disagree on normalized amounts or currencies.")
        uncertain = True
    elif len(valid) > 1:
        warn("DUPLICATE", "Multiple disclosures report the same normalized amount.")

    if uncertain:
        return FinancialValue(
            metric=metric,
            reporting_year=year,
            scope=scope,
            period=period,
            status=Status.AMBIGUOUS,
            evidence=sources,
        )
    if not valid:
        warn(
            "MISSING", "No numeric value was reported in the selected statement scope."
        )
        return FinancialValue(
            metric=metric,
            reporting_year=year,
            scope=scope,
            period=period,
            status=Status.MISSING,
            evidence=sources,
        )
    primary, original, amount = valid[0]
    return FinancialValue(
        metric=metric,
        reporting_year=year,
        scope=scope,
        period=period,
        status=Status.EXTRACTED,
        amount=amount,
        original_amount=original,
        currency=primary.currency,
        unit_multiplier=primary.unit_multiplier,
        evidence=sources,
    )


def validate_report(extracted: ExtractedReport) -> FinancialReport:
    warnings = list(extracted.warnings)
    scopes = {entry.evidence.scope for entry in extracted.disclosures}
    scope = next(
        candidate
        for candidate in (Scope.CONSOLIDATED, Scope.STANDALONE, Scope.UNKNOWN)
        if candidate in scopes
    )
    selected = [
        entry for entry in extracted.disclosures if entry.evidence.scope == scope
    ]
    excluded = {
        entry.evidence.source_page
        for entry in extracted.disclosures
        if entry.evidence.scope not in (scope, Scope.UNKNOWN)
    }
    if excluded:
        warnings.append(
            ValidationWarning(
                code="SCOPE_EXCLUDED",
                message=f"Disclosures outside the selected {scope} scope were excluded.",
                source_pages=sorted(excluded),
            )
        )
    unidentified = {
        entry.evidence.source_page
        for entry in extracted.disclosures
        if entry.evidence.scope == Scope.UNKNOWN
    }
    if unidentified:
        warnings.append(
            ValidationWarning(
                code="STATEMENT_IDENTITY",
                message=(
                    "Unverified tables are excluded from company totals. Check for a "
                    "supported income statement heading and review any note, segment "
                    "or schedule qualifiers."
                ),
                source_pages=sorted(unidentified),
            )
        )

    observed_years = {
        entry.reporting_year for entry in selected if entry.reporting_year is not None
    }
    if not observed_years:
        raise ReportError(
            f"No usable reporting-year headers were found in the {scope} statements."
        )
    latest = max(observed_years)
    years = tuple(year for year in (latest, latest - 1) if year in observed_years)
    if len(observed_years) > len(years):
        warnings.append(
            ValidationWarning(
                code="YEAR_RANGE",
                message=f"Reporting years outside {latest} and {latest - 1} were excluded.",
            )
        )
    if len(years) == 1:
        warnings.append(
            ValidationWarning(
                code="COMPARATIVE_YEAR",
                reporting_year=latest,
                message=f"No column for the previous reporting year ({latest - 1}) was found.",
            )
        )

    grouped: dict[Metric, list[Disclosure]] = defaultdict(list)
    for entry in selected:
        grouped[entry.metric].append(entry)
    values = [
        _resolve(
            metric,
            year,
            scope,
            [
                entry.evidence
                for entry in grouped[metric]
                if entry.reporting_year in (year, None)
            ],
            warnings,
        )
        for metric in Metric
        for year in years
    ]
    relevant = [
        entry.evidence for entry in selected if entry.reporting_year in (*years, None)
    ]
    if scope != Scope.UNKNOWN:
        for period, message in (
            (
                ReportingPeriod.INCOMPATIBLE,
                "A table identifies an interim or incompatible reporting period. "
                "Use comparable full calendar-year statements for calculations.",
            ),
            (
                ReportingPeriod.UNKNOWN,
                "A full calendar-year period could not be established. Check for "
                "an explicit December 31 year-end declaration above the table.",
            ),
        ):
            pages = sorted(
                {source.source_page for source in relevant if source.period == period}
            )
            if pages:
                warnings.append(
                    ValidationWarning(
                        code="REPORTING_PERIOD", message=message, source_pages=pages
                    )
                )
    currencies = {source.currency for source in relevant if source.currency is not None}
    if len(currencies) > 1:
        warnings.append(
            ValidationWarning(
                code="MIXED_CURRENCIES",
                message="The selected statements disclose multiple currencies.",
            )
        )
    if any(source.currency is None for source in relevant) or len(currencies) != 1:
        currency = None
    else:
        currency = next(iter(currencies))
    units = {
        source.unit_multiplier
        for source in relevant
        if source.unit_multiplier is not None
    }
    if len(units) > 1:
        warnings.append(
            ValidationWarning(
                code="MIXED_UNITS",
                message="The selected statements use multiple scales. Amounts are shown in full units.",
            )
        )
    return FinancialReport(
        company_name=extracted.company_name,
        reporting_years=years,
        currency=currency,
        scope=scope,
        financial_values=values,
        warnings=warnings,
    )
