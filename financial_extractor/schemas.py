"""Shared models for extracted evidence and validated report outputs."""

from decimal import Decimal
from enum import StrEnum
from typing import Annotated, Literal

from pydantic import BaseModel, Field, model_validator

Currency = Literal["EUR", "USD"]
Year = Annotated[int, Field(ge=1900, le=2099)]
Multiplier = Literal[1, 1000, 1000000]


class Metric(StrEnum):
    REVENUE = "revenue"
    EBITDA = "ebitda"
    EBIT = "ebit"
    NET_INCOME = "net_income"


class Status(StrEnum):
    EXTRACTED = "EXTRACTED"
    MISSING = "MISSING"
    AMBIGUOUS = "AMBIGUOUS"


class Scope(StrEnum):
    CONSOLIDATED = "consolidated"
    STANDALONE = "standalone"
    UNKNOWN = "unknown"


class ReportingPeriod(StrEnum):
    CALENDAR_YEAR = "calendar_year"
    INCOMPATIBLE = "incompatible"
    UNKNOWN = "unknown"


class SourceEvidence(BaseModel):
    source_page: int = Field(ge=1)
    row: tuple[str, ...]
    header: tuple[str, ...]
    source_excerpt: str
    source_context: str
    statement_heading: str | None = None
    table_context: str = ""
    period: ReportingPeriod = ReportingPeriod.UNKNOWN
    column: int | None = Field(default=None, ge=1)
    scope: Scope
    currency: Currency | None = None
    original_units: str | None = None
    unit_multiplier: Multiplier | None = None


class Disclosure(BaseModel):
    metric: Metric
    reporting_year: Year | None
    evidence: SourceEvidence


class ValidationWarning(BaseModel):
    code: str
    message: str
    metric: Metric | None = None
    reporting_year: Year | None = None
    source_pages: list[int] = Field(default_factory=list)


class ExtractedReport(BaseModel):
    company_name: str | None
    disclosures: list[Disclosure]
    warnings: list[ValidationWarning] = Field(default_factory=list)


class FinancialValue(BaseModel):
    metric: Metric
    reporting_year: Year
    status: Status
    scope: Scope
    period: ReportingPeriod = ReportingPeriod.UNKNOWN
    amount: Decimal | None = None
    currency: Currency | None = None
    original_amount: Decimal | None = None
    unit_multiplier: Multiplier | None = None
    evidence: list[SourceEvidence] = Field(default_factory=list)

    @model_validator(mode="after")
    def check_amount(self) -> "FinancialValue":
        details = (
            self.amount,
            self.currency,
            self.original_amount,
            self.unit_multiplier,
        )
        if self.status == Status.EXTRACTED:
            if any(detail is None for detail in details) or not self.evidence:
                raise ValueError(
                    "An extracted value requires an amount, units and source evidence."
                )
        elif self.amount is not None or self.original_amount is not None:
            raise ValueError("Unresolved values must have null amounts.")
        return self


class Calculation(BaseModel):
    metric: Literal[
        "ebitda_margin", "ebit_margin", "net_profit_margin", "revenue_growth"
    ]
    reporting_year: Year
    percentage: Decimal | None = None
    explanation: str | None = None


class FinancialReport(BaseModel):
    company_name: str | None
    reporting_years: tuple[Year, ...] = Field(min_length=1, max_length=2)
    currency: Currency | None
    scope: Scope
    financial_values: list[FinancialValue]
    warnings: list[ValidationWarning]
    calculations: list[Calculation] = Field(default_factory=list)
