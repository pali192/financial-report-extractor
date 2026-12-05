# Financial Report Extractor

Financial Report Extractor reads income statement tables from local PDF annual reports and exports a traceable Excel workbook and a JSON report. It models a review task in corporate finance and M&A in which analysts collect comparable figures and verify each against its source disclosure.

The extractor uses deterministic rules and runs offline after installation. It requires no API keys or LLM. Python 3.12 or newer, pdfplumber, Pydantic, Decimal, openpyxl, and argparse power the application. ReportLab, pytest, and Ruff support the examples and development checks.

## Install and run

From the repository root on macOS or Linux:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -e .
python -m financial_extractor --help
python -m financial_extractor --input examples/sample-annual-report.pdf --output-dir output
```

Check that `python3 --version` reports Python 3.12 or newer before creating the environment.

The CLI writes `output/sample-annual-report.xlsx` and `output/sample-annual-report.json`. Existing files and symlinks are protected by default. With `--overwrite`, both targets must be absent or regular files. The CLI stages both reports, backs up existing files, and restores the previous state if a replacement fails. If restoration fails, the error gives the location of the retained backups. Recovery applies to handled errors in a single CLI run. Process termination and simultaneous writers are outside that guarantee.

A missing or unreadable PDF, a document without a usable text layer, or a wholly unsupported table layout exits with a diagnostic and no new report. A report containing missing or conflicting figures or an unverified table identity or reporting period can still export with warnings and evidence.

## Examples

| Input | What to check |
| --- | --- |
| [Standard annual report](examples/sample-annual-report.pdf) | EUR thousands, 16.80% and 16.00% EBITDA margins, and 13.41% revenue growth |
| [Missing data report](examples/missing-data-report.pdf) | USD millions, prior-year column first, negative current-year net income, and unavailable EBITDA margins |
| [Ambiguous report](examples/ambiguous-report.pdf) | Conflicting consolidated revenue, a matching prior-year disclosure, and a separate standalone statement |

The [Excel workbook](examples/sample-output/sample-annual-report.xlsx) and [JSON report](examples/sample-output/sample-annual-report.json) were generated from the standard PDF. All example companies and financial figures are fictional. The examples demonstrate behavior on the supported layouts.

## Pipeline

```mermaid
flowchart TD
    A[Local annual report PDF] --> B[pdfplumber text and ruled tables]
    B --> C[Deterministic extraction and Pydantic disclosures]
    C --> D[Validation and reconciliation]
    D --> E[Decimal calculations]
    E --> F[Validated report]
    F --> G[Excel workbook]
    F --> H[JSON report]
```

## Related Project

[Automated Deal Reporting](https://github.com/pali192/automated-deal-reporting) consumes the extractor's validated JSON directly to generate editable PowerPoint presentations and formatted Excel workbooks for corporate finance workflows.

Annual Report PDF → Financial Report Extractor → Validated JSON → Automated Deal Reporting → PowerPoint & Excel

You can install and run each CLI independently. The structured JSON data contract is the only integration point.

## Supported inputs

- Searchable PDFs with ruled, vertically separated tables. The first header cell contains `EUR` or `USD`, optionally with `thousands` or `millions` and an `in` prefix. Remaining header cells contain one or two distinct years from 1900 through 2099 in either order. The report uses the latest observed year and includes its immediate predecessor when available.
- Each financial row starts with a controlled, case-insensitive label. Revenue includes **Turnover** and **Net sales**. EBIT includes **Operating profit** and **Operating income**. Net income includes **Net profit**, **Profit for the year**, and **Profit for the period**. EBITDA has its own label and value.
- A `Company: <name>` line supplies the company name. Each eligible table has one same-page heading directly above it, such as `Consolidated income statement` or `Standalone income statement`. The classifier also accepts `statement of income` and `statement of profit or loss`, plural forms, and the standalone prefixes `stand-alone` and `company-only`. Recognized heading suffixes include `annual`, `full-year`, `interim`, `half-year`, and `quarterly`. The special `Consolidated income statement - comparative schedules` heading requires local text identifying the schedule as a reproduction of consolidated or group totals.
- Calculations require a local `Years ended 31 December.` declaration applying to every year column. A one-column table can use `Year ended 31 December.`. The declaration must occupy its own line above the ruled table, with no incompatible period cue in that table's local context. An interim, half-year, different year-end, or missing declaration makes the figures ineligible for comparisons. The parser supports this calendar-year convention only.
- Amounts use English-style comma grouping and a decimal point. Examples include `48,200`, `48.2`, and `(1,500)`. A standalone dash or blank cell is missing. Zero is numeric. Tokens such as `1.500`, which can also resemble thousands grouping, are flagged as ambiguous.

Image-only PDFs, borderless tables, merged headers, multi-page tables, footnote-marked cells, currency symbols in place of codes, fiscal labels such as `FY25`, and foreign separator conventions fall outside the supported layouts. Review the PDF when the report flags an unverified table or period.

## Financial validation and output

- The validator checks the metric label, row, physical column, year, and unit header carried by the extractor. It validates consistency within that evidence. Independent verification against the PDF remains a manual review step. JSON evidence includes a one-based PDF page number, whitespace-normalized row and header, detected heading, text above the table, and reporting-period classification. Workbook evidence retains the row and header and leaves the original-value cell blank for unverifiable mappings.
- Eligible consolidated statements take precedence. Standalone statements are used when they are the only verified scope. Broad financial-statement headings, segment disclosures, and other unverified table identities produce a warning and cannot supply company totals. If every table is unverified, the report preserves aligned candidate rows as ambiguous evidence.
- Multipliers of 1, 1,000, and 1,000,000 normalize amounts into full currency units. Currencies are preserved. The input limit is 15 significant digits after ignoring trailing zeros. Normalized amounts must be zero or have an absolute magnitude from 0.000001 through 1,000,000,000,000,000 full units. Out-of-contract values are ambiguous and retain their original source token. Repeated eligible disclosures that agree after normalization receive a duplicate warning. Disagreements for the same metric and year yield an ambiguous value and retain the supporting rows.
- Margins require positive revenue and comparable calendar-year, currency, and scope evidence. Growth uses the change from the preceding year divided by positive prior-year revenue. With a positive prior year, zero current revenue yields −100% growth and negative current revenue yields a decline greater than 100%. The original signed revenue is preserved. Unavailable calculations carry an explanation. The revenue chart leaves gaps for unresolved amounts and identifies when it omits negative revenue or unverified reporting periods.
- JSON stores Decimal amounts and percentages as strings and expresses percentages in percentage points. Missing and ambiguous amounts are `null`. Calculations use 60 significant digits of working precision. The workbook displays monetary amounts to two decimals and percentages rounded half up to two decimals, subject to Excel’s roughly 15-digit numeric precision. Its three sheets show the summary and revenue chart, source evidence, and validation findings. PDF-derived text is stored as literal cells.

## Tests and coverage

```bash
python -m pip install -e '.[dev]'
python -m pytest
python -m ruff check .
python -m ruff format --check .
```

On macOS with Python 3.14.5, all 84 tests passed and Ruff lint and format checks passed. Coverage.py measured **97.52% statement coverage** (630/646) and **92.61% branch coverage** (213/230) for `financial_extractor`. The suite covers all three demo workflows, financial validation, source evidence, workbook structure, and CLI export behavior. Workbook checks inspect cells and chart data programmatically. Desktop rendering in Excel and LibreOffice remains unverified.

The following commands reproduce the coverage run:

```bash
python -m pip install coverage
python -m coverage run --branch --source=financial_extractor -m pytest
python -m coverage report
```

The [demo generator](scripts/generate_demo_reports.py) recreates the fictional PDFs. The test suite compares the CLI results with the [reference values](examples/expected-results.json).

## Development acknowledgment

AI coding tools assisted with development and documentation.
