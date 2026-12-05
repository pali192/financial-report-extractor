"""Generate reproducible, fictional annual reports with searchable text and ruled tables."""

from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import (
    Flowable,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

NAVY = colors.HexColor("#183049")
SLATE = colors.HexColor("#EBEFF3")
CALENDAR_YEARS = "Years ended 31 December."
STYLES = getSampleStyleSheet()
for name in ("Title", "Heading1", "Heading2"):
    STYLES[name].textColor = NAVY


def statement(
    heading: str,
    units: str,
    years: tuple[str, str],
    rows: list[tuple[str, str, str]],
    description: str = "",
    *,
    period: str = "",
) -> list[Flowable]:
    table = Table([(units, *years), *rows], colWidths=[230, 100, 100], hAlign="LEFT")
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), NAVY),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, SLATE]),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#768697")),
                ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                ("TOPPADDING", (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
            ]
        )
    )
    blocks = [Paragraph(heading, STYLES["Heading1"])]
    if period:
        blocks.append(Paragraph(period, STYLES["BodyText"]))
    if description:
        blocks.append(Paragraph(description, STYLES["BodyText"]))
    return [*blocks, Spacer(1, 12), table]


def generate_report(
    path: Path, company: str, overview: str, sections: list[list[Flowable]]
) -> None:
    report = SimpleDocTemplate(
        str(path),
        pagesize=A4,
        title=f"{company} - Fictional Annual Report",
        author="Financial Report Extractor",
        invariant=True,
    )
    story = [
        Spacer(1, 95),
        Paragraph("Annual Report 2025", STYLES["Title"]),
        Paragraph(f"Company: {company}", STYLES["Heading2"]),
        Paragraph(
            "Fictional company and demonstration financial statements.",
            STYLES["BodyText"],
        ),
        Spacer(1, 30),
        Paragraph("Business overview", STYLES["Heading1"]),
        Paragraph(overview, STYLES["BodyText"]),
    ]
    for section in sections:
        story.extend([PageBreak(), *section])

    def footer(canvas, document):
        canvas.setFillColor(NAVY)
        canvas.setFont("Helvetica", 9)
        canvas.drawString(72, 39, "Fictional annual report")
        canvas.drawRightString(A4[0] - 72, 39, str(document.page))

    report.build(story, onFirstPage=footer, onLaterPages=footer)


def generate_standard(path: Path, revenue: str = "48,200") -> None:
    generate_report(
        path,
        "Nordwerk Industrial Systems",
        "Nordwerk designs modular assembly systems and provides maintenance services to "
        "industrial manufacturers. Equipment deliveries and service renewals supported "
        "sales growth during the year.",
        [
            statement(
                "Consolidated income statement",
                "EUR thousands",
                ("2025", "2024"),
                [
                    ("Revenue", revenue, "42,500"),
                    ("EBITDA", "8,100", "6,800"),
                    ("EBIT", "6,200", "4,900"),
                    ("Net income", "4,100", "3,200"),
                ],
                "Comparative figures are shown for the prior year.",
                period=CALENDAR_YEARS,
            )
        ],
    )


def main() -> None:
    output = Path(__file__).resolve().parents[1] / "examples"
    output.mkdir(exist_ok=True)
    generate_standard(output / "sample-annual-report.pdf")
    generate_report(
        output / "missing-data-report.pdf",
        "Harbor Vale Logistics",
        "Harbor Vale operates regional distribution terminals and provides contract "
        "warehousing. Fleet maintenance and terminal expansion weighed on earnings.",
        [
            statement(
                "Consolidated income statement",
                "USD millions",
                ("2024", "2025"),
                [
                    ("Turnover", "48.2", "51.4"),
                    ("EBITDA", "–", ""),
                    ("Operating income", "4.6", "2.1"),
                    ("Profit for the year", "2.5", "(1.5)"),
                ],
                "Comparative figures precede the current year. EBITDA is undisclosed.",
                period=CALENDAR_YEARS,
            )
        ],
    )
    generate_report(
        output / "ambiguous-report.pdf",
        "Alderbridge Materials",
        "Alderbridge manufactures low-temperature construction panels. The parent "
        "operates one facility and owns two regional manufacturing subsidiaries.",
        [
            statement(
                "Consolidated income statement",
                "EUR thousands",
                ("2025", "2024"),
                [
                    ("Net sales", "72,400", "68,000"),
                    ("EBITDA", "11,400", "10,000"),
                    ("Operating profit", "8,900", "8,100"),
                    ("Net profit", "6,200", "5,600"),
                ],
                period=CALENDAR_YEARS,
            ),
            statement(
                "Consolidated income statement - comparative schedules",
                "EUR thousands",
                ("2025", "2024"),
                [("Revenue", "71,900", "68,000")],
                "Schedule A reproduces the group revenue totals for both reporting years.",
                period=CALENDAR_YEARS,
            ),
            statement(
                "Standalone income statement",
                "EUR thousands",
                ("2025", "2024"),
                [
                    ("Revenue", "19,800", "18,600"),
                    ("EBITDA", "2,900", "2,700"),
                    ("EBIT", "2,200", "2,000"),
                    ("Net income", "1,700", "1,500"),
                ],
                "Parent company figures exclude the results of subsidiaries.",
                period=CALENDAR_YEARS,
            ),
        ],
    )


if __name__ == "__main__":
    main()
