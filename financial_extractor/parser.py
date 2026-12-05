"""Read text and ruled tables from a local PDF."""

from dataclasses import dataclass
from pathlib import Path

import pdfplumber
from pdfminer.pdfexceptions import PDFException
from pdfminer.psparser import PSException
from pdfplumber.utils.exceptions import PdfminerException


class ReportError(ValueError):
    """The input cannot be processed by the supported pipeline."""


@dataclass(frozen=True)
class PDFTable:
    page: int
    preceding_text: str
    rows: tuple[tuple[str | None, ...], ...]


@dataclass(frozen=True)
class PDFDocument:
    page_texts: tuple[str, ...]
    tables: tuple[PDFTable, ...]


def read_pdf(path: Path) -> PDFDocument:
    page_texts = []
    tables = []
    try:
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                page_texts.append(page.extract_text() or "")
                previous_bottom = page.bbox[1]
                for table in sorted(page.find_tables(), key=lambda item: item.bbox[1]):
                    top, bottom = table.bbox[1], table.bbox[3]
                    heading = ""
                    if top > previous_bottom:
                        bounds = (page.bbox[0], previous_bottom, page.bbox[2], top)
                        heading = page.crop(bounds).extract_text() or ""
                    rows = tuple(
                        tuple(
                            " ".join(cell.split()) if cell is not None else None
                            for cell in row
                        )
                        for row in table.extract()
                    )
                    tables.append(PDFTable(page.page_number, heading, rows))
                    previous_bottom = max(previous_bottom, bottom)
    except (OSError, PDFException, PSException, PdfminerException, ValueError) as error:
        raise ReportError(f"Unable to read PDF {path}: {error}") from error

    if not any(page.strip() for page in page_texts):
        raise ReportError("The PDF has no usable text layer. OCR is unsupported.")
    return PDFDocument(tuple(page_texts), tuple(tables))
