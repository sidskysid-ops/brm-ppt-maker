"""PDF reader for system-generated reports (text layer expected, no OCR).

Text comes from pypdf; ruled tables (when pdfplumber is installed) come from
pdfplumber. A PDF with no text layer is reported, never half-guessed.
"""

from __future__ import annotations

import io
import re

from ..model import FileRead, Table
from ..parsing import PDF_LABELS, norm_text


def _text_of(payload: bytes) -> str:
    try:
        from pypdf import PdfReader
    except ImportError:  # PyPDF2 is the old name of the same library
        from PyPDF2 import PdfReader
    reader = PdfReader(io.BytesIO(payload))
    return "\n".join((page.extract_text() or "") for page in reader.pages)


def _tables_of(payload: bytes):
    """Ruled tables via pdfplumber when it is present; [] when not."""
    try:
        import pdfplumber
    except ImportError:
        return []
    tables = []
    with pdfplumber.open(io.BytesIO(payload)) as pdf:
        for number, page in enumerate(pdf.pages, start=1):
            for found in page.extract_tables() or []:
                rows = [[cell or "" for cell in row] for row in found]
                if len(rows) >= 2:
                    tables.append((number, rows))
    return tables


def _figures(text: str):
    """(metric_key, value) pairs from 'ATP 215' style lines, first per metric."""
    found = []
    seen = set()
    for line in text.splitlines():
        clean = re.sub(r"\s+", " ", line).strip()
        if not clean:
            continue
        lower = norm_text(clean)
        for key, aliases in PDF_LABELS.items():
            if key in seen:
                continue
            if not any(norm_text(alias) in lower for alias in aliases):
                continue
            match = re.search(r"(-?\d[\d,]*(?:\.\d+)?)", clean)
            if not match:
                continue
            try:
                found.append((key, float(match.group(1).replace(",", ""))))
            except ValueError:
                continue
            seen.add(key)
            break
    return found


def read_pdf(name: str, payload: bytes) -> FileRead:
    read = FileRead(name=name, fmt="pdf")
    try:
        text = _text_of(payload)
    except Exception as exc:  # noqa: BLE001 - the message goes to the user
        read.ok = False
        read.warnings.append(f"{name}: could not read the PDF ({exc}).")
        return read
    if not text.strip():
        read.ok = False
        read.warnings.append(
            f"{name}: no selectable text (scanned PDF) - this app reads "
            "system-generated PDFs only, so no numbers were taken from it."
        )
        return read
    read.text = text
    read.figures = _figures(text)
    if not read.figures:
        read.warnings.append(f"{name}: read the text but found no labelled figures.")
    try:
        import pandas as pd

        for number, rows in _tables_of(payload):
            header = [str(cell).strip() for cell in rows[0]]
            frame = pd.DataFrame(rows[1:], columns=header)
            read.tables.append(
                Table(name=f"page {number}", frame=frame, source=f"{name} · page {number}")
            )
    except Exception as exc:  # noqa: BLE001 - table detection is best effort
        read.warnings.append(f"{name}: table detection skipped ({exc}).")
    return read
