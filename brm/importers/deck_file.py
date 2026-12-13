"""PowerPoint (.pptx) reader: takes the data back out of an uploaded deck.

Every table shape becomes a table; every text frame is scanned for
'Label value' pairs, which is how BRM decks state their KPIs.
"""

from __future__ import annotations

import io
import re

import pandas as pd

from ..model import FileRead, Table
from ..parsing import PDF_LABELS, norm_text, numericise
from .sheets import clean_frame


def _tables_of(prs, name: str) -> list:
    tables = []
    for index, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            if not getattr(shape, "has_table", False):
                continue
            rows = [[cell.text.strip() for cell in row.cells] for row in shape.table.rows]
            if len(rows) < 2 or not any(any(cell for cell in row) for row in rows):
                continue
            header = [cell or f"Column {i + 1}" for i, cell in enumerate(rows[0])]
            frame = pd.DataFrame(rows[1:], columns=header)
            cleaned = numericise(clean_frame(frame))
            if cleaned.empty:
                continue
            tables.append(
                Table(name=f"slide {index}", frame=cleaned, source=f"{name} · slide {index}")
            )
    return tables


def _text_of(prs) -> str:
    lines = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                for paragraph in shape.text_frame.paragraphs:
                    text = "".join(run.text for run in paragraph.runs).strip()
                    if text:
                        lines.append(text)
    return "\n".join(lines)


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


def read_pptx(name: str, payload: bytes) -> FileRead:
    read = FileRead(name=name, fmt="pptx")
    try:
        from pptx import Presentation

        prs = Presentation(io.BytesIO(payload))
    except Exception as exc:  # noqa: BLE001 - the message goes to the user
        read.ok = False
        read.warnings.append(f"{name}: could not open as a .pptx ({exc}).")
        return read
    read.tables = _tables_of(prs, name)
    read.text = _text_of(prs)
    read.figures = _figures(read.text or "")
    if not read.tables and not read.figures and not (read.text or "").strip():
        read.ok = False
        read.warnings.append(f"{name}: the deck has no tables and no text.")
    return read
