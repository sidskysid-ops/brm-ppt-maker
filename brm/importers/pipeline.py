"""Upload pipeline: many files in, one merged ImportResult out.

The existing single-file parsing in app.py stays; this pipeline is the new
entry point for the full-format uploader (xlsx/xlsm/xls/csv/tsv/txt/pdf/pptx).
"""

from __future__ import annotations

from . import read_any
from ..model import FileRead, ImportResult
from ..parsing import classify
from .sheets import clean_frame


def _merge_read(result: ImportResult, read: FileRead) -> None:
    """Fold one file's tables and figures into the batch result."""
    result.files.append(read.summary())
    result.warnings.extend(read.warnings)
    if not read.recognised:
        result.unrecognised.append(read.name)
        return

    # KPI figures from PDF text, PPTX text frames or labelled table rows.
    if read.figures:
        result.figures.update_from(read.figures, read.name)
        result.kpis.append((read.name, "figures", read.figures))
    for table in read.tables:
        kind = classify(table.frame)
        if kind == "kpis":
            from ..parsing import to_num

            value_col = next(
                (c for c in table.frame.columns if str(c).strip().lower()
                 in {"value", "val", "amount", "figure", "current"}),
                table.frame.columns[-1],
            )
            figures = [
                (str(row[0]).strip().lower(), value)
                for row, value in zip(
                    table.frame.itertuples(index=False),
                    to_num(table.frame[value_col]),
                )
                if str(row[0]).strip()
            ]
            result.figures.update_from(figures, table.source)
            result.kpis.append((table.source, "kpis", figures))
            continue
        if kind is None:
            result.unrecognised.append(f"{read.name} · {table.name}")
            continue
        cleaned = Table(
            name=table.name, frame=clean_frame(table.frame), source=table.source
        )
        result.keep(kind, cleaned)
    if read.text:
        result.texts.append((read.name, read.text))


def run_uploads(payloads) -> ImportResult:
    """payloads: [(name, bytes)] in upload order. Later uploads win per field."""
    result = ImportResult()
    for name, payload in payloads:
        _merge_read(result, read_any(name, payload))
    return result
