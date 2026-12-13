"""Upload pipeline: many files in, one merged ImportResult out.

app.py's original single-file parsing stays; this is the new entry point for
the full-format uploader (xlsx/xlsm/xls/csv/tsv/txt/pdf/pptx).
"""

from __future__ import annotations

from . import read_any
from ..model import FileRead, ImportResult, Table
from ..parsing import classify, metric_key, numericise, to_num
from .sheets import clean_frame

VALUE_COLUMNS = {"value", "val", "amount", "figure", "current"}


def _kpi_figures(frame):
    """A Metric / Value sheet -> [(metric_key, value)], skipping blank labels."""
    columns = list(frame.columns)
    value_col = next(
        (c for c in columns if str(c).strip().lower() in VALUE_COLUMNS),
        columns[-1],
    )
    numbers = to_num(frame[value_col])
    figures = []
    for row, value in zip(frame.itertuples(index=False), numbers):
        label = str(row[0]).strip().lower()
        if not label or label in ("nan", "none"):
            continue
        key = metric_key(row[0])
        if key:
            figures.append((key, value))
    return figures


def _merge_read(result: ImportResult, read: FileRead) -> None:
    """Fold one file's tables and figures into the batch result."""
    result.files.append(read.summary())
    result.warnings.extend(read.warnings)
    if not read.recognised:
        result.unrecognised.append(read.name)
        return

    if read.figures:
        result.figures.update_from(read.figures, read.name)
        result.kpis.append((read.name, "figures", read.figures))

    for table in read.tables:
        kind = classify(table.frame)
        if kind == "kpis":
            figures = _kpi_figures(table.frame)
            if figures:
                result.figures.update_from(figures, table.source)
                result.kpis.append((table.source, "kpis", figures))
            continue
        if kind is None:
            result.unrecognised.append(f"{read.name} \u00b7 {table.name}")
            continue
        result.keep(
            kind,
            Table(name=table.name, frame=numericise(clean_frame(table.frame)), source=table.source),
        )

    if read.text:
        result.texts.append((read.name, read.text))


def run_uploads(payloads) -> ImportResult:
    """payloads: [(name, bytes)] in upload order. The later upload wins."""
    result = ImportResult()
    for name, payload in payloads:
        _merge_read(result, read_any(name, payload))
    return result
