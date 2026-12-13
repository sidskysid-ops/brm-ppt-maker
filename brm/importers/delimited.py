"""CSV / TSV / delimited text reader with encoding and delimiter sniffing."""

from __future__ import annotations

import csv
import io

import pandas as pd

from ..model import FileRead, Table
from ..parsing import numericise
from .sheets import clean_frame

ENCODINGS = ("utf-8-sig", "utf-8", "cp1252", "latin-1")


def _decode(payload: bytes):
    for encoding in ENCODINGS:
        try:
            return payload.decode(encoding), encoding
        except UnicodeDecodeError:
            continue
    return payload.decode("utf-8", errors="replace"), "utf-8?"


def _delimiter(text: str, name: str) -> str:
    if name.lower().endswith(".tsv"):
        return "\t"
    try:
        return csv.Sniffer().sniff(text[:8192], delimiters=",;\t|").delimiter
    except csv.Error:
        return ","


def _is_number(chunks) -> bool:
    """'1,240', '1,48,800', '92,400' - English or Indian grouping."""
    if not all(chunk.isdigit() for chunk in chunks):
        return False
    if len(chunks) == 1:
        return True
    if len(chunks[-1]) != 3:
        return False
    if all(len(chunk) == 3 for chunk in chunks[1:]):
        return 1 <= len(chunks[0]) <= 3
    return 1 <= len(chunks[0]) <= 2 and all(len(chunk) == 2 for chunk in chunks[1:-1])


def _partition(chunks, count):
    """Cut digit chunks into `count` well-formed numbers, or None."""
    if count == 1:
        return [chunks] if _is_number(chunks) else None
    for size in range(1, len(chunks) - count + 2):
        head = chunks[:size]
        if not _is_number(head):
            continue
        rest = _partition(chunks[size:], count - 1)
        if rest is not None:
            return [head] + rest
    return None


def _merge_chunks(row, width):
    """Rejoin numbers a thousand separator split: 1,48,800 -> one field."""
    split = _partition(row[1:], width - 1)
    if split is None:
        return row
    return [row[0]] + [",".join(chunks) for chunks in split]


def _regroup(text: str, delimiter: str) -> str:
    """Rewrite rows whose fields outnumber the header: '1,240' read as two."""
    reader = csv.reader(io.StringIO(text), delimiter=delimiter)
    try:
        rows = [row for row in reader if row]
    except csv.Error:
        return text
    if len(rows) < 2:
        return text
    width = len(rows[0])
    if all(len(row) == width for row in rows):
        return text
    fixed = [rows[0]]
    for row in rows[1:]:
        if len(row) > width:
            merged = _merge_chunks(row, width)
            row = merged if len(merged) == width else row
        fixed.append(row)
    buffer = io.StringIO()
    csv.writer(buffer, delimiter=delimiter, lineterminator="\n").writerows(fixed)
    return buffer.getvalue()


def read_delimited(name: str, payload: bytes) -> FileRead:
    """One delimited file = one table. Header on the first row."""
    read = FileRead(name=name, fmt="csv")
    text, encoding = _decode(payload)
    if not text.strip():
        read.ok = False
        read.warnings.append(f"{name}: the file is empty.")
        return read
    delimiter = _delimiter(text, name)
    try:
        frame = pd.read_csv(
            io.StringIO(_regroup(text, delimiter)),
            sep=delimiter,
            engine="python",
            skip_blank_lines=True,
        )
    except Exception as exc:  # noqa: BLE001 - shown to the user
        read.ok = False
        read.warnings.append(f"{name}: could not read as delimited text ({exc}).")
        return read
    cleaned = numericise(clean_frame(frame))
    if cleaned.empty:
        read.warnings.append(f"{name}: no rows after cleaning.")
        return read
    read.tables.append(Table(name=name, frame=cleaned, source=name))
    if encoding not in ("utf-8-sig", "utf-8"):
        read.warnings.append(f"{name}: read as {encoding}.")
    return read
