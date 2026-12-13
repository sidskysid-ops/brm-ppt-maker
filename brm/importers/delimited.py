"""CSV / TSV / delimited text reader with encoding and delimiter sniffing."""

from __future__ import annotations

import csv
import io

import pandas as pd

from ..model import FileRead, Table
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
            io.StringIO(text), sep=delimiter, engine="python", skip_blank_lines=True
        )
    except Exception as exc:  # noqa: BLE001 - shown to the user
        read.ok = False
        read.warnings.append(f"{name}: could not read as delimited text ({exc}).")
        return read
    cleaned = clean_frame(frame)
    if cleaned.empty:
        read.warnings.append(f"{name}: no rows after cleaning.")
        return read
    read.tables.append(Table(name=name, frame=cleaned, source=name))
    if encoding not in ("utf-8-sig", "utf-8"):
        read.warnings.append(f"{name}: read as {encoding}.")
    return read
