"""Spreadsheet readers: .xlsx/.xlsm (zip) and .xls (legacy OLE)."""

from __future__ import annotations

import io

import pandas as pd

from ..model import FileRead, Table


def clean_frame(df: pd.DataFrame) -> pd.DataFrame:
    """Drop fully empty rows/columns and 'Total' summary rows."""
    if df is None or df.empty:
        return pd.DataFrame()
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")
    if df.empty:
        return pd.DataFrame()
    first = df.columns[0]
    labels = df[first].astype(str).str.strip().str.lower()
    df = df[~labels.isin({"total", "grand total", "sub total", "subtotal", "total:"})]
    return df.reset_index(drop=True)


def _read_sheets(name: str, payload: bytes, engine: str) -> FileRead:
    """Every sheet as a cleaned table: row 1 is the header, row 2 on is data."""
    read = FileRead(name=name, fmt=engine)
    try:
        sheets = pd.read_excel(io.BytesIO(payload), sheet_name=None, engine=engine, header=None)
    except Exception as exc:  # noqa: BLE001 - the message goes to the user
        read.ok = False
        read.warnings.append(f"{name}: could not read ({exc}).")
        return read
    for sheet, raw in sheets.items():
        if raw is None or raw.empty:
            continue
        body = raw.dropna(axis=0, how="all").dropna(axis=1, how="all")
        if body.empty or len(body) < 2:
            continue
        header = [str(c) for c in body.iloc[0].tolist()]
        frame = pd.DataFrame(body.values[1:], columns=header)
        cleaned = clean_frame(frame)
        if cleaned.empty:
            continue
        read.tables.append(Table(name=str(sheet), frame=cleaned, source=f"{name} · {sheet}"))
    if not read.tables:
        read.warnings.append(f"{name}: no readable table found.")
    return read


def read_zip(name: str, payload: bytes) -> FileRead:
    """A real .xlsx/.xlsm (and anything zip-based misnamed as one)."""
    return _read_sheets(name, payload, "openpyxl")


def read_ole(name: str, payload: bytes) -> FileRead:
    """Legacy .xls: pandas reads it through xlrd when that reader is present."""
    try:
        return _read_sheets(name, payload, "xlrd")
    except ImportError:
        read = FileRead(name=name, fmt="xls", ok=False)
        read.warnings.append(
            f"{name}: legacy .xls needs the xlrd reader available in this "
            "environment, or re-save the file as .xlsx."
        )
        return read
