"""Shared column sniffing helpers used by the app and the importers."""

from __future__ import annotations

import re

import pandas as pd

PDF_LABELS = {
    "footfall": ["footfall", "total footfall", "admissions"],
    "atp": ["atp", "average ticket price"],
    "sph": ["sph", "spend per head"],
    "gbo": ["gbo", "gross box office", "gross collection"],
    "nbo": ["nbo", "net box office", "net collection"],
    "fnb": ["f&b", "fnb", "food and beverage"],
    "iph": ["iph", "income per head"],
    "asr": ["asr"],
    "tsr": ["tsr"],
    "apc": ["apc"],
    "avt": ["avt"],
}


def norm_text(text) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(text).lower()).strip()


def metric_key(label) -> str | None:
    """'Gross Box Office' -> 'gbo': the one spelling every reader agrees on."""
    name = norm_text(label)
    if not name:
        return None
    if name in PDF_LABELS:
        return name
    best = None
    for key, aliases in PDF_LABELS.items():
        for alias in aliases:
            word = norm_text(alias)
            if word and re.search(rf"(?<![a-z0-9]){re.escape(word)}(?![a-z0-9])", name):
                if best is None or len(word) > len(best[1]):
                    best = (key, word)
    return best[0] if best else None


def find_col(columns, any_of, also=None, exclude=()):
    """First column whose normalised name contains one of `any_of`."""
    excluded = {c for c in exclude if c}
    for column in columns:
        if column in excluded:
            continue
        name = norm_text(column)
        if not any(key in name for key in any_of):
            continue
        if also is not None and not any(key in name for key in also):
            continue
        return column
    return None


def to_num(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0)
    cleaned = (
        series.astype(str)
        .str.replace(r"[₹,\s%]", "", regex=True)
        .str.replace(r"[^0-9.\-]", "", regex=True)
    )
    return pd.to_numeric(cleaned, errors="coerce").fillna(0)


def numericise(frame: pd.DataFrame) -> pd.DataFrame:
    """'1,240' / '₹1,48,800' strings become numbers, in place.

    A column is converted only when nearly every cell reads as a number, so
    label columns like Item survive untouched.
    """
    for col in frame.columns:
        series = frame[col]
        if pd.api.types.is_numeric_dtype(series) or series.empty:
            continue
        values = series.astype(str).str.replace("₹", "", regex=False).str.strip()
        plausible = values.str.fullmatch(r"[+-]?\d[\d,]*(?:\.\d+)?").fillna(False)
        if not plausible.any() or plausible.mean() < 0.8:
            continue
        numbers = pd.to_numeric(values.str.replace(",", "", regex=False), errors="coerce")
        if not numbers.notna().all():
            continue
        whole = numbers.dropna() % 1 == 0
        frame[col] = numbers.astype("int64") if whole.all() else numbers
    return frame


def classify(df: pd.DataFrame):
    columns = list(df.columns)
    # A Particulars/Value sheet (one row per metric) is KPI data even though
    # its header contains "Item" inside "Particulars".
    if find_col(columns, ["metric", "kpi", "parameter", "particular"]):
        return "kpis"
    if find_col(columns, ["language", "lang"]):
        return "languages"
    if find_col(columns, ["platform", "aggregator", "vas", "bms", "zomato", "popexpress", "popex"]):
        return "vas"
    if find_col(columns, ["movie", "film", "title", "picture"]):
        return "movies"
    if find_col(columns, ["item", "product", "menu", "sku", "particular", "description"]):
        return "cafe"
    return None
