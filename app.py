"""Miraj BRM PPT Maker — offline Streamlit app that builds the monthly BRM deck.

Everything runs locally: pandas/openpyxl read the uploads, matplotlib draws the
pie, python-pptx writes the deck. No network calls anywhere.
"""

from __future__ import annotations

import io
import re
from decimal import Decimal, ROUND_HALF_UP

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Emu, Inches, Pt

# --------------------------------------------------------------------------
# Brand
# --------------------------------------------------------------------------

BLACK = "000000"
SURFACE = "141414"
SURFACE_ALT = "0A0A0A"
GOLD = "D4AF37"
GOLD_DIM = "8A6F22"
WHITE = "FFFFFF"
MUTED = "A0A0A0"

SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN = 0.6
CONTENT_W = SLIDE_W - 2 * MARGIN

METRICS = [
    ("footfall", "Footfall", "count"),
    ("atp", "ATP", "money"),
    ("sph", "SPH", "money"),
    ("gbo", "Gross Box Office", "money"),
    ("nbo", "Net Box Office", "money"),
    ("fnb", "F&B Sale", "money"),
    ("iph", "IPH", "money"),
    ("asr", "ASR", "money"),
    ("tsr", "TSR", "pct"),
    ("apc", "APC", "money"),
    ("avt", "AVT", "money"),
]
LABELS = {k: label for k, label, _ in METRICS}
KINDS = {k: kind for k, _, kind in METRICS}

MONTHS = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]
MONTHS_ABBR = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
]
LOCATION = "Indore"


def _month_parts(month: str):
    name, _, year = str(month).rpartition(" ")
    try:
        return MONTHS.index(name) + 1, int(year)
    except (ValueError, IndexError):
        return 11, 2026


def period_label(month: str) -> str:
    """November 2026 -> Nov’26."""
    month_no, year = _month_parts(month)
    return f"{MONTHS_ABBR[month_no - 1]}’{str(year)[-2:]}"


def ly_label(month: str) -> str:
    """November 2026 -> Nov’25."""
    month_no, year = _month_parts(month)
    return f"{MONTHS_ABBR[month_no - 1]}’{str(year - 1)[-2:]}"


def ytd_label(month: str) -> str:
    """November 2026 -> April’26 to Nov’26 (financial year starts in April)."""
    month_no, year = _month_parts(month)
    start = year if month_no >= 4 else year - 1
    return f"April’{str(start)[-2:]} to {MONTHS_ABBR[month_no - 1]}’{str(year)[-2:]}"


# --------------------------------------------------------------------------
# Formatting
# --------------------------------------------------------------------------


def _to_int(value):
    """Exact int for integer types, rounded int for floats, None for junk."""
    try:
        return int(value.__index__())
    except AttributeError:
        try:
            return int(round(float(value)))
        except (TypeError, ValueError, OverflowError):
            return None
    except (TypeError, ValueError, OverflowError):
        return None


def _group_indian(number) -> str:
    """Indian digit grouping of a non-negative int: 10345800 -> 1,03,45,800."""
    digits = str(abs(number))
    if len(digits) <= 3:
        return digits
    head, tail = digits[:-3], digits[-3:]
    groups = []
    while len(head) > 2:
        groups.insert(0, head[-2:])
        head = head[:-2]
    if head:
        groups.insert(0, head)
    return ",".join(groups) + "," + tail


def fmt_inr(value) -> str:
    """Indian grouping: 10345800 -> ₹1,03,45,800."""
    number = _to_int(value)
    if number is None:
        return "—"
    sign = "-" if number < 0 else ""
    return f"{sign}₹{_group_indian(number)}"


def fmt_count(value) -> str:
    number = _to_int(value)
    if number is None:
        return "—"
    sign = "-" if number < 0 else ""
    return f"{sign}{_group_indian(number)}"


def fmt_value(key, value) -> str:
    kind = KINDS.get(key, "count")
    if value in (None, ""):
        return "—"
    if kind == "money":
        return fmt_inr(value)
    if kind == "pct":
        return f"{float(value):.1f}%"
    return fmt_count(value)


def fmt_growth(current, previous):
    """Whole-percent growth (ROUND_HALF_UP, spec) and whether it is at least flat."""
    try:
        current, previous = float(current), float(previous)
    except (TypeError, ValueError):
        return "—", None
    if previous <= 0:
        return "—", None
    change = Decimal(str(round((current - previous) / previous * 100, 8))).quantize(
        Decimal("1"), rounding=ROUND_HALF_UP
    )
    return f"{int(change):+d}%", change >= 0


def to_num(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0)
    cleaned = (
        series.astype(str)
        .str.replace(r"[₹,\s%]", "", regex=True)
        .str.replace(r"[^0-9.\-]", "", regex=True)
    )
    return pd.to_numeric(cleaned, errors="coerce").fillna(0)


# --------------------------------------------------------------------------
# Sample data (the only invented numbers in the app; demo button only)
# --------------------------------------------------------------------------


def build_sample_data(month: str) -> dict:
    metrics = {
        "footfall": 48120, "atp": 215, "sph": 92, "gbo": 10345800,
        "nbo": 5379844, "fnb": 4427040, "iph": 92, "asr": 6512,
        "tsr": 21.4, "apc": 145, "avt": 412,
    }
    lysp = {
        "footfall": 46280, "atp": 203, "sph": 86, "gbo": 9394840,
        "nbo": 4885317, "fnb": 3980080, "iph": 86, "asr": 6104,
        "tsr": 20.1, "apc": 138, "avt": 395,
    }
    ytd = {
        "footfall": 372400, "atp": 208, "sph": 88, "gbo": 78540000,
        "nbo": 40850000, "fnb": 33120000, "iph": 88, "asr": 6300,
        "tsr": 20.6, "apc": 141, "avt": 402,
    }
    ytd_lysp = {
        "footfall": 348900, "atp": 197, "sph": 82, "gbo": 71260000,
        "nbo": 36800000, "fnb": 29680000, "iph": 82, "asr": 5940,
        "tsr": 19.4, "apc": 134, "avt": 386,
    }
    cafe_rows = [
        ("Popcorn Salted", 6120, 918000, 5890, 824600, "FOOD"),
        ("Cheese Popcorn", 4180, 710600, 3710, 594000, "FOOD"),
        ("Caramel Popcorn", 3920, 627200, 3650, 548000, "FOOD"),
        ("Nachos with Cheese", 3410, 511500, 2980, 418000, "FOOD"),
        ("Combo Family Feast", 2680, 643200, 2210, 497000, "FOOD"),
        ("Coca Cola 750ml", 5210, 468900, 4980, 423000, "RTD BEVERAGES"),
        ("Peri Peri Fries", 2940, 294000, 2410, 229000, "FOOD"),
        ("Water Bottle 1L", 4630, 138900, 4510, 135300, "RTD BEVERAGES"),
        ("Chicken Nuggets", 1880, 263200, 1620, 216000, "FOOD"),
        ("Cold Coffee", 1720, 189200, 1490, 156400, "RTD BEVERAGES"),
        ("Veg Burger", 1610, 209300, 1380, 172000, "FOOD"),
        ("Paneer Wrap", 1290, 180600, 1110, 149000, "FOOD"),
        ("Chocolate Brownie", 1140, 171000, 960, 137000, "FOOD"),
        ("Chicken Momos", 1060, 137800, 890, 111000, "FOOD"),
        ("Pepsi 750ml", 980, 88200, 1040, 88400, "RTD BEVERAGES"),
    ]
    cafe = pd.DataFrame(
        cafe_rows,
        columns=["Item", "Qty", "Sale", "LYSP Qty", "LYSP Sale", "Category"],
    )
    cafe_ytd = cafe.copy()
    for column in ("Qty", "Sale", "LYSP Qty", "LYSP Sale"):
        cafe_ytd[column] = (cafe_ytd[column] * 7.4).round(0).astype("int64")

    movie_rows = [
        ("Vishwaroopam III", 9840, 2341800, 8760),
        ("Dhamaal 4", 7620, 1600200, 8110),
        ("Jawan Reloaded", 5410, 1309100, 4680),
        ("Kalki 2898 AD Return", 4980, 1145400, 5220),
        ("Stree 3", 3870, 812700, 3410),
        ("Emergency", 3240, 712800, 2980),
        ("Baby John", 2860, 601300, 3120),
        ("I Want to Talk", 2410, 433800, 1870),
        ("Pushpa 3", 2180, 479600, 2540),
        ("The Wild Robot", 1520, 288800, 1640),
        ("Gladiator III", 1340, 281400, 1210),
        ("Kanguva", 1180, 212400, 1390),
    ]
    movies = pd.DataFrame(
        movie_rows, columns=["Movie", "Admits", "GBO", "LYSP Admits"]
    )
    movies_ytd = movies.copy()
    for column in ("Admits", "GBO", "LYSP Admits"):
        movies_ytd[column] = (movies_ytd[column] * 7.4).round(0).astype("int64")

    vas_rows = [
        ("BMS", 14820, 3186300, 13210),
        ("District", 9640, 2072600, 8710),
        ("PopeXpress", 4310, 926650, 3980),
        ("Zomato", 2870, 617050, 2410),
    ]
    vas = pd.DataFrame(vas_rows, columns=["Platform", "Admits", "Collection", "LY Admits"])

    language_rows = [
        ("Hindi", 26140), ("English", 9870), ("Telugu", 5120),
        ("Tamil", 3410), ("Punjabi", 2180), ("Others", 1400),
    ]
    languages = pd.DataFrame(language_rows, columns=["Language", "Admits"])
    languages["Share"] = (languages["Admits"] / languages["Admits"].sum() * 100).round(1)

    return {
        "metrics": metrics,
        "lysp": lysp,
        "ytd": ytd,
        "ytd_lysp": ytd_lysp,
        "cafe": cafe,
        "cafe_ytd": cafe_ytd,
        "movies": movies,
        "movies_ytd": movies_ytd,
        "vas": vas,
        "languages": languages,
        "warnings": [],
        "month": month,
    }


# --------------------------------------------------------------------------
# Upload parsing
# --------------------------------------------------------------------------


def _norm(text) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(text).lower()).strip()


def find_col(columns, any_of, also=None, exclude=()):
    """First column whose normalised name contains one of `any_of`."""
    excluded = {c for c in exclude if c}
    for column in columns:
        if column in excluded:
            continue
        name = _norm(column)
        if not any(key in name for key in any_of):
            continue
        if also is not None and not any(key in name for key in also):
            continue
        return column
    return None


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


LY_KEYS = ["ly", "lysp", "last year", "previous", "py"]


def _to_cafe(df: pd.DataFrame, sheet: str, warnings: list) -> pd.DataFrame:
    columns = list(df.columns)
    ly_qty = find_col(columns, LY_KEYS, also=["qty", "quant", "units", "sold"])
    ly_sale = find_col(columns, LY_KEYS, also=["sale", "amount", "revenue", "value"])
    item = find_col(
        columns, ["item", "product", "menu", "sku", "particular", "description", "name"],
        exclude=[ly_qty, ly_sale],
    )
    qty = find_col(columns, ["qty", "quant", "units", "sold"], exclude=[ly_qty, ly_sale])
    sale = find_col(
        columns, ["sale", "amount", "revenue", "value"], exclude=[ly_qty, ly_sale, qty]
    )
    if item is None:
        item = columns[0]
        warnings.append(f"Cafe sheet '{sheet}': no item-name column found, used '{item}'.")
    for label, column in (("Qty", qty), ("Sale", sale)):
        if column is None:
            warnings.append(f"Cafe sheet '{sheet}': no {label} column found — filled with 0.")
    category = find_col(columns, ["category", "group", "dept", "department", "section"])
    out = pd.DataFrame(
        {
            "Item": df[item].astype(str).str.strip(),
            "Qty": to_num(df[qty]) if qty else 0,
            "Sale": to_num(df[sale]) if sale else 0,
            "LYSP Qty": to_num(df[ly_qty]) if ly_qty else 0,
            "LYSP Sale": to_num(df[ly_sale]) if ly_sale else 0,
        }
    )
    if category is not None:
        out["Category"] = df[category].astype(str).str.strip()
    out = out[~out["Item"].astype(str).str.strip().str.lower().isin(["", "nan", "none", "total", "grand total", "total:"])]
    if out.empty:
        return out
    if ly_sale is None:
        warnings.append(f"Cafe sheet '{sheet}': LYSP Sale not found — variance shows —.")
    return out.sort_values("Qty", ascending=False).reset_index(drop=True)


def _to_movies(df: pd.DataFrame, sheet: str, warnings: list) -> pd.DataFrame:
    columns = list(df.columns)
    ly_admits = find_col(columns, LY_KEYS, also=["admit", "footfall", "ticket", "qty", "audience"])
    movie = find_col(
        columns, ["movie", "film", "title", "picture", "name"], exclude=[ly_admits]
    )
    admits = find_col(
        columns, ["admit", "footfall", "ticket", "audience", "qty"], exclude=[ly_admits]
    )
    gbo = find_col(
        columns, ["gbo", "gross", "collection", "sale", "amount", "revenue"],
        exclude=[ly_admits, admits],
    )
    if movie is None:
        movie = columns[0]
        warnings.append(f"Movies sheet '{sheet}': no title column found, used '{movie}'.")
    for label, column in (("Admits", admits), ("GBO", gbo)):
        if column is None:
            warnings.append(f"Movies sheet '{sheet}': no {label} column found — filled with 0.")
    out = pd.DataFrame(
        {
            "Movie": df[movie].astype(str).str.strip(),
            "Admits": to_num(df[admits]) if admits else 0,
            "GBO": to_num(df[gbo]) if gbo else 0,
            "LYSP Admits": to_num(df[ly_admits]) if ly_admits else 0,
        }
    )
    out = out[~out["Movie"].astype(str).str.strip().str.lower().isin(["", "nan", "none", "total", "grand total", "total:"])]
    if out.empty:
        return out
    return out.sort_values("GBO", ascending=False).head(10).reset_index(drop=True)


def _to_vas(df: pd.DataFrame, sheet: str, warnings: list) -> pd.DataFrame:
    columns = list(df.columns)
    ly_admits = find_col(columns, LY_KEYS, also=["admit", "footfall", "ticket", "qty"])
    platform = find_col(
        columns, ["platform", "aggregator", "vas", "partner", "channel", "particular"],
        exclude=[ly_admits],
    )
    if platform is None:
        text_columns = [c for c in columns if not pd.api.types.is_numeric_dtype(df[c])]
        platform = text_columns[0] if text_columns else None
        warnings.append(
            f"VAS sheet '{sheet}': no platform column found, used '{platform}' as the name."
        )
    admits = find_col(
        columns, ["admit", "footfall", "ticket", "qty"], exclude=[ly_admits, platform]
    )
    collection = find_col(
        columns, ["collection", "gbo", "gross", "sale", "amount", "revenue"],
        exclude=[ly_admits, platform, admits],
    )
    if platform is None:
        return pd.DataFrame(columns=["Platform", "Admits", "Collection", "LY Admits"])
    for label, column in (("Admits", admits), ("Collection", collection)):
        if column is None:
            warnings.append(f"VAS sheet '{sheet}': no {label} column found — filled with 0.")
    out = pd.DataFrame(
        {
            "Platform": df[platform].astype(str).str.strip(),
            "Admits": to_num(df[admits]) if admits else 0,
            "Collection": to_num(df[collection]) if collection else 0,
            "LY Admits": to_num(df[ly_admits]) if ly_admits else 0,
        }
    )
    out = out[~out["Platform"].astype(str).str.strip().str.lower().isin(["", "nan", "none", "total", "grand total", "total:"])]
    if out.empty:
        return out
    return out.reset_index(drop=True)


def _to_languages(df: pd.DataFrame, sheet: str, warnings: list) -> pd.DataFrame:
    columns = list(df.columns)
    language = find_col(columns, ["language", "lang"])
    admits = find_col(
        columns, ["admit", "footfall", "ticket", "count", "qty", "gbo"],
        exclude=[language],
    )
    if admits is None:
        numeric = [c for c in columns if pd.api.types.is_numeric_dtype(df[c])]
        admits = numeric[0] if numeric else None
        if admits:
            warnings.append(
                f"Language sheet '{sheet}': no admits column found, used '{admits}'."
            )
    if language is None or admits is None:
        warnings.append(f"Language sheet '{sheet}': could not find language + admits columns.")
        return pd.DataFrame(columns=["Language", "Admits", "Share"])
    out = pd.DataFrame(
        {"Language": df[language].astype(str).str.strip(), "Admits": to_num(df[admits])}
    )
    out = out[~out["Language"].astype(str).str.strip().str.lower().isin(["", "nan", "none", "total", "grand total", "total:"])]
    if out.empty:
        return out
    out = out.groupby("Language", as_index=False)["Admits"].sum()
    out = out.sort_values("Admits", ascending=False).reset_index(drop=True)
    total = out["Admits"].sum()
    out["Share"] = (out["Admits"] / total * 100).round(1) if total else 0.0
    return out


BUILDERS = {
    "cafe": _to_cafe,
    "movies": _to_movies,
    "vas": _to_vas,
    "languages": _to_languages,
}


def _read_sheets(payload: bytes) -> dict:
    return pd.read_excel(io.BytesIO(payload), sheet_name=None)


def parse_spreadsheet(payload: bytes, name: str, result: dict, warnings: list):
    try:
        sheets = _read_sheets(payload)
    except Exception as exc:  # noqa: BLE001 - the message is shown to the user
        warnings.append(f"{name}: could not open as a spreadsheet ({exc}).")
        return
    # Some reports carry a title row above the header; retry with header=1..2.
    attempts = [sheets]
    for header_row in (1, 2):
        try:
            attempts.append(pd.read_excel(io.BytesIO(payload), sheet_name=None, header=header_row))
        except Exception:  # noqa: BLE001
            continue

    found_any = False
    for sheet_name, raw in sheets.items():
        df = raw.dropna(how="all").dropna(axis=1, how="all")
        kind = classify(df) if len(df) else None
        if kind is None:
            for alternative in attempts[1:]:
                candidate = alternative.get(sheet_name)
                if candidate is None:
                    continue
                candidate = candidate.dropna(how="all").dropna(axis=1, how="all")
                kind = classify(candidate) if len(candidate) else None
                if kind:
                    df = candidate
                    break
        if kind is None:
            warnings.append(f"{name} · sheet '{sheet_name}': not recognised, ignored.")
            continue
        found_any = True
        if kind == "kpis":
            result.setdefault("kpis", []).append((f"{name} · {sheet_name}", df))
            continue
        frame = BUILDERS[kind](df, sheet_name, warnings)
        if frame.empty:
            warnings.append(f"{name} · sheet '{sheet_name}': no rows after cleaning.")
            continue
        previous = result.get(kind)
        if isinstance(previous, pd.DataFrame) and not previous.empty:
            # Keep the sheet with more information; a bare Total row loses to real rows.
            if len(frame) <= len(previous):
                warnings.append(
                    f"{name} · sheet '{sheet_name}': also looks like {kind} data — "
                    f"keeping '{result.get('sources', {}).get(kind)}' instead."
                )
                continue
            warnings.append(
                f"{name} · sheet '{sheet_name}': has more {kind} rows than "
                f"'{result.get('sources', {}).get(kind)}' — using this one instead."
            )
        result[kind] = frame
        result.setdefault("sources", {})[kind] = f"{name} · {sheet_name}"
    if not found_any and sheets:
        warnings.append(
            f"{name}: no sheet had item, movie, VAS or language columns. "
            "Rename the header row so it names Qty / Sale / Admits / GBO."
        )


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


def parse_pdf(payload: bytes, name: str, result: dict, warnings: list) -> list:
    try:
        from pypdf import PdfReader
    except ImportError:
        try:
            from PyPDF2 import PdfReader  # old name of the same library
        except ImportError:
            warnings.append("pypdf is not installed; PDF reading is unavailable.")
            return []

    try:
        reader = PdfReader(io.BytesIO(payload))
        text = "\n".join((page.extract_text() or "") for page in reader.pages)
    except Exception as exc:  # noqa: BLE001
        warnings.append(f"{name}: could not read the PDF ({exc}).")
        return []

    if not text.strip():
        warnings.append(
            f"{name}: no selectable text (scanned PDF) — copy the numbers into the sidebar."
        )
        return []

    lines = [re.sub(r"\s+", " ", line).strip() for line in text.splitlines() if line.strip()]
    found = []
    for line in lines:
        lower = line.lower()
        for key, aliases in PDF_LABELS.items():
            if not any(alias in lower for alias in aliases):
                continue
            match = re.search(r"([\d][\d,]*\.?\d*)", line)
            if match:
                raw = match.group(1).replace(",", "")
                try:
                    found.append((LABELS[key], float(raw), line[:90]))
                except ValueError:
                    pass
            break
    if not found:
        warnings.append(f"{name}: read the text but found no labelled figures.")
    return found


@st.cache_data(show_spinner=False)
def parse_uploads(payloads: tuple) -> dict:
    result: dict = {"warnings": []}
    warnings = result["warnings"]
    for name, payload in payloads:
        lower = name.lower()
        if lower.endswith(".pdf"):
            result.setdefault("pdf_figures", []).extend(
                parse_pdf(payload, name, result, warnings)
            )
        elif lower.endswith((".xlsx", ".xlsm", ".csv")):
            if lower.endswith(".csv"):
                try:
                    frame = pd.read_csv(io.BytesIO(payload))
                except Exception as exc:  # noqa: BLE001
                    warnings.append(f"{name}: could not read the CSV ({exc}).")
                    continue
                kind = classify(frame)
                if kind is None:
                    warnings.append(f"{name}: no item/movie/VAS/language columns found.")
                elif kind == "kpis":
                    result.setdefault("kpis", []).append((name, frame))
                else:
                    result[kind] = BUILDERS[kind](frame, name, warnings)
                    result.setdefault("sources", {})[kind] = name
            else:
                parse_spreadsheet(payload, name, result, warnings)
        else:
            warnings.append(f"{name}: unsupported file type, ignored.")
    return result


# --------------------------------------------------------------------------
# Full-format upload layer (brm.importers)
# --------------------------------------------------------------------------

UPLOAD_TYPES = ["xlsx", "xlsm", "xls", "csv", "tsv", "txt", "pdf", "pptx"]


def _kpi_frame(figures: list) -> pd.DataFrame:
    """[(metric_key, value)] -> a Metric / Value table for the review panel."""
    return pd.DataFrame(
        [{"Metric": LABELS.get(key, key), "Value": value} for key, value in figures]
    )


@st.cache_data(show_spinner=False)
def parse_reports(payloads: tuple) -> dict:
    """Every supported format through brm.importers, in one result.

    Returns the dict shape the deck builder already uses (cafe/movies/vas/
    languages/sources/warnings) and adds what the upload cards need: files,
    unrecognised and field_sources. Nothing is invented: a field that no file
    carried simply stays out of the result.
    """
    from brm.importers.pipeline import run_uploads

    batch = run_uploads(list(payloads))
    result: dict = {
        "warnings": list(batch.warnings),
        "sources": dict(batch.provenance),
        "files": list(batch.files),
        "unrecognised": list(batch.unrecognised),
        "field_sources": batch.field_sources(),
        "figures": dict(batch.figures.values),
    }
    for source, _kind, figures in batch.kpis:
        result.setdefault("kpis", []).append((source, _kpi_frame(figures)))
    for key, value in batch.figures.values.items():
        result.setdefault("pdf_figures", []).append(
            (LABELS.get(key, key), value, batch.figures.sources.get(key, ""))
        )
    for kind, table in batch.series.items():
        if kind not in BUILDERS:
            result[kind] = table.frame
            continue
        frame = BUILDERS[kind](table.frame, table.name, result["warnings"])
        if frame.empty:
            result["warnings"].append(f"{table.source}: no rows after cleaning.")
            continue
        result[kind] = frame
        result.setdefault("sources", {})[kind] = table.source
    return result


# --------------------------------------------------------------------------
# Metric maths
# --------------------------------------------------------------------------


def derive_metrics(values: dict) -> dict:
    out = dict(values)
    footfall = float(out.get("footfall") or 0)
    if not out.get("atp") and footfall:
        out["atp"] = out["gbo"] / footfall
    if not out.get("sph") and footfall:
        out["sph"] = out["fnb"] / footfall
    if not out.get("iph") and footfall:
        out["iph"] = out["fnb"] / footfall
    if not out.get("apc") and footfall:
        out["apc"] = out["fnb"] / footfall
    return out


def break_even_footfall(fixed_cost, atp, sph, net_realisation, fnb_margin):
    per_head = float(atp or 0) * net_realisation + float(sph or 0) * fnb_margin
    if per_head <= 0:
        return None
    return float(fixed_cost) / per_head


# --------------------------------------------------------------------------
# Pie chart
# --------------------------------------------------------------------------

PIE_COLORS = ["#D4AF37", "#F0D98C", "#A8842B", "#FFFFFF", "#8C8C8C", "#565656", "#E8C45A", "#333333"]


def make_pie(labels, values):
    fig = plt.figure(figsize=(8.6, 5.4), dpi=200, facecolor=f"#{BLACK}")
    ax = fig.add_subplot(111)
    ax.set_facecolor(f"#{BLACK}")
    colors = [PIE_COLORS[i % len(PIE_COLORS)] for i in range(len(labels))]

    def show_pct(pct):
        return f"{pct:.1f}%" if pct >= 4 else ""

    if sum(float(value or 0) for value in values) <= 0:
        ax.text(
            0.5, 0.5, "No admits recorded",
            color=f"#{WHITE}", fontsize=17, fontweight="bold",
            ha="center", va="center", transform=ax.transAxes,
        )
        ax.axis("off")
        buffer = io.BytesIO()
        fig.savefig(buffer, format="png", facecolor=f"#{BLACK}", bbox_inches="tight", pad_inches=0.15)
        buffer.seek(0)
        return fig, buffer.getvalue()

    wedges, _texts, autotexts = ax.pie(
        values,
        colors=colors,
        startangle=90,
        counterclock=False,
        autopct=show_pct,
        pctdistance=0.79,
        textprops={"color": f"#{BLACK}", "fontsize": 11, "fontweight": "bold"},
        wedgeprops={"width": 0.42, "edgecolor": f"#{BLACK}", "linewidth": 2.5},
    )
    for autotext in autotexts:
        autotext.set_color(f"#{BLACK}")
        autotext.set_fontsize(11)
        autotext.set_fontweight("bold")
    ax.axis("equal")
    ax.legend(
        wedges,
        [str(label) for label in labels],
        loc="center left",
        bbox_to_anchor=(1.02, 0.5),
        frameon=False,
        labelcolor=f"#{WHITE}",
        fontsize=13,
    )

    buffer = io.BytesIO()
    fig.savefig(buffer, format="png", facecolor=f"#{BLACK}", bbox_inches="tight", pad_inches=0.15)
    buffer.seek(0)
    return fig, buffer.getvalue()


# --------------------------------------------------------------------------
# PPTX helpers
# --------------------------------------------------------------------------


def _rgb(hex_string: str) -> RGBColor:
    return RGBColor.from_string(hex_string)


def new_deck() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    return prs


def add_slide(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background.fill
    background.solid()
    background.fore_color.rgb = _rgb(BLACK)
    return slide


def add_text(
    slide,
    text,
    left,
    top,
    width,
    height,
    size=14,
    color=WHITE,
    bold=False,
    align=PP_ALIGN.LEFT,
    font="Arial",
    line_spacing=1.0,
):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.word_wrap = True
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    paragraph.line_spacing = line_spacing
    for index, line in enumerate(str(text).split("\n")):
        if index:
            paragraph = frame.add_paragraph()
            paragraph.alignment = align
            paragraph.line_spacing = line_spacing
        run = paragraph.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = font
        run.font.color.rgb = _rgb(color)
    return box


def add_rule(slide, left, top, width=CONTENT_W, color=GOLD, weight=1.0):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Emu(int(weight * 12700))
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(color)
    shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def add_footer(slide, month, number, total):
    add_rule(slide, MARGIN, SLIDE_H - 0.62, CONTENT_W, GOLD_DIM, 0.75)
    add_text(
        slide,
        f"MIRAJ CINEMAS  ·  INDORE  ·  BRM {month.upper()}",
        MARGIN,
        SLIDE_H - 0.52,
        9,
        0.22,
        size=10,
        color=MUTED,
    )
    add_text(
        slide,
        f"{number} / {total}",
        SLIDE_W - MARGIN - 1.2,
        SLIDE_H - 0.52,
        1.2,
        0.22,
        size=10,
        color=MUTED,
        align=PP_ALIGN.RIGHT,
    )


def add_slide_title(slide, kicker, title, accent=GOLD):
    add_text(slide, kicker.upper(), MARGIN, 0.42, CONTENT_W, 0.24, 10, accent, bold=True)
    add_text(slide, title, MARGIN, 0.68, CONTENT_W, 0.55, 26, WHITE, bold=True)
    add_rule(slide, MARGIN, 1.36, 1.8, accent, 2.0)


def _cell_border(cell, color=GOLD_DIM, weight=0.75):
    tc_pr = cell._tc.get_or_add_tcPr()
    for index, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
        existing = tc_pr.find(f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{tag.split(':')[1]}")
        if existing is not None:
            tc_pr.remove(existing)
        xml = (
            f'<{tag} {nsdecls("a")} w="{int(weight * 12700)}" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:prstDash val="solid"/></{tag}>'
        )
        tc_pr.insert(index, parse_xml(xml))


def _set_cell(cell, text, size=12, color=WHITE, bold=False, align=PP_ALIGN.LEFT):
    cell.text = ""
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.12)
    cell.margin_right = Inches(0.12)
    cell.margin_top = Inches(0.02)
    cell.margin_bottom = Inches(0.02)
    frame = cell.text_frame
    frame.word_wrap = True
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = str(text)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = "Arial"
    run.font.color.rgb = _rgb(color)


def add_table(
    slide,
    columns,
    rows,
    left,
    top,
    widths,
    aligns=None,
    row_height=0.34,
    header_height=0.42,
    size=12,
    header_size=11,
    row_colors=None,
):
    """rows: list of lists of (text, color_hex, bold) tuples or plain strings."""
    total_width = sum(widths)
    height = header_height + row_height * len(rows)
    shape = slide.shapes.add_table(
        len(rows) + 1, len(columns), Inches(left), Inches(top), Inches(total_width), Inches(height)
    )
    table = shape.table
    table.horz_banding = False
    table.first_row = False
    table.first_col = False

    for index, width in enumerate(widths):
        table.columns[index].width = Inches(width)
    table.rows[0].height = Inches(header_height)
    for index in range(1, len(rows) + 1):
        table.rows[index].height = Inches(row_height)

    aligns = aligns or [PP_ALIGN.LEFT] * len(columns)

    for col, label in enumerate(columns):
        cell = table.cell(0, col)
        cell.fill.solid()
        cell.fill.fore_color.rgb = _rgb(GOLD)
        _set_cell(cell, label, size=header_size, color=BLACK, bold=True, align=aligns[col])
        _cell_border(cell, GOLD, 1.0)

    for row_index, row in enumerate(rows, start=1):
        base = SURFACE if row_index % 2 else SURFACE_ALT
        if row_colors and row_colors[row_index - 1]:
            base = row_colors[row_index - 1]
        for col, value in enumerate(row):
            cell = table.cell(row_index, col)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(base)
            if isinstance(value, tuple):
                text = value[0]
                color = value[1] if len(value) > 1 else WHITE
                bold = value[2] if len(value) > 2 else False
            else:
                text, color, bold = value, WHITE, False
            _set_cell(
                cell,
                text,
                size=size,
                color=color or WHITE,
                bold=bool(bold),
                align=aligns[col],
            )
            _cell_border(cell, GOLD_DIM, 0.5)

    return shape


def _stat_block(slide, left, top, width, label, value, accent=WHITE):
    add_rule(slide, left, top, width * 0.42, GOLD, 2.0)
    add_text(slide, label.upper(), left, top + 0.16, width, 0.24, 10, GOLD, bold=True)
    add_text(slide, value, left, top + 0.42, width, 0.5, 26, accent, bold=True)


# --------------------------------------------------------------------------
# Slides
# --------------------------------------------------------------------------


def cover_slide(prs, month, metrics, be_footfall):
    slide = add_slide(prs)
    add_text(slide, "BUSINESS REVIEW MEETING", MARGIN, 0.72, 8, 0.26, 11, GOLD, bold=True)
    add_text(slide, "MIRAJ CINEMAS", MARGIN, 1.05, 11.5, 1.1, 60, GOLD, bold=True)
    add_text(slide, "Indore", MARGIN, 2.18, 6, 0.5, 24, WHITE)
    add_rule(slide, MARGIN, 2.82, 3.2, GOLD, 2.0)
    add_text(
        slide,
        f"BRM  ·  {period_label(month)}  ·  {LOCATION}",
        MARGIN, 3.0, 9, 0.4, 18, MUTED,
    )

    blocks = [
        ("Footfall", fmt_count(metrics.get("footfall", 0))),
        ("ATP", fmt_inr(metrics.get("atp", 0))),
        ("SPH", fmt_inr(metrics.get("sph", 0))),
        ("Gross Box Office", fmt_inr(metrics.get("gbo", 0))),
    ]
    width = CONTENT_W / 4
    for index, (label, value) in enumerate(blocks):
        _stat_block(slide, MARGIN + index * width, 4.15, width - 0.35, label, value)

    if be_footfall:
        actual = float(metrics.get("footfall") or 0)
        achieved = actual / be_footfall * 100 if be_footfall else 0
        add_text(
            slide,
            f"Break Even: {fmt_count(be_footfall)} footfall  ·  {achieved:.0f}% of actual footfall",
            MARGIN,
            5.75,
            CONTENT_W,
            0.35,
            14,
            GOLD,
            bold=True,
        )
    else:
        add_text(
            slide,
            "Break Even: not computed — set fixed cost and ATP/SPH in the sidebar",
            MARGIN,
            5.75,
            CONTENT_W,
            0.35,
            14,
            MUTED,
        )
    add_footer(slide, month, 1, 12)


def kpi_slide(prs, month, metrics, lysp):
    slide = add_slide(prs)
    add_slide_title(slide, f"04 · KPIs · {period_label(month)}",
                    f"{period_label(month)} vs {ly_label(month)}")

    keys = ["iph", "asr", "tsr", "apc", "avt"]
    width = CONTENT_W / len(keys)
    for index, key in enumerate(keys):
        growth_text, positive = fmt_growth(metrics.get(key, 0), lysp.get(key, 0))
        left = MARGIN + index * width
        _stat_block(slide, left, 1.65, width - 0.3, LABELS[key],
                    fmt_value(key, metrics.get(key, 0)), GOLD if positive else WHITE)
        add_text(slide, f"vs {ly_label(month)}  {fmt_value(key, lysp.get(key, 0))}  ·  {growth_text}",
                 left, 2.65, width - 0.3, 0.3, 11,
                 GOLD if positive else MUTED)

    add_rule(slide, MARGIN, 3.35, CONTENT_W, GOLD_DIM, 1.0)
    headline = [
        ("Footfall", fmt_count(metrics.get("footfall", 0))),
        ("ATP", fmt_inr(metrics.get("atp", 0))),
        ("SPH", fmt_inr(metrics.get("sph", 0))),
        ("Gross Box Office", fmt_inr(metrics.get("gbo", 0))),
        ("F&B Sale", fmt_inr(metrics.get("fnb", 0))),
    ]
    width = CONTENT_W / len(headline)
    for index, (label, value) in enumerate(headline):
        _stat_block(slide, MARGIN + index * width, 3.7, width - 0.3, label, value)

    foot_growth, _ = fmt_growth(metrics.get("footfall", 0), lysp.get("footfall", 0))
    atp_growth, _ = fmt_growth(metrics.get("atp", 0), lysp.get("atp", 0))
    add_text(
        slide,
        f"Footfall {foot_growth} and ATP {atp_growth} against {ly_label(month)}. "
        "Gold marks growth, grey marks a decline.",
        MARGIN,
        5.2,
        CONTENT_W,
        0.5,
        12,
        MUTED,
    )
    add_footer(slide, month, 4, 12)


def cafe_slide(prs, month, cafe, title="Top 10 Cafe Items", number=5, kicker=None):
    slide = add_slide(prs)
    add_slide_title(slide, kicker or f"{number:02d} · F&B", title)
    ranked = cafe.sort_values("Qty", ascending=False, kind="stable")
    total_sale = float(cafe["Sale"].sum()) if "Sale" in cafe else 0
    has_ly = "LYSP Sale" in cafe.columns and cafe["LYSP Sale"].sum() > 0
    rows = []
    for index, item in enumerate(ranked.head(10).to_dict("records"), start=1):
        ly_sale = float(item.get("LYSP Sale") or 0)
        growth_text, positive = ("—", None)
        if has_ly and ly_sale > 0:
            growth_text, positive = fmt_growth(item["Sale"], ly_sale)
        mix = float(item["Sale"]) / total_sale * 100 if total_sale else 0
        rows.append(
            [
                f"{index:02d}",
                item["Item"],
                fmt_count(item["Qty"]),
                fmt_inr(item["Sale"]),
                f"{mix:.1f}%",
                (growth_text, GOLD if positive else MUTED, True),
            ]
        )
    add_table(
        slide,
        ["#", "Item", "Qty", "Net Sales", "Mix %", "Var %"],
        rows,
        MARGIN,
        1.72,
        [0.75, 4.1, 1.6, 1.95, 1.35, CONTENT_W - 9.75],
        aligns=[
            PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.RIGHT,
            PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT,
        ],
        row_height=0.42,
        size=12,
    )
    add_footer(slide, month, number, 12)


def movies_slide(prs, month, movies, title="Top 10 Movies", number=10, kicker=None):
    slide = add_slide(prs)
    add_slide_title(slide, kicker or f"{number:02d} · Content", title)
    ranked = movies.sort_values("GBO", ascending=False, kind="stable")
    total = float(ranked["GBO"].sum()) if "GBO" in ranked else 0
    rows = []
    for index, row in enumerate(ranked.head(10).itertuples(index=False), start=1):
        share = row.GBO / total * 100 if total else 0
        rows.append(
            [
                f"{index:02d}",
                row.Movie,
                fmt_count(row.Admits),
                fmt_inr(row.GBO),
                f"{share:.1f}%",
            ]
        )
    add_table(
        slide,
        ["#", "Movie", "Admits", "Gross Box Office", "Share"],
        rows,
        MARGIN,
        1.72,
        [0.75, 5.4, 2.05, 2.4, CONTENT_W - 10.6],
        aligns=[
            PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.RIGHT,
            PP_ALIGN.RIGHT, PP_ALIGN.RIGHT,
        ],
        row_height=0.42,
        size=12,
    )
    add_footer(slide, month, number, 12)


def vas_slide(prs, month, vas):
    slide = add_slide(prs)
    ranked = vas.sort_values("Collection", ascending=False, kind="stable")
    # Room between the table and the footer rule: top, header, rule gap, stat block.
    capacity = max(int((SLIDE_H - 0.62 - 0.15 - 1.72 - 0.42 - 0.1 - 0.92) / 0.48), 1)
    shown = ranked.head(capacity)
    kicker = "09 · Distribution"
    if len(shown) < len(ranked):
        kicker = f"{kicker} · top {len(shown)} of {len(ranked)}"
    add_slide_title(slide, kicker, "VAS Report")
    rows = []
    for row in shown.to_dict("records"):
        rows.append(
            [
                row["Platform"],
                fmt_count(row["Admits"]),
                fmt_inr(row["Collection"]),
                fmt_count(row.get("LY Admits", 0)),
            ]
        )
    total_admits = float(vas["Admits"].sum())
    total_collection = float(vas["Collection"].sum())
    total_ly = float(vas["LY Admits"].sum()) if "LY Admits" in vas else 0
    table_rows = len(rows)
    add_table(
        slide,
        ["Platform", "Admits", "Collection", "LY Admits"],
        rows,
        MARGIN,
        1.72,
        [4.0, 2.6, 2.9, CONTENT_W - 9.5],
        aligns=[PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        row_height=0.48,
        size=13,
    )
    add_rule(slide, MARGIN, 1.72 + 0.42 + 0.48 * table_rows + 0.1, CONTENT_W, GOLD_DIM, 1.0)
    y = 1.72 + 0.42 + 0.48 * table_rows + 0.25
    _stat_block(slide, MARGIN, y, 3.4, "Total VAS Admits", fmt_count(total_admits))
    _stat_block(slide, MARGIN + 4.2, y, 3.6, "Total VAS Collection", fmt_inr(total_collection))
    if total_ly:
        _stat_block(slide, MARGIN + 8.4, y, 3.4, "LYSP Admits", fmt_count(total_ly))
    add_footer(slide, month, 9, 12)


def language_slide(prs, month, languages, pie_png):
    slide = add_slide(prs)
    add_slide_title(slide, "12 · Audience", "Language Wise Contribution")
    picture = slide.shapes.add_picture(
        io.BytesIO(pie_png), Inches(MARGIN), Inches(1.52), width=Inches(7.4)
    )
    rows = []
    for row in languages.head(7).itertuples(index=False):
        rows.append([row.Language, fmt_count(row.Admits), f"{row.Share:.1f}%"])
    top = languages.iloc[0]
    add_text(
        slide,
        f"{top['Language']} leads with {top['Share']:.1f}% of admits "
        f"({fmt_count(top['Admits'])} admits).",
        MARGIN,
        1.52 + picture.height / 914400 + 0.18,
        7.4,
        0.3,
        12,
        GOLD,
        bold=True,
    )
    add_table(
        slide,
        ["Language", "Admits", "Share"],
        rows,
        8.35,
        1.85,
        [1.9, 1.35, 1.13],
        aligns=[PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        row_height=0.4,
        size=11,
        header_size=10,
    )
    add_footer(slide, month, 12, 12)


def _movement_summary(actual, ly):
    bits = []
    for key in ("footfall", "gbo", "fnb", "atp"):
        text, _positive = fmt_growth(actual.get(key, 0), ly.get(key, 0))
        if text != "—":
            bits.append(f"{LABELS[key]} {text}")
    if not bits:
        return ""
    return "Growth vs LYSP — " + " · ".join(bits)


def _has_figures(values):
    return any(float(value or 0) for value in values.values())


def financial_slide(prs, month, number, kicker, title, actual, ly, ly_name):
    slide = add_slide(prs)
    add_slide_title(slide, kicker, title)

    if not (_has_figures(actual) and _has_figures(ly)):
        add_text(
            slide,
            "NA — cumulative figures not entered.\n"
            "Fill the YTD section in the sidebar or upload the cumulative report.",
            MARGIN,
            2.1,
            CONTENT_W - 2,
            1.2,
            15,
            MUTED,
            line_spacing=1.35,
        )
        add_footer(slide, month, number, 12)
        return

    rows = []
    for key, label, _kind in METRICS:
        growth_text, positive = fmt_growth(actual.get(key, 0), ly.get(key, 0))
        rows.append(
            [
                label,
                (fmt_value(key, actual.get(key, 0)), WHITE, True),
                (fmt_value(key, ly.get(key, 0)), MUTED, False),
                (growth_text, GOLD if positive else MUTED, True),
            ]
        )
    add_table(
        slide,
        ["Metric", "Actual", ly_name, "Growth"],
        rows,
        MARGIN,
        1.6,
        [4.2, 2.6, 2.6, CONTENT_W - 9.4],
        aligns=[PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
        row_height=0.36,
        size=12,
        header_size=11,
    )
    summary = _movement_summary(actual, ly)
    if summary:
        add_text(slide, summary, MARGIN, 6.0, CONTENT_W, 0.4, 12, GOLD, bold=True)
    add_footer(slide, month, number, 12)


def build_deck(month, metrics, lysp, data, be_footfall, ytd=None, ytd_lysp=None) -> bytes:
    prs = new_deck()
    cafe = data.get("cafe")
    cafe_ytd = data.get("cafe_ytd")
    movies = data.get("movies")
    movies_ytd = data.get("movies_ytd")
    vas = data.get("vas")
    languages = data.get("languages")
    ytd = ytd if ytd else data.get("ytd", {})
    ytd_lysp = ytd_lysp if ytd_lysp else data.get("ytd_lysp", {})

    cover_slide(prs, month, metrics, be_footfall)

    financial_slide(
        prs, month, 2, "02 · Period",
        f"{period_label(month)} VS {ly_label(month)}",
        metrics, lysp, ly_label(month),
    )
    financial_slide(
        prs, month, 3, "03 · YTD",
        f"{ytd_label(month)} VS LYSP",
        ytd or {}, ytd_lysp or {}, "YTD LYSP",
    )
    kpi_slide(prs, month, metrics, lysp)

    if cafe is not None and not cafe.empty:
        cafe_slide(prs, month, cafe, f"Top 10 Cafe Items · {period_label(month)}", 5)
    else:
        _placeholder_slide(prs, month, "05 · F&B", f"Top 10 Cafe Items · {period_label(month)}", 5)
    if cafe_ytd is not None and not cafe_ytd.empty:
        cafe_slide(prs, month, cafe_ytd, "Top 10 Cafe Items · YTD", 6, "06 · F&B · YTD")
    else:
        _placeholder_slide(prs, month, "06 · F&B · YTD", "Top 10 Cafe Items · YTD", 6,
                           "NA — upload the cumulative cafe report to fill this table.")

    if cafe is not None and not cafe.empty and "Category" in cafe.columns:
        rtd = cafe[cafe["Category"].str.upper().str.contains("RTD|BEVERAGE", na=False)]
    else:
        rtd = None
    if rtd is not None and not rtd.empty:
        cafe_slide(prs, month, rtd, f"Top 10 MRP Items · {period_label(month)}", 7, "07 · MRP")
    else:
        _placeholder_slide(prs, month, "07 · MRP", f"Top 10 MRP Items · {period_label(month)}", 7,
                           "No RTD beverage rows found — add a Category column to the cafe sheet.")
    if cafe_ytd is not None and not cafe_ytd.empty and "Category" in cafe_ytd.columns:
        rtd_ytd = cafe_ytd[cafe_ytd["Category"].str.upper().str.contains("RTD|BEVERAGE", na=False)]
    else:
        rtd_ytd = None
    if rtd_ytd is not None and not rtd_ytd.empty:
        cafe_slide(prs, month, rtd_ytd, "Top 10 MRP Items · YTD", 8, "08 · MRP · YTD")
    else:
        _placeholder_slide(prs, month, "08 · MRP · YTD", "Top 10 MRP Items · YTD", 8,
                           "NA — upload the cumulative cafe report with a Category column.")

    if vas is not None and not vas.empty:
        vas_slide(prs, month, vas)
    else:
        _placeholder_slide(prs, month, "09 · Distribution", "VAS Report", 9)

    if movies is not None and not movies.empty:
        movies_slide(prs, month, movies, f"Top 10 Movies · {period_label(month)}", 10)
    else:
        _placeholder_slide(prs, month, "10 · Content", f"Top 10 Movies · {period_label(month)}", 10)
    if movies_ytd is not None and not movies_ytd.empty:
        movies_slide(prs, month, movies_ytd, "Top 10 Movies · YTD", 11, "11 · Content · YTD")
    else:
        _placeholder_slide(prs, month, "11 · Content · YTD", "Top 10 Movies · YTD", 11,
                           "NA — upload the cumulative movie report to fill this table.")

    if languages is not None and not languages.empty:
        fig, png = make_pie(languages["Language"].tolist(), languages["Admits"].tolist())
        plt.close(fig)
        language_slide(prs, month, languages, png)
    else:
        _placeholder_slide(prs, month, "12 · Audience", "Language Wise Contribution", 12)

    buffer = io.BytesIO()
    prs.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def _placeholder_slide(prs, month, kicker, title, number, message=None):
    slide = add_slide(prs)
    add_slide_title(slide, kicker, title)
    add_text(
        slide,
        message
        or "No data uploaded for this slide.\n"
        "Add a sheet with the matching columns (Item / Qty / Sale, Movie / Admits / GBO, "
        "Platform / Admits / Collection, Language / Admits) or press Use sample data.",
        MARGIN,
        2.1,
        CONTENT_W - 3,
        1.4,
        15,
        MUTED,
        line_spacing=1.35,
    )
    add_footer(slide, month, number, 12)


# --------------------------------------------------------------------------
# Streamlit UI
# --------------------------------------------------------------------------

CSS = f"""
<style>
  .block-container {{ padding-top: 2.2rem; padding-bottom: 3rem; max-width: 1180px; }}
  h1, h2, h3 {{ letter-spacing: 0.01em; }}
  h1 {{ font-weight: 800 !important; }}
  .miraj-kicker {{
      color: #{GOLD}; font-size: 0.72rem; letter-spacing: 0.22em;
      font-weight: 700; text-transform: uppercase; margin-bottom: 0.15rem;
  }}
  .miraj-title {{
      color: #{WHITE}; font-size: 2.1rem; font-weight: 800; line-height: 1.1;
      margin: 0 0 0.35rem 0;
  }}
  .miraj-sub {{ color: #{MUTED}; font-size: 0.95rem; margin-bottom: 1.1rem; }}
  .miraj-rule {{
      height: 2px; width: 120px; background: #{GOLD}; border: 0;
      margin: 0.35rem 0 1.2rem 0;
  }}
  .miraj-card {{
      background: #{SURFACE}; border: 1px solid rgba(212,175,55,0.45);
      border-radius: 10px; padding: 0.85rem 1rem 0.9rem 1rem; height: 100%;
  }}
  .miraj-card .label {{
      color: #{GOLD}; font-size: 0.68rem; letter-spacing: 0.16em;
      text-transform: uppercase; font-weight: 700;
  }}
  .miraj-card .value {{
      color: #{WHITE}; font-size: 1.55rem; font-weight: 800;
      font-variant-numeric: tabular-nums; margin-top: 0.25rem; line-height: 1.15;
  }}
  .miraj-card .note {{ color: #{MUTED}; font-size: 0.75rem; margin-top: 0.15rem; }}
  .miraj-section {{
      color: #{GOLD}; font-size: 0.74rem; letter-spacing: 0.2em;
      text-transform: uppercase; font-weight: 700; margin: 1.6rem 0 0.6rem 0;
  }}
  div[data-testid="stSidebar"] {{ border-right: 1px solid rgba(212,175,55,0.25); }}
  div[data-testid="stSidebar"] .miraj-section {{ margin-top: 1.1rem; }}
  .stDataFrame {{ font-variant-numeric: tabular-nums; }}
  div[data-testid="stMetricValue"] {{ font-variant-numeric: tabular-nums; }}
  div[data-testid="stDownloadButton"] button,
  div[data-testid="stBaseButton-primary"] {{
      background: #{GOLD} !important; border: 1px solid #{GOLD} !important;
      border-radius: 8px !important; box-shadow: none !important;
  }}
  div[data-testid="stDownloadButton"] button p,
  div[data-testid="stBaseButton-primary"] p {{
      color: #{BLACK} !important; font-weight: 700 !important;
  }}
  div[data-testid="stDownloadButton"] button:hover,
  div[data-testid="stBaseButton-primary"]:hover {{
      background: #E8C45A !important; border-color: #E8C45A !important;
  }}
  div[data-testid="stAlert"] {{
      background: #{SURFACE} !important;
      border: 1px solid rgba(212,175,55,0.45) !important;
  }}
  div[data-testid="stAlert"] p {{ color: #{WHITE} !important; }}
  @media (prefers-reduced-motion: reduce) {{
      * {{ transition: none !important; animation: none !important; }}
  }}
</style>
"""


def _month_options():
    start_year, start_month = 2026, 11  # November 2026
    options = []
    for offset in range(24):
        index = (start_month - 1 + offset)
        options.append(f"{MONTHS[index % 12]} {start_year + index // 12}")
    return options


def _load_sample_callback():
    month = st.session_state.get("month", "November 2026")
    sample = build_sample_data(month)
    for key, value in sample["metrics"].items():
        st.session_state[f"m_{key}"] = float(value)
    for key, value in sample["lysp"].items():
        st.session_state[f"ly_{key}"] = float(value)
    for key, value in sample["ytd"].items():
        st.session_state[f"ytd_{key}"] = float(value)
    for key, value in sample["ytd_lysp"].items():
        st.session_state[f"yly_{key}"] = float(value)
    st.session_state["sample_on"] = True
    st.session_state["upload_round"] = st.session_state.get("upload_round", 0) + 1


def _reset_callback():
    for key, _label, _kind in METRICS:
        st.session_state[f"m_{key}"] = 0.0
        st.session_state[f"ly_{key}"] = 0.0
        st.session_state[f"ytd_{key}"] = 0.0
        st.session_state[f"yly_{key}"] = 0.0
    st.session_state["sample_on"] = False
    st.session_state["upload_round"] = st.session_state.get("upload_round", 0) + 1


def _apply_figures_callback():
    """Sidebar figures <- the metrics the uploads carried."""
    known = {metric for metric, _label, _kind in METRICS}
    for key, value in st.session_state.get("pending_figures", {}).items():
        if key in known:
            st.session_state[f"m_{key}"] = max(0.0, float(value))


def sidebar():
    with st.sidebar:
        st.markdown('<div class="miraj-kicker">Miraj Cinemas · Indore</div>', unsafe_allow_html=True)
        st.markdown('<div class="miraj-title" style="font-size:1.45rem;">BRM Deck Builder</div>', unsafe_allow_html=True)
        st.markdown('<hr class="miraj-rule">', unsafe_allow_html=True)

        st.selectbox("Month", _month_options(), key="month")

        st.markdown('<div class="miraj-section">Figures</div>', unsafe_allow_html=True)
        for key, label, kind in METRICS:
            step = 0.1 if kind == "pct" else 1.0
            st.number_input(
                label,
                min_value=0.0,
                step=step,
                format="%.1f" if kind == "pct" else "%.0f",
                key=f"m_{key}",
            )

        with st.expander("LYSP — last year same period"):
            st.caption("Leave at 0 to show — instead of a growth figure.")
            for key, label, kind in METRICS:
                step = 0.1 if kind == "pct" else 1.0
                st.number_input(
                    f"LYSP {label}",
                    min_value=0.0,
                    step=step,
                    format="%.1f" if kind == "pct" else "%.0f",
                    key=f"ly_{key}",
                )

        with st.expander("YTD — April to month"):
            st.caption("Cumulative figures for the financial year. Leave at 0 to show NA on the YTD slides.")
            for key, label, kind in METRICS:
                step = 0.1 if kind == "pct" else 1.0
                st.number_input(
                    f"YTD {label}",
                    min_value=0.0,
                    step=step,
                    format="%.1f" if kind == "pct" else "%.0f",
                    key=f"ytd_{key}",
                )
            for key, label, kind in METRICS:
                step = 0.1 if kind == "pct" else 1.0
                st.number_input(
                    f"YTD LYSP {label}",
                    min_value=0.0,
                    step=step,
                    format="%.1f" if kind == "pct" else "%.0f",
                    key=f"yly_{key}",
                )

        with st.expander("Break Even"):
            st.number_input(
                "Fixed cost per month (₹)", min_value=0.0, step=10000.0,
                key="fixed_cost", format="%.0f",
            )
            st.number_input(
                "Distributor net realisation", min_value=0.0, max_value=1.0,
                step=0.01, key="net_realisation", format="%.2f",
            )
            st.number_input(
                "F&B margin", min_value=0.0, max_value=1.0,
                step=0.01, key="fnb_margin", format="%.2f",
            )
            st.caption("Break Even footfall = fixed cost ÷ (ATP × realisation + SPH × margin).")

        st.markdown('<div class="miraj-section">Reports</div>', unsafe_allow_html=True)
        st.file_uploader(
            "Excel / CSV / PDF / PowerPoint",
            type=UPLOAD_TYPES,
            accept_multiple_files=True,
            key=f"upload_{st.session_state.get('upload_round', 0)}",
        )
        st.caption(
            "System-generated files in any of these read straight in: "
            "xlsx, xlsm, xls, csv, tsv, txt, pdf, pptx. Scanned PDFs are not read."
        )

        st.button("Use sample data", on_click=_load_sample_callback, width="stretch")
        st.button("Reset figures", on_click=_reset_callback, width="stretch")
        st.caption("Offline app — nothing is uploaded anywhere.")


def collect_metrics():
    return derive_metrics({key: float(st.session_state.get(f"m_{key}", 0) or 0) for key, _, _ in METRICS})


def collect_lysp():
    return {key: float(st.session_state.get(f"ly_{key}", 0) or 0) for key, _, _ in METRICS}


def collect_ytd():
    return {key: float(st.session_state.get(f"ytd_{key}", 0) or 0) for key, _, _ in METRICS}


def collect_ytd_lysp():
    return {key: float(st.session_state.get(f"yly_{key}", 0) or 0) for key, _, _ in METRICS}


def card(label, value, note=""):
    html = (
        f'<div class="miraj-card"><div class="label">{label}</div>'
        f'<div class="value">{value}</div>'
    )
    if note:
        html += f'<div class="note">{note}</div>'
    return html + "</div>"


def main():
    st.set_page_config(
        page_title="Miraj BRM PPT Maker",
        page_icon="🎬",
        layout="wide",
        initial_sidebar_state="auto",
    )
    st.markdown(CSS, unsafe_allow_html=True)

    defaults = {
        "month": "November 2026",
        "fixed_cost": 7500000.0,
        "net_realisation": 0.52,
        "fnb_margin": 0.65,
        "upload_round": 0,
        "sample_on": False,
    }
    for key, value in defaults.items():
        st.session_state.setdefault(key, value)
    for key, _label, _kind in METRICS:
        st.session_state.setdefault(f"m_{key}", 0.0)
        st.session_state.setdefault(f"ly_{key}", 0.0)

    sidebar()

    month = st.session_state["month"]
    metrics = collect_metrics()
    lysp = collect_lysp()
    ytd = collect_ytd()
    ytd_lysp = collect_ytd_lysp()
    uploaded = list(st.session_state.get(f"upload_{st.session_state.get('upload_round', 0)}") or [])
    if uploaded:
        payloads = tuple((f.name, f.getvalue()) for f in uploaded)
        parsed = parse_reports(payloads)
    else:
        parsed = {"warnings": []}

    data = build_sample_data(month) if st.session_state.get("sample_on") else {}
    for kind in ("cafe", "movies", "vas", "languages"):
        if parsed.get(kind) is not None and not parsed[kind].empty:
            data[kind] = parsed[kind]
    warnings = list(parsed.get("warnings", []))

    st.markdown('<div class="miraj-kicker">Miraj Cinemas · Indore</div>', unsafe_allow_html=True)
    st.markdown('<div class="miraj-title">BRM Deck Builder</div>', unsafe_allow_html=True)
    st.markdown(f'<div class="miraj-sub">{month} · Business Review Meeting</div>', unsafe_allow_html=True)

    be = break_even_footfall(
        st.session_state.get("fixed_cost", 0),
        metrics.get("atp", 0),
        metrics.get("sph", 0),
        st.session_state.get("net_realisation", 0.52),
        st.session_state.get("fnb_margin", 0.65),
    )
    actual_footfall = float(metrics.get("footfall") or 0)
    be_note = (
        f"{actual_footfall / be * 100:.0f}% of actual footfall" if be else "set fixed cost / ATP / SPH"
    )

    cols = st.columns(4, gap="small")
    cards = [
        ("Footfall", fmt_count(metrics.get("footfall", 0)), "this month"),
        ("Gross Box Office", fmt_inr(metrics.get("gbo", 0)), f"ATP {fmt_inr(metrics.get('atp', 0))}"),
        ("F&B Sale", fmt_inr(metrics.get("fnb", 0)), f"SPH {fmt_inr(metrics.get('sph', 0))}"),
        ("Break Even", fmt_count(be) if be else "—", be_note),
    ]
    for column, (label, value, note) in zip(cols, cards):
        column.markdown(card(label, value, note), unsafe_allow_html=True)

    if not uploaded and data.get("cafe") is None and data.get("movies") is None:
        st.info(
            "No report loaded yet. Press **Use sample data** in the sidebar to see a full deck, "
            "or upload an Excel/CSV with Item, Qty, Sale columns.",
            icon="🎬",
        )

    if warnings:
        with st.expander(f"Data checks ({len(warnings)})", expanded=bool(uploaded)):
            for warning in warnings:
                st.warning(warning)

    if parsed.get("files"):
        with st.expander(f"What was read from each upload ({len(parsed['files'])})", expanded=bool(uploaded)):
            rows = []
            for file_row in parsed["files"]:
                if file_row["tables"]:
                    detail = ", ".join(f"{sheet} ({count} rows)" for sheet, count in file_row["tables"])
                elif file_row["figures"]:
                    detail = f"{file_row['figures']} labelled figures"
                else:
                    detail = "nothing read"
                rows.append(
                    {
                        "File": file_row["name"],
                        "Format": file_row["fmt"],
                        "Read": detail,
                        "Used": "yes" if file_row["recognised"] else "no",
                    }
                )
            st.dataframe(pd.DataFrame(rows), hide_index=True)
            if parsed.get("unrecognised"):
                st.caption("Not recognised, so left out: " + ", ".join(parsed["unrecognised"]))

    figure_values = {
        key: value
        for key, value in (parsed.get("figures") or {}).items()
        if key in {metric for metric, _label, _kind in METRICS}
    }
    st.session_state["pending_figures"] = figure_values

    if parsed.get("field_sources"):
        with st.expander(f"Where each figure came from ({len(parsed['field_sources'])})", expanded=False):
            st.dataframe(pd.DataFrame(parsed["field_sources"]), hide_index=True)
            st.caption("A later upload wins per field; type anything missing under Figures.")

    if parsed.get("pdf_figures"):
        with st.expander("Figures found in the file text", expanded=True):
            st.dataframe(
                pd.DataFrame(parsed["pdf_figures"], columns=["Metric", "Value", "Source"]),
                hide_index=True,
            )
            if figure_values:
                st.button(
                    f"Apply {len(figure_values)} figures to the deck",
                    on_click=_apply_figures_callback,
                    type="primary",
                    width="stretch",
                    help="Replaces the sidebar Figures for the metrics the upload carried.",
                )
            else:
                st.caption("None of these match a sidebar metric, so nothing is applied.")
    if parsed.get("kpis"):
        with st.expander("KPI rows read from the upload", expanded=True):
            for source, frame in parsed["kpis"]:
                st.caption(source)
                st.dataframe(frame, hide_index=True)
            st.caption("Rows labelled with a sidebar metric (Footfall, ATP, GBO…) are applied by the button above.")

    st.markdown('<div class="miraj-section">Slide preview</div>', unsafe_allow_html=True)
    tabs = st.tabs(["KPIs", "Cafe items", "Movies", "VAS", "Language"])

    with tabs[0]:
        kpi_rows = []
        for key in ["iph", "asr", "tsr", "apc", "avt", "footfall", "gbo", "fnb"]:
            growth_text, _positive = fmt_growth(metrics.get(key, 0), lysp.get(key, 0))
            kpi_rows.append(
                {
                    "Metric": LABELS[key],
                    "This Month": fmt_value(key, metrics.get(key, 0)),
                    "LYSP": fmt_value(key, lysp.get(key, 0)),
                    "Growth": growth_text,
                }
            )
        st.dataframe(pd.DataFrame(kpi_rows), hide_index=True)

    with tabs[1]:
        cafe = data.get("cafe")
        if cafe is not None and not cafe.empty:
            view = cafe.copy()
            view.insert(0, "#", [f"{i:02d}" for i in range(1, len(view) + 1)])
            view["Sale"] = view["Sale"].map(fmt_inr)
            view["LYSP Sale"] = view["LYSP Sale"].map(fmt_inr)
            view["Qty"] = view["Qty"].map(fmt_count)
            view["LYSP Qty"] = view["LYSP Qty"].map(fmt_count)
            st.dataframe(view, hide_index=True)
        else:
            st.caption("No cafe data. Upload a sheet with Item / Qty / Sale columns.")

    with tabs[2]:
        movies = data.get("movies")
        if movies is not None and not movies.empty:
            view = movies.copy()
            view.insert(0, "#", [f"{i:02d}" for i in range(1, len(view) + 1)])
            total = float(movies["GBO"].sum())
            view["Share"] = (movies["GBO"] / total * 100).round(1).astype(str) + "%"
            view["Admits"] = view["Admits"].map(fmt_count)
            view["LYSP Admits"] = view["LYSP Admits"].map(fmt_count)
            view["GBO"] = view["GBO"].map(fmt_inr)
            st.dataframe(view, hide_index=True)
        else:
            st.caption("No movie data. Upload a sheet with Movie / Admits / GBO columns.")

    with tabs[3]:
        vas = data.get("vas")
        if vas is not None and not vas.empty:
            view = vas.copy()
            view["Admits"] = view["Admits"].map(fmt_count)
            view["Collection"] = view["Collection"].map(fmt_inr)
            view["LY Admits"] = view["LY Admits"].map(fmt_count)
            st.dataframe(view, hide_index=True)
        else:
            st.caption("No VAS data. Upload a sheet with Platform / Admits / Collection columns.")

    with tabs[4]:
        languages = data.get("languages")
        if languages is not None and not languages.empty:
            left, right = st.columns([1.25, 1])
            with left:
                fig, _png = make_pie(
                    languages["Language"].tolist(), languages["Admits"].tolist()
                )
                st.pyplot(
                    fig,
                    alt="Donut chart of admits by language: "
                    + ", ".join(
                        f"{row.Language} {row.Share:.1f}%"
                        for row in languages.itertuples(index=False)
                    ),
                )
                plt.close(fig)
            with right:
                view = languages.copy()
                view["Admits"] = view["Admits"].map(fmt_count)
                view["Share"] = view["Share"].map(lambda v: f"{float(v):.1f}%")
                st.dataframe(view, hide_index=True)
        else:
            st.caption("No language data. Upload a sheet with Language / Admits columns.")

    deck_bytes = build_deck(month, metrics, lysp, data, be, ytd, ytd_lysp)

    st.markdown('<div class="miraj-section">Download</div>', unsafe_allow_html=True)
    month_no, year = _month_parts(month)
    filename = f"BRM_{MONTHS[month_no - 1]}_{year}_{LOCATION}.pptx"
    st.download_button(
        f"Download {filename}",
        data=deck_bytes,
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        type="primary",
    )
    st.caption(
        f"12 slides · {period_label(month)} vs {ly_label(month)} and {ytd_label(month)} (YTD) · "
        "13.33 × 7.5 in widescreen · black and gold · opens in PowerPoint, Keynote and Google Slides."
    )


if __name__ == "__main__":
    main()
