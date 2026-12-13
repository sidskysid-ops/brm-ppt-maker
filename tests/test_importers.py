"""The upload layer: one BRM dataset, many formats, one merged result.

Every fixture is built in memory; nothing binary lands in the repo.
Run: python -m pytest tests/test_importers.py -q
"""

import io

import pandas as pd
import pytest
from matplotlib.backends.backend_pdf import PdfPages
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.util import Inches, Pt

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from brm.importers import read_any, sniff
from brm.importers.pipeline import run_uploads

# One BRM dataset, stated four ways. The numbers are identical on purpose:
# whichever format carries them, the normalised result must be the same.
METRICS_TEXT = ["Footfall 184500", "ATP 215", "SPH 118", "GBO 39667500"]
CAFE_ROWS = [
    ("Item", "Qty", "Sale"),
    ("Popcorn", "1,240", "1,48,800"),
    ("Coke", "2,310", "92,400"),
    ("Total", "3,550", "2,41,200"),
]


def xlsx_bytes(sheets: dict) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=name, index=False)
    return buffer.getvalue()


def csv_bytes(rows) -> bytes:
    return "\n".join(",".join(map(str, row)) for row in rows).encode("utf-8")


def tsv_bytes(rows) -> bytes:
    return b"\n".join(b"\t".join(str(cell).encode() for cell in row) for row in rows)


def pdf_bytes(lines, blank=False) -> bytes:
    buffer = io.BytesIO()
    with PdfPages(buffer) as pdf:
        figure = plt.figure(figsize=(8, 4))
        if not blank:
            for index, line in enumerate(lines):
                figure.text(0.1, 0.8 - index * 0.12, line)
        pdf.savefig(figure)
        plt.close(figure)
    return buffer.getvalue()


def pptx_bytes() -> bytes:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rows, cols = len(CAFE_ROWS), 3
    shape = slide.shapes.add_table(rows, cols, Inches(1), Inches(1), Inches(8), Inches(3))
    table = shape.table
    for r, row in enumerate(CAFE_ROWS):
        for c, cell in enumerate(row):
            table.cell(r, c).text = str(cell)
    box = slide.shapes.add_textbox(Inches(1), Inches(5), Inches(8), Inches(1))
    box.text_frame.text = "Footfall 184500"
    buffer = io.BytesIO()
    prs.save(buffer)
    return buffer.getvalue()


def cafe_sheets():
    return {
        "Cafe": pd.DataFrame(
            [
                {"Item": "Popcorn", "Qty": 1240, "Sale": 148800},
                {"Item": "Coke", "Qty": 2310, "Sale": 92400},
                {"Item": "Total", "Qty": 3550, "Sale": 241200},
            ]
        )
    }


def flattened(frame: pd.DataFrame) -> list:
    """Compare on values, not on how each format spelled the number."""
    rows = []
    for row in frame.itertuples(index=False):
        cells = []
        for cell in row:
            text = str(cell).replace(",", "").replace("\u20b9", "").strip()
            try:
                cells.append(round(float(text), 4))
            except ValueError:
                cells.append(text)
        rows.append(tuple(cells))
    return sorted(rows, key=str)


def cafe_from(name: str, payload: bytes) -> list:
    """One file through the real pipeline: classify, clean, then compare."""
    batch = run_uploads([(name, payload)])
    assert not batch.unrecognised, batch.unrecognised
    table = batch.series.get("cafe")
    assert table is not None, f"{name}: no cafe table was recognised"
    return flattened(table.frame)


# --------------------------------------------------------------------------
# Sniffing: content beats extension
# --------------------------------------------------------------------------


def test_xlsx_misnamed_as_xls_is_still_read():
    payload = xlsx_bytes(cafe_sheets())
    assert sniff("report.xls", payload) == "xlsx"


def test_text_misnamed_as_xlsx_is_reported_not_parsed():
    read = read_any("report.xlsx", b"Item,Qty\nPopcorn,1240")
    assert not read.ok
    assert "does not look like" in read.warnings[0]


def test_unknown_binary_is_reported():
    read = read_any("report.docx", b"\x00\x01\x02binary")
    assert not read.ok
    assert read.warnings


# --------------------------------------------------------------------------
# Same data, many formats, one model
# --------------------------------------------------------------------------


def test_same_cafe_data_from_xlsx_csv_tsv_and_pptx():
    xlsx = read_any("cafe.xlsx", xlsx_bytes(cafe_sheets()))
    csv_read = read_any("cafe.csv", csv_bytes(CAFE_ROWS))
    tsv_read = read_any("cafe.tsv", tsv_bytes(CAFE_ROWS))
    deck = read_any("deck.pptx", pptx_bytes())
    frames = []
    for read in (xlsx, csv_read, tsv_read, deck):
        assert read.ok, read.warnings
        assert read.tables, f"no tables from {read.name}"
        frames.append(read.tables[0].frame)
    base = frames[0]
    for other in frames[1:]:
        pd.testing.assert_frame_equal(
            base.astype(str).reset_index(drop=True),
            other.astype(str).reset_index(drop=True),
        )


def test_total_rows_are_dropped_on_the_new_paths():
    for read in (
        read_any("cafe.xlsx", xlsx_bytes(cafe_sheets())),
        read_any("cafe.csv", csv_bytes(CAFE_ROWS)),
        read_any("cafe.tsv", tsv_bytes(CAFE_ROWS)),
    ):
        frame = read.tables[0].frame
        assert "Total" not in frame.iloc[:, 0].astype(str).str.strip().values


def test_comma_and_rupee_numbers_survive_the_new_paths():
    csv_read = read_any("cafe.csv", csv_bytes(CAFE_ROWS))
    frame = csv_read.tables[0].frame
    sale = frame["Sale"].astype(str).tolist()
    assert "1,48,800" in sale[0] or "148800" in sale[0].replace(",", "")


# --------------------------------------------------------------------------
# PDF: text layer expected (system-generated files), scanned reported
# --------------------------------------------------------------------------


def test_pdf_figures_are_found():
    read = read_any("report.pdf", pdf_bytes(METRICS_TEXT))
    assert read.ok, read.warnings
    keys = [key for key, _ in read.figures]
    assert "footfall" in keys and "atp" in keys


def test_scanned_pdf_is_reported_with_no_numbers():
    read = read_any("scan.pdf", pdf_bytes([], blank=True))
    assert not read.ok
    assert "no selectable text" in read.warnings[0]
    assert read.figures == []


# --------------------------------------------------------------------------
# Batch merge: later upload wins per field, provenance kept
# --------------------------------------------------------------------------


def test_batch_merge_later_file_wins_and_provenance_is_kept():
    deck = ("deck.pptx", pptx_bytes())
    sheet = ("cafe.xlsx", xlsx_bytes(cafe_sheets()))
    batch = run_uploads([deck, sheet])
    assert batch.provenance.get("cafe") == "cafe.xlsx · Cafe"
    assert batch.unrecognised == []
    assert batch.field_sources() or batch.kpis  # figures recorded with sources


# --------------------------------------------------------------------------
# KPI sheets: the label a sheet uses still lands on the sidebar metric
# --------------------------------------------------------------------------


def test_kpi_sheet_labels_map_to_metric_keys():
    from brm.parsing import metric_key

    assert metric_key("Gross Box Office") == "gbo"
    assert metric_key("F&B") == "fnb"
    assert metric_key("Total Footfall") == "footfall"
    assert metric_key("Popcorn") is None


def test_empty_upload_batch_is_a_clean_result():
    batch = run_uploads([])
    assert batch.warnings == [] and batch.unrecognised == []
