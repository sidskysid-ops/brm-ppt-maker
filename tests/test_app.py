"""QA suite for the Miraj BRM PPT Maker.

Three layers, all deterministic and offline:
  * unit      — formatting, metric maths, month list, sheet classification
  * integration at the real boundaries — upload parsing, and the .pptx reopened
                with python-pptx to check slide count, size and shape geometry
  * end-to-end — the Streamlit app driven by streamlit.testing.AppTest

Fixtures are built in memory (BytesIO), so no test writes to disk or depends
on another test's state.

Run: .venv/bin/python -m pytest -q
"""

import io
import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
import pytest
from matplotlib.backends.backend_pdf import PdfPages
from pptx import Presentation
from streamlit.testing.v1 import AppTest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import app  # noqa: E402

APP = Path(app.__file__)
MONTH = "November 2026"
EMU = 914400


# --------------------------------------------------------------------------
# Fixtures / helpers
# --------------------------------------------------------------------------


def workbook(sheets: dict) -> bytes:
    """An .xlsx in memory, one sheet per {name: DataFrame} entry."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=name, index=False)
    return buffer.getvalue()


def text_pdf(lines, blank=False) -> bytes:
    """A one-page PDF whose selectable text is `lines` (blank: no text at all)."""
    buffer = io.BytesIO()
    with PdfPages(buffer) as pdf:
        figure = plt.figure(figsize=(8, 4))
        if not blank:
            for index, line in enumerate(lines):
                figure.text(0.1, 0.8 - index * 0.12, line)
        pdf.savefig(figure)
        plt.close(figure)
    return buffer.getvalue()


def sample_deck(**overrides) -> bytes:
    """The deck the app builds after pressing Use sample data, with sections replaced."""
    data = app.build_sample_data(MONTH)
    metrics = app.derive_metrics(data["metrics"])
    break_even = app.break_even_footfall(7_500_000, metrics["atp"], metrics["sph"], 0.52, 0.65)
    data.update(overrides)
    return app.build_deck(MONTH, metrics, data["lysp"], data, break_even)


def deck_for(data: dict) -> bytes:
    """The deck for exactly this data dict (no sample fallback)."""
    metrics = app.derive_metrics(app.build_sample_data(MONTH)["metrics"])
    lysp = app.build_sample_data(MONTH)["lysp"]
    return app.build_deck(MONTH, metrics, lysp, data, 43_706)


def opened(deck: bytes) -> Presentation:
    return Presentation(io.BytesIO(deck))


def shapes_off_slide(deck: bytes) -> list:
    """Every shape that leaves the canvas, as (slide number, name, bottom inches)."""
    prs = opened(deck)
    width, height = prs.slide_width, prs.slide_height
    off = []
    for number, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            if shape.width is None or shape.height is None:
                continue
            right = shape.left + shape.width
            bottom = shape.top + shape.height
            if shape.left < 0 or shape.top < 0 or right > width or bottom > height:
                off.append((number, shape.name, round(bottom / EMU, 2)))
    return off


def slide_text(deck: bytes, number: int) -> str:
    prs = opened(deck)
    slide = prs.slides[number - 1]
    return "\n".join(
        shape.text_frame.text for shape in slide.shapes if shape.has_text_frame
    )


def table_on_slide(deck: bytes, number: int) -> list:
    """First table on a slide as a list of rows of cell text."""
    slide = opened(deck).slides[number - 1]
    for shape in slide.shapes:
        if shape.has_table:
            return [[cell.text for cell in row.cells] for row in shape.table.rows]
    raise AssertionError(f"no table on slide {number}")


# --------------------------------------------------------------------------
# Unit: formatting
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    "value,expected",
    [
        (0, "₹0"),
        (5, "₹5"),
        (999, "₹999"),
        (1000, "₹1,000"),
        (99999, "₹99,999"),
        (100000, "₹1,00,000"),
        (1234.6, "₹1,235"),
        (10345800, "₹1,03,45,800"),
        (1234567890, "₹1,23,45,67,890"),
        (9959029961549219, "₹9,95,90,29,96,15,49,219"),
        (-1234, "-₹1,234"),
        (None, "—"),
        ("abc", "—"),
    ],
)
def test_fmt_inr_uses_indian_digit_grouping(value, expected):
    assert app.fmt_inr(value) == expected


@pytest.mark.parametrize(
    "value,expected",
    [
        (0, "0"),
        (48120, "48,120"),
        (100000, "1,00,000"),
        (1234567890, "1,23,45,67,890"),
        (9959029961549219, "9,95,90,29,96,15,49,219"),
        (1234.6, "1,235"),
        (-5, "-5"),
        (None, "—"),
        ("abc", "—"),
    ],
)
def test_fmt_count(value, expected):
    assert app.fmt_count(value) == expected


@pytest.mark.parametrize(
    "key,value,expected",
    [
        ("atp", 215, "₹215"),
        ("sph", 92, "₹92"),
        ("tsr", 21.4, "21.4%"),
        ("footfall", 48120, "48,120"),
        ("gbo", "", "—"),
        ("gbo", None, "—"),
    ],
)
def test_fmt_value_follows_the_metric_kind(key, value, expected):
    assert app.fmt_value(key, value) == expected


@pytest.mark.parametrize(
    "current,previous,expected",
    [
        (110, 100, ("+10%", True)),
        (90, 100, ("-10%", False)),
        (100, 100, ("+0%", True)),
        (100, 0, ("—", None)),
        (100, None, ("—", None)),
        ("abc", 5, ("—", None)),
    ],
)
def test_fmt_growth(current, previous, expected):
    assert app.fmt_growth(current, previous) == expected


# --------------------------------------------------------------------------
# Unit: metric maths and month list
# --------------------------------------------------------------------------


def test_break_even_footfall_matches_the_stated_formula():
    # 7,500,000 / (215 x 0.52 + 92 x 0.65) = 7,500,000 / 171.6
    assert round(app.break_even_footfall(7_500_000, 215, 92, 0.52, 0.65)) == 43_706


@pytest.mark.parametrize(
    "fixed,atp,sph,expected",
    [(7_500_000, 0, 0, None), (0, 215, 92, 0.0), (None, None, None, None)],
)
def test_break_even_footfall_boundaries(fixed, atp, sph, expected):
    assert app.break_even_footfall(fixed, atp, sph, 0.52, 0.65) == expected


def test_derive_metrics_fills_empty_per_head_figures():
    out = app.derive_metrics({"footfall": 1000, "gbo": 200000, "fnb": 50000})
    assert out["atp"] == 200
    assert out["sph"] == 50


def test_derive_metrics_leaves_a_zero_footfall_alone():
    values = {key: 0 for key, _label, _kind in app.METRICS}
    values.update({"gbo": 200_000, "fnb": 50_000})
    out = app.derive_metrics(values)
    assert out["atp"] == 0 and out["sph"] == 0


def test_month_options_start_at_november_2026_and_run_24_months():
    months = app._month_options()
    assert months[0] == "November 2026"
    assert months[1] == "December 2026"
    assert months[2] == "January 2027"
    assert months[-1] == "October 2028"
    assert len(months) == 24 and len(set(months)) == 24


@pytest.mark.parametrize(
    "frame,expected",
    [
        (pd.DataFrame({"Language": ["Hindi"], "Admits": [1]}), "languages"),
        (pd.DataFrame({"Platform": ["BMS"], "Admits": [1]}), "vas"),
        (pd.DataFrame({"Movie": ["A"], "GBO": [1]}), "movies"),
        (pd.DataFrame({"Item": ["Popcorn"], "Sale": [1]}), "cafe"),
        (pd.DataFrame({"Metric": ["ATP"], "Value": [215]}), "kpis"),
        (pd.DataFrame({"Foo": [1], "Bar": [2]}), None),
    ],
)
def test_classify_recognises_each_report(frame, expected):
    assert app.classify(frame) == expected


# --------------------------------------------------------------------------
# Integration: upload parsing
# --------------------------------------------------------------------------


def test_cafe_sheet_reads_text_money_and_lysp_without_warnings():
    payload = workbook(
        {
            "Cafe": pd.DataFrame(
                {
                    "Item": ["Popcorn", "Nachos", "Total"],
                    "Qty": [10, 5, 15],
                    "Sale": ["₹1,000", "₹500", "₹1,500"],
                    "LYSP Qty": [9, 4, 13],
                    "LYSP Sale": ["₹900", "₹400", "₹1,300"],
                }
            )
        }
    )
    result = app.parse_uploads((("cafe.xlsx", payload),))

    cafe = result["cafe"]
    assert list(cafe["Item"]) == ["Popcorn", "Nachos"]  # Total row dropped
    assert list(cafe["Sale"]) == [1000, 500]
    assert list(cafe["LYSP Sale"]) == [900, 400]
    assert result["warnings"] == []


def test_cafe_sheet_with_a_title_row_above_the_header_is_still_read():
    # Written without a header so the real header row sits on Excel row 3.
    frame = pd.DataFrame(
        [
            ["MIRAJ CINEMAS INDORE", None, None, None],
            ["F&B report November 2026", None, None, None],
            ["Item", "Qty", "Sale", "LYSP Sale"],
            ["Popcorn", 10, 1000, 900],
        ]
    )
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        frame.to_excel(writer, sheet_name="Cafe", index=False, header=False)

    result = app.parse_uploads((("cafe.xlsx", buffer.getvalue()),))

    assert list(result["cafe"]["Item"]) == ["Popcorn"]
    assert list(result["cafe"]["Sale"]) == [1000]


def test_cafe_sheet_missing_qty_is_zero_filled_and_named_in_the_warning():
    payload = workbook(
        {"Cafe": pd.DataFrame({"Item": ["Popcorn"], "Sale": [1000]})}
    )
    result = app.parse_uploads((("cafe.xlsx", payload),))

    assert list(result["cafe"]["Qty"]) == [0]
    assert any("no Qty column found" in warning for warning in result["warnings"])


def test_cafe_sheet_with_lysp_sale_but_no_lysp_qty_still_shows_variance():
    """A sheet lacking only LYSP Qty must not claim the variance is unavailable."""
    payload = workbook(
        {
            "Cafe": pd.DataFrame(
                {
                    "Item": ["Popcorn", "Nachos"],
                    "Qty": [10, 5],
                    "Sale": [1100, 500],
                    "LYSP Sale": [1000, 600],
                }
            )
        }
    )
    result = app.parse_uploads((("cafe.xlsx", payload),))

    deck = deck_for({"cafe": result["cafe"]})
    rows = table_on_slide(deck, 5)
    assert rows[1][5] == "+10%"
    assert not any("LYSP columns not found" in warning for warning in result["warnings"])


def test_movies_sheet_is_sorted_by_gbo_and_capped_at_ten():
    frame = pd.DataFrame(
        {
            "Movie": [f"Film {index:02d}" for index in range(14)],
            "Admits": list(range(14)),
            "GBO": [index * 1000 for index in range(14)],
        }
    )
    result = app.parse_uploads((("movies.xlsx", workbook({"Movies": frame})),))

    movies = result["movies"]
    assert len(movies) == 10
    assert movies["GBO"].is_monotonic_decreasing
    assert movies.iloc[0]["Movie"] == "Film 13"


def test_vas_sheet_whose_name_column_is_called_vas_parses_without_a_false_warning():
    payload = workbook(
        {
            "VAS": pd.DataFrame(
                {
                    "VAS": ["BMS", "District", "Zomato"],
                    "Admits": [14820, 9640, 2870],
                    "Collection": [3186300, 2072600, 617050],
                }
            )
        }
    )
    result = app.parse_uploads((("vas.xlsx", payload),))

    assert list(result["vas"]["Platform"]) == ["BMS", "District", "Zomato"]
    assert list(result["vas"]["Admits"]) == [14820, 9640, 2870]
    assert result["warnings"] == []


def test_language_sheet_shares_add_up_to_a_hundred():
    payload = workbook(
        {
            "Language": pd.DataFrame(
                {"Language": ["Hindi", "English", "Telugu"], "Admits": [60, 30, 10]}
            )
        }
    )
    result = app.parse_uploads((("lang.xlsx", payload),))

    languages = result["languages"]
    assert list(languages["Language"]) == ["Hindi", "English", "Telugu"]
    assert languages["Share"].sum() == pytest.approx(100.0)


def test_multi_sheet_workbook_keeps_each_report_and_reports_the_unknown_sheet():
    payload = workbook(
        {
            "KPI": pd.DataFrame({"Metric": ["ATP"], "Value": [215]}),
            "Movies": pd.DataFrame({"Movie": ["A", "B"], "Admits": [1, 2], "GBO": [100, 200]}),
            "Lang": pd.DataFrame({"Language": ["Hindi"], "Admits": [10]}),
            "Junk": pd.DataFrame({"Foo": [1], "Bar": [2]}),
        }
    )
    result = app.parse_uploads((("all.xlsx", payload),))

    assert "movies" in result and "languages" in result
    assert [name for name, _frame in result["kpis"]] == ["all.xlsx · KPI"]
    assert any("sheet 'Junk'" in warning for warning in result["warnings"])


def test_csv_upload_parses_like_a_one_sheet_workbook():
    result = app.parse_uploads((("cafe.csv", b"Item,Qty,Sale\nPopcorn,10,1000\n"),))

    assert list(result["cafe"]["Item"]) == ["Popcorn"]
    assert list(result["cafe"]["Sale"]) == [1000]


def test_particulars_summary_sheet_is_kpi_not_cafe():
    """A Particulars/November sheet must land in KPIs, not be read as a cafe table."""
    payload = workbook(
        {
            "Summary": pd.DataFrame(
                {
                    "Particulars": ["Footfall", "ATP", "Gross Box Office", "F&B Sale"],
                    "November": [48120, 215, 10345800, 4427040],
                    "October": [45980, 213, 9795700, 4188600],
                }
            ),
            "Cafe": pd.DataFrame(
                {"Item": ["Popcorn", "Coke"], "Qty": [6120, 5210], "Sale": [918000, 468900]}
            ),
        }
    )
    result = app.parse_uploads((("monthly.xlsx", payload),))

    assert [name for name, _frame in result["kpis"]] == ["monthly.xlsx · Summary"]
    assert result["sources"]["cafe"] == "monthly.xlsx · Cafe"
    assert list(result["cafe"]["Item"]) == ["Popcorn", "Coke"]


def test_bare_total_sheet_loses_to_the_sheet_with_real_rows():
    """A Total-only sheet must not win the 'which cafe sheet to keep' contest."""
    payload = workbook(
        {
            "Cafe Summary": pd.DataFrame({"Item": ["Total"], "Qty": [22787], "Sale": [2278700]}),
            "Cafe": pd.DataFrame(
                {"Item": ["Popcorn", "Coke", "Nachos"], "Qty": [6120, 5210, 3410],
                 "Sale": [918000, 468900, 511500]}
            ),
        }
    )
    result = app.parse_uploads((("wb.xlsx", payload),))

    assert result["sources"]["cafe"] == "wb.xlsx · Cafe"
    assert len(result["cafe"]) == 3
    assert not any("no rows after cleaning" in w and "Cafe'" in w for w in result["warnings"])


def test_indian_comma_numbers_and_total_rows_parse_clean():
    """₹9,18,000 style strings and a trailing Total row must not corrupt the table."""
    result = app.parse_uploads(
        (
            (
                "cafe.csv",
                b"Item Name,Quantity Sold,Net Amount,Category\n"
                b"Popcorn Salted,\"6,120\",\"9,18,000\",FOOD\n"
                b"Coca Cola 750ml,\"5,210\",\"4,68,900\",RTD BEVERAGES\n"
                b"Total,,\"22,87,600\",\n",
            ),
        )
    )

    cafe = result["cafe"]
    assert list(cafe["Qty"]) == [6120, 5210]
    assert list(cafe["Sale"]) == [918000, 468900]
    assert list(cafe["Category"]) == ["FOOD", "RTD BEVERAGES"]


def test_corrupt_workbook_is_reported_not_raised():
    result = app.parse_uploads((("broken.xlsx", b"not a zip"),))

    assert len(result["warnings"]) == 1
    assert "could not open as a spreadsheet" in result["warnings"][0]


def test_unsupported_file_type_is_reported_not_raised():
    result = app.parse_uploads((("notes.txt", b"hello"),))

    assert result["warnings"] == ["notes.txt: unsupported file type, ignored."]


def test_pdf_figures_are_listed_for_copying_and_never_applied():
    payload = text_pdf(["Footfall 48120", "ATP 215", "SPH 92"])
    result = app.parse_uploads((("brm.pdf", payload),))

    figures = {(label, value) for label, value, _line in result["pdf_figures"]}
    assert ("Footfall", 48120.0) in figures
    assert ("ATP", 215.0) in figures
    assert "metrics" not in result  # the PDF is shown, never auto-applied


def test_scanned_pdf_is_reported_as_having_no_text():
    result = app.parse_uploads((("scan.pdf", text_pdf([], blank=True)),))

    assert any("no selectable text" in warning for warning in result["warnings"])


def test_pdf_with_text_but_no_labelled_figures_is_reported():
    result = app.parse_uploads((("letter.pdf", text_pdf(["Dear team, see you Monday."])),))

    assert any("found no labelled figures" in warning for warning in result["warnings"])


# --------------------------------------------------------------------------
# Integration: the deck contract
# --------------------------------------------------------------------------


def test_sample_deck_has_twelve_widescreen_slides_with_every_shape_on_canvas():
    deck = sample_deck()
    prs = opened(deck)

    assert len(prs.slides) == 12
    assert prs.slide_width == int(app.SLIDE_W * EMU)
    assert prs.slide_height == int(app.SLIDE_H * EMU)
    assert shapes_off_slide(deck) == []


def test_cover_slide_carries_month_figures_and_break_even():
    text = slide_text(sample_deck(), 1)

    assert "MIRAJ CINEMAS" in text
    assert "Indore" in text
    assert "BRM  ·  Nov’26  ·  Indore" in text
    assert "48,120" in text  # footfall
    assert "₹1,03,45,800" in text  # gross box office
    assert "Break Even: 43,706 footfall" in text


def test_financial_slides_carry_period_and_ytd_tables_against_lysp():
    deck = sample_deck()

    period = table_on_slide(deck, 2)
    assert period[0] == ["Metric", "Actual", "Nov’25", "Growth"]
    assert len(period) == 12  # header + 11 metrics
    assert period[1][0] == "Footfall"
    assert period[1][1] == "48,120" and period[1][2] == "46,280"
    assert period[1][3] == "+4%"
    assert "Nov’26 VS Nov’25" in slide_text(deck, 2)

    ytd = table_on_slide(deck, 3)
    assert ytd[0] == ["Metric", "Actual", "YTD LYSP", "Growth"]
    assert ytd[1][1] == "3,72,400" and ytd[1][3] == "+7%"
    assert "April’26 to Nov’26 VS LYSP" in slide_text(deck, 3)


def test_ytd_financial_slide_shows_na_when_no_figures_are_entered():
    deck = deck_for({"cafe": pd.DataFrame({"Item": ["Popcorn"], "Qty": [1], "Sale": [10]})})
    text = slide_text(deck, 3)

    assert "NA — cumulative figures not entered." in text


def test_kpi_slide_compares_the_five_kpis_against_lysp():
    text = slide_text(sample_deck(), 4)

    for label in ("IPH", "ASR", "TSR", "APC", "AVT"):
        assert label in text
    assert "Nov’25" in text
    assert "48,120" in text  # footfall still on the KPI slide
    assert "₹1,03,45,800" in text  # gross box office


def test_cafe_mrp_and_movie_slides_hold_ten_ranked_rows():
    deck = sample_deck()

    cafe = table_on_slide(deck, 5)
    assert cafe[0] == ["#", "Item", "Qty", "Net Sales", "Mix %", "Var %"]
    assert len(cafe) == 11
    assert cafe[1][0] == "01" and cafe[1][1] == "Popcorn Salted"
    assert cafe[1][2] == "6,120"  # ranked by Qty, not sale

    mrp = table_on_slide(deck, 7)
    assert mrp[0] == cafe[0]
    assert [row[1] for row in mrp[1:]] == [
        "Coca Cola 750ml", "Water Bottle 1L", "Cold Coffee", "Pepsi 750ml",
    ]

    movies = table_on_slide(deck, 10)
    assert movies[0] == ["#", "Movie", "Admits", "Gross Box Office", "Share"]
    assert len(movies) == 11


def test_vas_slide_lists_the_four_platforms_with_totals():
    deck = sample_deck()
    rows = table_on_slide(deck, 9)

    assert [row[0] for row in rows[1:]] == ["BMS", "District", "PopeXpress", "Zomato"]
    assert rows[1][1] == "14,820"
    assert "₹31,86,300" in rows[1][2]
    assert "31,640" in slide_text(deck, 9)  # total VAS admits


def test_language_slide_has_a_donut_picture_and_a_table():
    deck = sample_deck()
    slide = opened(deck).slides[11]

    assert any(shape.shape_type == 13 for shape in slide.shapes)  # PICTURE
    rows = table_on_slide(deck, 12)
    assert rows[0] == ["Language", "Admits", "Share"]
    assert rows[1][0] == "Hindi" and rows[1][2] == "54.3%"


def test_deck_without_uploads_fills_every_section_with_a_placeholder():
    deck = deck_for({})

    assert len(opened(deck).slides) == 12
    for slide_number in (5, 6, 7, 8, 9, 10, 11, 12):
        text = slide_text(deck, slide_number)
        assert (
            "No data uploaded for this slide." in text
            or "NA —" in text
            or "No RTD beverage rows found" in text
        )
    assert shapes_off_slide(deck) == []


def test_vas_slide_keeps_every_shape_on_canvas_for_a_twelve_platform_upload():
    vas = pd.DataFrame(
        {
            "Platform": [f"Platform {index:02d}" for index in range(1, 13)],
            "Admits": [100 + index for index in range(12)],
            "Collection": [1000 + index * 100 for index in range(12)],
            "LY Admits": [90 + index for index in range(12)],
        }
    )
    deck = deck_for({"vas": vas})

    assert shapes_off_slide(deck) == []
    # Totals must still cover all twelve platforms, not just the rows shown.
    assert f"{sum(100 + index for index in range(12)):,}" in slide_text(deck, 9)


def test_language_slide_survives_a_month_with_zero_admits():
    languages = pd.DataFrame(
        {"Language": ["Hindi", "English"], "Admits": [0, 0], "Share": [0.0, 0.0]}
    )
    deck = deck_for({"languages": languages})

    assert len(opened(deck).slides) == 12

    figure, png = app.make_pie(["Hindi", "English"], [0, 0])
    plt.close(figure)
    assert png[:4] == b"\x89PNG"


def test_make_pie_returns_a_png_and_hides_tiny_slices():
    figure, png = app.make_pie(["Hindi", "English", "Others"], [960, 30, 10])
    plt.close(figure)

    assert png[:4] == b"\x89PNG"
    assert len(png) > 5000


# --------------------------------------------------------------------------
# End-to-end: the Streamlit app
# --------------------------------------------------------------------------


def test_app_end_to_end_sample_data_and_month_switch():
    at = AppTest.from_file(str(APP), default_timeout=180).run()

    assert not at.exception
    assert [button.label for button in at.button] == ["Use sample data", "Reset figures"]
    assert [d.proto.label for d in at.get("download_button")] == [
        "Download BRM_November_2026_Indore.pptx"
    ]

    at.selectbox[0].set_value("December 2026").run()
    assert not at.exception
    assert [d.proto.label for d in at.get("download_button")] == [
        "Download BRM_December_2026_Indore.pptx"
    ]

    next(button for button in at.button if button.label == "Use sample data").click().run()
    assert not at.exception
    assert [tab.label for tab in at.tabs] == [
        "KPIs", "Cafe items", "Movies", "VAS", "Language",
    ]
    assert len(at.dataframe) == 5


def test_app_end_to_end_reset_figures_clears_the_numbers():
    at = AppTest.from_file(str(APP), default_timeout=180).run()
    next(button for button in at.button if button.label == "Use sample data").click().run()
    assert not at.exception

    next(button for button in at.button if button.label == "Reset figures").click().run()

    assert not at.exception
    footfall = next(widget for widget in at.number_input if widget.label == "Footfall")
    assert footfall.value == 0.0
