# Miraj BRM PPT Maker

Offline Streamlit app that turns the monthly BRM figures and the Excel/PDF reports
into a black-and-gold PowerPoint deck for Miraj Cinemas, Indore.

Everything runs on the machine it is installed on: no API, no account, no internet.

## Run it

```bash
pip install -r requirements.txt
streamlit run app.py
```

Streamlit prints a local address (usually http://localhost:8501). Press
**Use sample data** in the sidebar to see a full deck before your own numbers are ready.

## What the deck contains

| # | Slide | Source |
|---|-------|--------|
| 1 | Cover — Miraj Cinemas, Indore, BRM month, Footfall / ATP / SPH / GBO, Break Even | sidebar |
| 2 | KPIs — this month vs LYSP with growth | sidebar |
| 3 | Top 10 Cafe Items — Item, Qty, Sale, LYSP Sale, variance | upload sheet |
| 4 | Top 10 Movies — Movie, Admits, GBO, share | upload sheet |
| 5 | VAS Report — BMS, District, PopeXpress, Zomato: admits and collection | upload sheet |
| 6 | Language wise contribution — donut chart plus table | upload sheet |

13.33 × 7.5 in widescreen, black background, gold headings, white figures.
File name: `BRM_<Month>.pptx` (for example `BRM_November_2026.pptx`).

## Sidebar

- **Month** — November 2026 onwards, 24 months.
- **Figures** — Footfall, ATP, SPH, GBO, NBO, F&B Sale, IPH, ASR, TSR, APC, AVT.
- **LYSP** — the same eleven figures for last year same period. Left at 0, growth shows as —.
- **Break Even** — fixed cost per month, distributor net realisation and F&B margin.
  Break Even footfall = fixed cost ÷ (ATP × realisation + SPH × margin). The cover shows
  that footfall and the percentage your actual footfall reaches.

## Uploading reports

One workbook can hold several sheets; each sheet is recognised by its header row, and
extra sheets are listed as "not recognised" instead of being guessed at.

| Sheet | Columns it needs (case-insensitive, matched by keyword) |
|-------|--------------------------------------------------------|
| Cafe | `Item` (or Product/Menu), `Qty`, `Sale`, optional `LYSP Qty`, `LYSP Sale` |
| Movies | `Movie` (or Film/Title), `Admits`, `GBO` (or Gross/Collection), optional `LYSP Admits` |
| VAS | `Platform` (or Aggregator/Channel), `Admits`, `Collection`, optional `LY Admits` |
| Language | `Language`, `Admits` |

- Money can be typed as text (`₹1,03,45,800`, `1,03,45,800`); it is cleaned on import.
- A title row above the header is handled — the first three rows are tried as the header.
- A missing column is filled with 0 and named in **Data checks**; nothing is invented.
- CSV files work the same way as a one-sheet Excel file.
- PDFs are read with PyPDF2. Labelled figures (Footfall, ATP, GBO …) are listed in an
  expander so they can be typed into the sidebar — they are never applied automatically.
  A scanned PDF has no selectable text and is reported as such.

## Files

- `app.py` — the whole app: parsing, KPI maths, chart, deck builder, UI.
- `.streamlit/config.toml` — the black/gold Streamlit theme.
- `requirements.txt` — streamlit, python-pptx, pandas, openpyxl, matplotlib, PyPDF2, numpy.
