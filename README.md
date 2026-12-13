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
| 1 | Cover — Miraj Cinemas, Indore, BRM period, Footfall / ATP / SPH / GBO, Break Even | sidebar |
| 2 | Period vs LYSP — all eleven figures with growth, plus a movement line | sidebar |
| 3 | YTD (April → month) vs LYSP — same table, NA until YTD figures are entered | sidebar |
| 4 | KPIs — IPH, ASR, TSR, APC, AVT against LYSP, then headline figures | sidebar |
| 5 | Top 10 Cafe Items · period — ranked by Qty, Net Sales, Mix %, variance | upload sheet |
| 6 | Top 10 Cafe Items · YTD — same table for the cumulative report | cumulative sheet |
| 7 | Top 10 MRP Items · period — RTD beverage rows from the cafe sheet | upload sheet |
| 8 | Top 10 MRP Items · YTD | cumulative sheet |
| 9 | VAS Report — BMS, District, PopeXpress, Zomato: admits and collection | upload sheet |
| 10 | Top 10 Movies · period — Movie, Admits, Gross Box Office, share | upload sheet |
| 11 | Top 10 Movies · YTD | cumulative sheet |
| 12 | Language wise contribution — donut chart plus table | upload sheet |

13.33 × 7.5 in widescreen, black background, gold headings, white figures.
File name: `BRM_<Month>_<Year>_Indore.pptx` (for example `BRM_November_2026_Indore.pptx`).

## Sidebar

- **Month** — November 2026 onwards, 24 months.
- **Figures** — Footfall, ATP, SPH, GBO, NBO, F&B Sale, IPH, ASR, TSR, APC, AVT.
- **LYSP** — the same eleven figures for last year same period. Left at 0, growth shows as —.
- **YTD — April to month** — cumulative figures and YTD LYSP; left at 0, the YTD slide shows NA.
- **Break Even** — fixed cost per month, distributor net realisation and F&B margin.
  Break Even footfall = fixed cost ÷ (ATP × realisation + SPH × margin). The cover shows
  that footfall and the percentage your actual footfall reaches.

## Uploading reports

One workbook can hold several sheets; each sheet is recognised by its header row, and
extra sheets are listed as "not recognised" instead of being guessed at.

| Sheet | Columns it needs (case-insensitive, matched by keyword) |
|-------|--------------------------------------------------------|
| Cafe | `Item` (or Product/Menu), `Qty`, `Sale`, optional `LYSP Qty`, `LYSP Sale`, optional `Category` (RTD rows feed the MRP slides) |
| Movies | `Movie` (or Film/Title), `Admits`, `GBO` (or Gross/Collection), optional `LYSP Admits` |
| VAS | `Platform` (or Aggregator/Channel), `Admits`, `Collection`, optional `LY Admits` |
| Language | `Language`, `Admits` |

- Money can be typed as text (`₹1,03,45,800`, `1,03,45,800`); it is cleaned on import.
- A title row above the header is handled — the first three rows are tried as the header.
- A missing column is filled with 0 and named in **Data checks**; nothing is invented.
- CSV/TSV/TXT files work the same way as a one-sheet Excel file (encodings and
  delimiters are sniffed).
- **PowerPoint (.pptx) uploads are read back**: table shapes and "Footfall 184500"
  style text frames become data, the same way as a workbook.
- Old `.xls` files need `xlrd` installed; the app says so clearly if it is missing.
- Files are recognised by their content, not just the extension - a text file renamed
  to `.xlsx` is reported as corrupt instead of crashing.
- PDFs are read with pypdf (PyPDF2 fallback). Labelled figures (Footfall, ATP, GBO …) are listed in an
  expander so they can be typed into the sidebar — they are never applied automatically.
  A scanned PDF has no selectable text and is reported as such, with no numbers read.
- Several files can be uploaded at once; everything is merged into one model.
  When two files carry the same figure, the later upload wins - see
  **Where each figure came from**. **What was read from each upload** lists every
  file (format, what was read, used or not), and anything not recognised is
  reported and left out rather than guessed at.

## Files

- `app.py` — the whole app: parsing, KPI maths, chart, deck builder, UI.
- `.streamlit/config.toml` — the black/gold Streamlit theme.
- `requirements.txt` — streamlit, python-pptx, pandas, openpyxl, matplotlib, PyPDF2, numpy.
