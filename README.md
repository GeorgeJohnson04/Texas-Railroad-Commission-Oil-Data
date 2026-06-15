# TX RRC T-1 Filing Scraper & Volume Builder

Tooling to pull **Texas Railroad Commission (RRC) T-1 "Monthly Transportation &
Storage" filings** for a set of crude-oil pipelines, parse the barrel volumes out
of the PDFs, and roll everything up into an Excel workbook.

The pipeline (registration → search → PDF → parsed JSON → Excel) is built around
the RRC's public document portal at `rrcsearch3.neubus.com` (profile **29** =
T-1 reports).

---

## What it does

1. **Find which pipelines/registrations to pull** from a source Excel workbook.
2. **Scrape** the RRC portal's JSON API for every filing on each registration
   number (working around its reCAPTCHA v3 / Keycloak bearer-token flow).
3. **Download** the underlying T-1 PDF for each in-window filing and **parse** the
   barrel volumes (receipts, deliveries, balances, per-district detail).
4. **Write** the results into Excel workbooks — a raw filing log, per-registration
   volume sheets, and a merge back into the user's original pipeline workbook.

Filings are filtered to a date window (currently **2024-01 → present**, set in
`scrape_rrc.py` via `FILTER_START` / `FILTER_END`).

---

## Pipeline / run order

```
extract_registrations.py     # source .xlsx  -> registrations.json
        │
        ▼
scrape_rrc.py                # registrations -> rrc_data_<date>.xlsx (filing log)
        │
        ▼
fetch_and_parse.py           # downloads PDFs -> pdfs/, parses -> parsed/
        │
        ▼
write_volumes.py             # parsed/*.json -> Vol_<reg> sheets in workbook
        │
        ▼
merge_t1_into_originals.py   # fills blank Oil cells in the original workbook
```

### Step detail

| Script | Purpose |
|---|---|
| `extract_registrations.py` | Reads the source T-1 workbook and emits `registrations.json` — a map of pipeline sheet → registration numbers (plus a flat `unique_registrations` list). Re-run whenever the source workbook changes. |
| `scrape_rrc.py` | Core scraper + shared session/auth helpers. Bootstraps a token, queries `getSearchImages` per registration, and writes `rrc_data_<date>.xlsx` (a Summary sheet + one filing-by-filing sheet per registration). |
| `fetch_and_parse.py` | For each in-window filing, walks `doc_id → pieces → files`, downloads the PDF to `pdfs/<reg>/<YYYY-MM>.pdf`, then parses it to `parsed/<reg>/<YYYY-MM>.json`. Caches aggressively — re-runs skip work already on disk. |
| `parse_t1.py` | The PDF parser. Extracts summary totals and per-district receipts/deliveries from the 2024+ fillable T-1 form. Pre-2024 scanned filings yield no text → returns `status="scanned"`. Importable as `parse_t1()`. |
| `write_volumes.py` | Builds district-by-district volume sheets (`Vol_<reg>`) — Receipts / Deliveries / Build-Draw / Ending Balance, one column per month — into the `rrc_data_<date>.xlsx` workbook. |
| `merge_t1_into_originals.py` | Matches parsed T-1 facility rows back into the user's original pipeline sheets by (operator, facility) and period, filling **only empty** Oil cells. Never overwrites populated cells or formulas. |
| `reparse_cache.py` | Re-parses every cached PDF under `pdfs/` with the current `parse_t1.py` and overwrites `parsed/*.json`. **Network-free** — use after improving the parser. |

### Reconnaissance / debugging helpers

These were used to reverse-engineer the portal and are kept for reference:

- `discover.py` — one-time API reconnaissance; records every XHR into `discovery/`.
- `probe_pdf.py` / `probe_pdf2.py` — download a single PDF and report whether it's
  fillable text (parseable) or a scanned image.

---

## Quick start

```bash
# 1. (only if the source workbook changed) regenerate the registration map
python extract_registrations.py

# 2. scrape the filing log for all registrations
python scrape_rrc.py
#    ...or a subset:
python scrape_rrc.py 08-0169 7C-0444

# 3. download + parse PDFs (cached; safe to re-run)
python fetch_and_parse.py

# 4. build the per-registration volume sheets
python write_volumes.py

# 5. (optional) merge T-1 volumes into the original pipeline workbook
python merge_t1_into_originals.py
```

> **Note on the browser step:** `scrape_rrc.py` / `fetch_and_parse.py` briefly
> launch a **real, visible Chrome** (`headless=False`) to clear reCAPTCHA v3,
> which scores headless browsers too low. Don't be surprised when a window pops
> up; it closes itself once the token is captured. Sessions auto re-bootstrap on
> `401/403`, with exponential backoff on `429`.

---

## Dependencies

- Python 3.10+ (uses `str | None` syntax)
- [`playwright`](https://playwright.dev/python/) (with the Chrome channel installed)
- `requests`
- `openpyxl`
- `pdfplumber`

```bash
pip install playwright requests openpyxl pdfplumber
playwright install chrome
```

---

## Directory layout

```
Bret/
├── registrations.json                  # pipeline → registration map (generated)
├── rrc_data_<date>.xlsx                # scraped filing log + volume sheets (generated)
├── Latest Rail Road Commision ...xlsx  # source / merged pipeline workbooks
│
├── pdfs/<reg>/<YYYY-MM>.pdf            # cached raw T-1 PDFs
├── parsed/<reg>/<YYYY-MM>.json         # cached parsed volumes
├── discovery/                          # API recon artifacts (HTML/PNG/JSONL)
│
├── extract_registrations.py
├── scrape_rrc.py
├── fetch_and_parse.py
├── parse_t1.py
├── write_volumes.py
├── merge_t1_into_originals.py
├── reparse_cache.py
├── discover.py / probe_pdf*.py        # recon helpers
└── *_log.txt / *_run.log              # run logs from prior executions
```

---

## Notes & gotchas

- **Scanned filings.** Many pre-2024 T-1s are scanned images with no extractable
  text. `parse_t1()` returns `status="scanned"` for these; `fetch_and_parse.py`
  backfills year/month/operator from the search index so columns still line up.
- **Output filename is dated.** `rrc_data_<YYYY-MM-DD>.xlsx`, `write_volumes.py`,
  and the workbook path all key off **today's date** — run the scrape and the
  volume-writer on the same day, or rename accordingly.
- **`registrations.json` source name.** `extract_registrations.py` points at a
  specific source workbook filename near the top of the file; update that constant
  if the source workbook is renamed.
- **Rate limiting.** A global `REQUEST_SLEEP` (0.4s) throttles requests; backoffs
  of 15/45/120/300s handle `429`s.
