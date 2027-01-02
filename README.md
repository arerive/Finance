# Finance Dashboard — auto-reads headers from Excel / Google Sheets / a database

**Yes, it's possible — this repo now does exactly that.** The dashboard
contains **zero hardcoded table or column names**. It re-reads your
source on refresh, and builds the table headers, KPI cards, schema
panel and charts from whatever it finds.

So if your sheet/database has a header like `amount`, `merchant_code`
or `due_date`, the dashboard shows it automatically — and if you
add/rename a column in the source, it appears on the next refresh
with **no code change**.

Supported sources: **Google Sheets** (paste a shared link), **Excel**
(.xlsx upload or file path), **CSV**, and **SQLite** databases.

## How it works

```
Database ──(PRAGMA table_info / sqlite_schema)──▶ GET /api/schema
                                                      │  tables + column headers, types, PK
                                                      ▼
                                          frontend generates:
                                          • table selector (one tab per table)
                                          • <thead> headers   • KPI cards (Σ / Ø per numeric header)
                                          • schema panel     • charts (category bars, trend line)
```

Each header is classified at runtime as `numeric`, `date` or `text`
(declared type verified against real values), which drives the stats:
sum/avg/min/max for numbers, top values for text, a time series when a
date + numeric pair exists.

## Run it

No packages to install — Python 3.9+ standard library only.

```bash
python3 app.py            # creates data/finance.db with sample data on first run
# open http://localhost:8000
```

If **`docs/data/database.xlsx`** exists (the docs site's linked
file), this dashboard **autoloads it on open** instead of the
sample data — same file, no upload/connect step needed.

### Deploy it live (public URL)

**Localhost only (GitHub Pages is OFF):** the old **Finance
Database System** site in `docs/` (dashboard, transactions and
suppliers pages) runs on your own PC:

**1-click (recommended):** double-click **`docs/AdibaFinance.vbs`**
(Windows) or run **`./docs/AdibaFinance.sh`** (Mac/Linux). The server
starts hidden — no console window — and your browser opens
http://localhost:8000/ automatically. Double-clicking again just
reopens the browser. Stop it anytime with `docs/stop-site.bat`
(Windows) or `./docs/stop-site.sh`.

**New PC — no administrator password needed:** if the PC has no
Python 3, the launchers **download a portable Python into
`docs/.python-embed/`** (this folder only — no installer, no
`winget`, no system PATH change, nothing written outside the
project folder, so no UAC/admin prompt), then start the site.
Windows uses the official embeddable zip from python.org
(`AdibaFinance.bat`, reached automatically via `AdibaFinance.vbs`);
macOS/Linux use a portable CPython build from GitHub
(`AdibaFinance.sh`). First run needs internet for that one
download (~12 MB on Windows); afterwards the folder is reused
offline — delete `docs/.python-embed/` to remove it again. Only
if the download itself fails does Windows fall back to the
official per-user installer, and Mac/Linux print the OS install
command (`xcode-select --install` / `sudo apt-get install python3`).

Manual alternative:

```sh
cd docs
python server.py        # Python 3, standard library only — nothing to install
# then open http://localhost:8000/
```

**Use your existing Excel database (two-way sync):** copy your
Excel file to `docs/data/database.xlsx` (or a CSV to
`docs/data/database.csv`) before starting the server — **data
autoloads when you open http://localhost:8000**, no import click
needed. Any other `.xlsx`/`.csv` dropped into `docs/data/` is
also picked up automatically on open (sorted order, `database.*`
first, files without recognizable headers skipped; the banner
shows which file loaded). The dashboard then loads from that
file, and every Add/Edit inside
the dashboard saves straight back into it (headers, column
order, extra columns, title rows and TOTAL rows are preserved;
a “Loaded from linked file …” banner confirms the mode). If the workbook has several sheets — e.g. one tab per year (2024, 2025, 2026) — the dashboard shows a **tab per sheet** above the table: switching tabs loads that sheet, and Add/Edit saves back to the selected sheet only, leaving other years untouched (your choice is remembered). For single-sheet sources the tabs instead filter by the years present in the data. Use **+ Add Year** above the table to add a year yourself: on a linked Excel it creates that sheet in your workbook (headers copied from the current sheet) and switches to it; elsewhere it adds a remembered year-filter tab. To
link a file stored elsewhere, set
`FINANCE_DB_FILE=/path/to/database.xlsx` in the environment
before `python server.py`. Without a linked file, edits save
to `docs/data/procurement.json` as before.

`docs/server.py` binds `127.0.0.1` (this PC only; set
`HOST=0.0.0.0` to also allow your local network) and serves
records via `/api/procurement` (from the linked file above, or
`docs/data/procurement.json`). The site includes secure browser-only
CSV/Excel import: files are parsed in the tab with native parsers
(CSV delimiter/header sniffing; a small zip+XML `.xlsx` reader —
no third-party library, nothing uploaded; 10 MB / 50,000-row
caps, cells escaped at render, exports neutralize spreadsheet
formulas leading `= + - @`), cached only in that browser's local
storage, and shared with the transactions/suppliers pages. The
newer dashboard's static site is not used; the Python server
version below remains available locally.

**Container/PaaS:** the included `Dockerfile` / `render.yaml` make this a one-click deploy:

- **Render (free):** New → Blueprint → select this repo → Deploy.
  Or New → Web Service with build `pip install -r requirements.txt`,
  start `python -u app.py`.
- **Railway / Fly.io / any Docker host:** point it at this repo's
  `Dockerfile`. The app listens on `$PORT` (default 8000).
- **Your Google Sheet on the deployed site:** set the env var
  `FINANCE_GOOGLE_SHEET_URL` to your link-shared sheet URL
  (Render/Railway: Settings → Environment). Uploaded Excel files on
  free tiers are kept in memory/ephemeral disk, so the env-var
  Google Sheet connection is the durable option for a public deploy.

### Connect Google Sheets (live)

In the dashboard's **📁 Data source** panel, paste your sheet's URL:

1. In Google Sheets click **Share** → *General access* → **Anyone with
   the link can view**.
2. Copy the browser URL and paste it into the dashboard → **Connect**.
   No API key needed — the server downloads the workbook via Google's
   export link, so **every tab becomes a table with its real name**.
3. **↻ Refresh / Re-sync** re-downloads the latest values. Renaming a
   header in the sheet shows up here after a re-sync.

Or start the server already connected:

```bash
FINANCE_GOOGLE_SHEET_URL='https://docs.google.com/spreadsheets/d/<id>/edit' python3 app.py
```

> Private/unshared sheets can't be fetched — the dashboard tells you
> this. Fallback: **File → Download → Microsoft Excel (.xlsx)** in
> Google Sheets, then upload that file below. Works identically.

### Use an Excel or CSV file

- **In the UI:** upload `.xlsx` / `.xlsm` / `.csv` in the Data source
  panel (the choice is remembered across restarts), or
- **By file path:** `FINANCE_DB_PATH=my-expenses.xlsx python3 app.py`
  (re-saving the file is picked up automatically), or
- **Import a CSV into SQLite:** `python3 scripts/import_csv.py expenses.csv`

How headers are read from a sheet/file: the **first row with column
names is the header row** (title rows above it are skipped), that row
becomes the dashboard headers, and each tab/sheet becomes a table.
Duplicate header names get a `_2` suffix. Excel dates and numbers are
converted properly; formula cells show their last calculated values.
Legacy `.xls`: re-save as `.xlsx` first.

### Import CSV in the browser only (private, no upload)

The **🔒 Import CSV in browser only** control in the Data source panel
parses a `.csv` entirely in your browser tab — the file is never sent
to the server and no copy is stored there. Safeguards: 10 MB / 50,000-row
caps (so a huge file can't freeze the tab), every cell is escaped when
rendered (a `<script>` cell displays as inert text), and the
**Export CSV** button neutralizes formula-injection cells (leading
`=`, `+`, `-`, `@` get a `'` prefix) before the file is opened in
Excel/Sheets. The imported table replaces the view until you choose
**← Back to server data** (or connect/upload another source); it is
remembered in this browser only (never uploaded) and **autoloads
next time you open the dashboard in this browser**. Header row,
KPIs and charts are auto-generated from the CSV just like server
sources. For larger files use the server upload above (anyone who can
reach a public deployment URL can also use that upload — private
deployments only, or add auth first).

### Use your own SQLite database

```bash
FINANCE_DB_PATH=/path/to/your.db python3 app.py
```

Any SQLite file works — the dashboard adapts to whatever tables and
headers are inside it, re-reading the schema on every request.

### Try the auto-read yourself

```bash
sqlite3 data/finance.db "ALTER TABLE transactions ADD COLUMN merchant_code TEXT;"
# refresh the dashboard → the new header, KPI/schema panel and data column
# appear on their own. Remove it with:
sqlite3 data/finance.db "ALTER TABLE transactions DROP COLUMN merchant_code;"
```

## API

| Endpoint | Returns |
|---|---|
| `GET /api/schema` | Current source + every table/sheet with its headers and row count |
| `GET /api/stats?name=transactions` | Per-header stats (sum/avg/min/max, distinct, nulls, top values, time series) |
| `GET /api/table?name=transactions&limit=100&q=…` | Rows with `headers` taken straight from the source |
| `GET /api/health` | Server + current source status |
| `POST /api/refresh` | Re-read the source (re-fetch Google Sheet / re-read Excel file) |
| `POST /api/source/google` `{url}` | Connect a Google Sheet by URL |
| `POST /api/upload` `{filename, content_base64}` | Upload an .xlsx/.csv file as the source |
| `POST /api/source/sample` | Switch back to the sample SQLite data |

## Layout

- `app.py` — server, Excel (.xlsx) parser, Google Sheets fetcher, schema
  auto-discovery, per-header stats, sample DB seed
- `static/` — dashboard frontend (`index.html`, `app.js`, `style.css`)
- `scripts/import_csv.py` — CSV → SQLite table (headers from CSV first row)
- `data/` — generated on first run and gitignored: sample DB, the
  Excel/Google sync cache (`_synced.db`), uploads, saved source choice

## Verified

- SQLite: adding a column with `ALTER TABLE` makes it appear in
  `/api/schema`, `/api/stats` and the dashboard with no code change.
- Excel: a 3-sheet `.xlsx` fixture (title row, real Excel dates,
  duplicate headers) uploads correctly — sheets become tables
  (`Transactions 2026`, `Budgets`, …), first row = headers,
  `Amount (RM)` auto-detected as the numeric series column.
- Google Sheets: URL/gid parsing and the workbook-fetch → parse →
  sync path verified offline with a mocked export response; a
  private/unreachable sheet returns a clear error and keeps the
  previous source. (Live fetching needs normal internet access to
  `docs.google.com` and a link-shared sheet.)
