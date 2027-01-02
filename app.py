#!/usr/bin/env python3
"""
Finance dashboard that auto-reads headers from your data source.

Supported sources — pick whichever your data lives in:
  * SQLite database          (default sample, or FINANCE_DB_PATH=your.db)
  * Excel workbook (.xlsx)   (docs/data/database.xlsx autoloads on open,
                              FINANCE_DB_PATH=your.xlsx, or upload in the UI)
  * CSV file                 (FINANCE_DB_PATH=your.csv,  or upload in the UI)
  * Google Sheet             (paste a shared link in the UI, or
                              FINANCE_GOOGLE_SHEET_URL=https://docs.google...)

In every case the header row of each table/sheet becomes the dashboard
headers automatically — no table/column names are hardcoded. Excel and
Google Sheets are synced into an internal SQLite cache (data/_synced.db);
refreshing re-reads the file / re-fetches the sheet, so new headers or
rows appear on their own.

Run:
    python3 app.py                                            # sample SQLite data
    FINANCE_DB_PATH=expenses.xlsx python3 app.py              # Excel workbook
    FINANCE_GOOGLE_SHEET_URL='https://docs.google.com/spreadsheets/d/...' python3 app.py
    python3 app.py --port 8000

No third-party packages required (Python >= 3.9 stdlib only).
"""

import argparse
import base64
import csv
import io
import json
import os
import re
import sqlite3
import threading
import zipfile
from datetime import datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import parse_qs, urlparse
from urllib.request import Request, urlopen
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parent
STATIC_DIR = ROOT / "static"
DATA_DIR = ROOT / "data"
UPLOAD_DIR = DATA_DIR / "uploads"
SYNCED_DB = DATA_DIR / "_synced.db"          # internal cache for Excel/CSV/Google sources
SOURCE_STATE = DATA_DIR / ".source.json"     # remembers uploaded/connected source across restarts

def _has_data_suffix(p: str) -> bool:
    return Path(str(p)).suffix.lower() in (".xlsx", ".xlsm", ".xls", ".csv")


_env_db = os.environ.get("FINANCE_DB_PATH") or os.environ.get("FINANCE_EXCEL_PATH") or ""
SQLITE_PATH = (Path(_env_db).expanduser() if _env_db and not _has_data_suffix(_env_db)
               else ROOT / "data" / "finance.db")
DB_PATH = SQLITE_PATH  # kept for scripts/import_csv.py compatibility

NUMERIC_HINTS = ("INT", "REAL", "FLOA", "DOUB", "DEC", "NUMERIC", "MONEY")
DATE_HINTS = ("DATE", "TIME")
MAX_UPLOAD_BYTES = 25 * 1024 * 1024


class SourceError(Exception):
    def __init__(self, message, status=400):
        super().__init__(message)
        self.status = status


def _has_data_suffix(p: str) -> bool:
    return Path(str(p)).suffix.lower() in (".xlsx", ".xlsm", ".xls", ".csv")


# --------------------------------------------------------------------------
# Current data source (sqlite | file[excel/csv] | google)
# --------------------------------------------------------------------------
_LOCK = threading.RLock()
SOURCE: dict = {"type": "sqlite", "label": "SQLite database", "path": str(SQLITE_PATH),
                "url": None, "last_synced": None, "_mtime": None}


def _file_label(path: Path) -> str:
    return {"csv": "CSV file"}.get(path.suffix.lstrip(".").lower(), "Excel workbook")


def _resolve_initial_source() -> None:
    env_google = os.environ.get("FINANCE_GOOGLE_SHEET_URL") or os.environ.get("GOOGLE_SHEET_URL")
    if env_google:
        SOURCE.update(type="google", label="Google Sheet", path=None, url=env_google)
        return
    if _env_db:
        p = Path(_env_db).expanduser()
        if _has_data_suffix(str(p)):
            SOURCE.update(type="file", label=_file_label(p), path=str(p), url=None)
        else:
            SOURCE.update(type="sqlite", label="SQLite database", path=str(p), url=None)
        return
    # Autoload the docs site's linked database file when present, so
    # opening this dashboard (python3 app.py) shows
    # docs/data/database.xlsx data with no upload/connect step.
    # database.* wins; otherwise the first parseable .xlsx/.csv
    # dropped into docs/data. (Excel edits are picked up on refresh
    # via maybe_resync_file, like any other file source.)
    docs_data = ROOT / "docs" / "data"
    for name in ("database.xlsx", "database.xlsm", "database.csv"):
        p = docs_data / name
        if p.is_file():
            SOURCE.update(type="file", label=_file_label(p), path=str(p), url=None)
            return
    try:
        candidates = (sorted(docs_data.glob("*.xlsx")) + sorted(docs_data.glob("*.xlsm"))
                      + sorted(docs_data.glob("*.csv")))
    except OSError:
        candidates = []
    for p in candidates:
        if p.name.startswith(("~$", ".")):
            continue  # Excel lock/temp files, hidden files
        try:
            datasets = load_file_datasets(p)
        except Exception:
            continue
        if datasets and any(h for _n, h, _r in datasets):
            SOURCE.update(type="file", label=_file_label(p), path=str(p), url=None)
            return
    # Otherwise restore the last uploaded/connected source, if any
    try:
        saved = json.loads(SOURCE_STATE.read_text(encoding="utf-8"))
    except Exception:
        return
    if saved.get("type") == "google" and saved.get("url"):
        SOURCE.update(type="google", label="Google Sheet", path=None, url=saved["url"])
    elif saved.get("type") == "file" and saved.get("path") and Path(saved["path"]).is_file():
        p = Path(saved["path"])
        SOURCE.update(type="file", label=_file_label(p), path=str(p), url=None)


def _save_source_state() -> None:
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        SOURCE_STATE.write_text(json.dumps(
            {"type": SOURCE["type"], "path": SOURCE.get("path"), "url": SOURCE.get("url")}),
            encoding="utf-8")
    except OSError:
        pass


def public_source() -> dict:
    detail = SOURCE.get("url") or (Path(SOURCE["path"]).name if SOURCE.get("path") else "")
    return {"type": SOURCE["type"], "label": SOURCE["label"], "detail": detail,
            "last_synced": SOURCE.get("last_synced")}


def effective_db_path() -> Path:
    if SOURCE["type"] in ("file", "google"):
        return SYNCED_DB
    return Path(SOURCE.get("path") or SQLITE_PATH)


def connect(path: Path | None = None) -> sqlite3.Connection:
    conn = sqlite3.connect(str(path or effective_db_path()))
    conn.row_factory = sqlite3.Row
    return conn


# --------------------------------------------------------------------------
# Sample SQLite database (only created when the file does not exist yet)
# --------------------------------------------------------------------------
def ensure_sample_db(db_path: Path) -> None:
    if Path(db_path).exists():
        return
    Path(db_path).parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(db_path)
    try:
        conn.executescript(
            """
            CREATE TABLE accounts (
                id       INTEGER PRIMARY KEY, name     TEXT    NOT NULL,
                type     TEXT    NOT NULL,    balance  REAL    NOT NULL DEFAULT 0,
                currency TEXT    NOT NULL DEFAULT 'MYR'
            );
            CREATE TABLE transactions (
                id          INTEGER PRIMARY KEY,
                date        TEXT    NOT NULL, category    TEXT    NOT NULL,
                description TEXT    NOT NULL, account     TEXT    NOT NULL,
                type        TEXT    NOT NULL, amount      REAL    NOT NULL,
                notes       TEXT
            );
            CREATE TABLE budgets (
                id            INTEGER PRIMARY KEY,
                month         TEXT    NOT NULL, category      TEXT    NOT NULL,
                budget_amount REAL    NOT NULL, spent_amount  REAL    NOT NULL DEFAULT 0
            );
            """
        )
        conn.executemany(
            "INSERT INTO accounts (id, name, type, balance, currency) VALUES (?,?,?,?,?)",
            [(1, "Maybank Savings", "Bank", 12480.55, "MYR"),
             (2, "CIMB Current", "Bank", 3260.00, "MYR"),
             (3, "Touch 'n Go eWallet", "E-Wallet", 184.30, "MYR"),
             (4, "ASB", "Investment", 25100.00, "MYR")],
        )
        conn.executemany(
            "INSERT INTO transactions (date, category, description, account, type, amount, notes)"
            " VALUES (?,?,?,?,?,?,?)",
            [("2026-11-01", "Salary", "Monthly salary", "Maybank Savings", "income", 5500.00, "November payroll"),
             ("2026-11-02", "Rent", "House rent - Puchong", "Maybank Savings", "expense", 1200.00, ""),
             ("2026-11-02", "Utilities", "TNB electric bill", "CIMB Current", "expense", 148.20, ""),
             ("2026-11-03", "Groceries", "Jaya Grocer", "Maybank Savings", "expense", 236.45, "Weekly groceries"),
             ("2026-11-04", "Transport", "Grab ride", "Touch 'n Go eWallet", "expense", 28.50, ""),
             ("2026-11-05", "Food", "GrabFood - lunch", "Touch 'n Go eWallet", "expense", 19.90, ""),
             ("2026-11-06", "Utilities", "Water bill (Air Selangor)", "CIMB Current", "expense", 42.10, ""),
             ("2026-11-08", "Groceries", "99 Speedmart", "Maybank Savings", "expense", 67.35, ""),
             ("2026-11-10", "Internet", "Maxis fibre", "Maybank Savings", "expense", 129.00, ""),
             ("2026-11-12", "Transport", "Petrol - Petronas", "CIMB Current", "expense", 80.00, "Full tank top-up"),
             ("2026-11-15", "Freelance", "Freelance project payment", "Maybank Savings", "income", 800.00, "Logo design"),
             ("2026-11-16", "Food", "Family dinner - IOI Mall Puchong", "Maybank Savings", "expense", 145.00, ""),
             ("2026-11-18", "Shopping", "Shopee order", "Touch 'n Go eWallet", "expense", 89.99, ""),
             ("2026-11-20", "Savings", "Transfer to ASB", "ASB", "expense", 500.00, "Monthly savings"),
             ("2026-11-22", "Health", "Pharmacy - Watsons", "Maybank Savings", "expense", 54.60, ""),
             ("2026-11-25", "Utilities", "Mobile top-up", "Touch 'n Go eWallet", "expense", 30.00, "")],
        )
        conn.executemany(
            "INSERT INTO budgets (month, category, budget_amount, spent_amount) VALUES (?,?,?,?)",
            [("2026-11", "Rent", 1200, 1200), ("2026-11", "Utilities", 350, 220.30),
             ("2026-11", "Groceries", 800, 303.80), ("2026-11", "Food", 400, 164.90),
             ("2026-11", "Transport", 300, 108.50)],
        )
        conn.commit()
    finally:
        conn.close()


# --------------------------------------------------------------------------
# Header/value classification (numeric | date | text)
# --------------------------------------------------------------------------
_DATE_RE = re.compile(r"^\d{4}[-/]\d{1,2}([-/]\d{1,2})?([ T]\d{1,2}:\d{2}.*)?$")
_DATE_US_RE = re.compile(r"^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}$")
_MONEY_WORDS = ("amount", "balance", "price", "cost", "salary", "budget",
                "spent", "total", "revenue", "income", "value", "fee", "charge")


def _try_float(v):
    if isinstance(v, bool):
        raise ValueError("bool")
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    s = re.sub(r"^(RM|MYR|\$|£|€)\s*", "", s, flags=re.I)
    if s.endswith("%"):
        s = s[:-1]
    return float(s)


def _classify(declared_type: str, values: list) -> str:
    """numeric | date | text — from declared type, verified against real values."""
    t = (declared_type or "").upper()
    sample = [v for v in values if v not in (None, "")][:200]
    if not sample:
        return "numeric" if any(h in t for h in NUMERIC_HINTS) else "text"
    if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in sample):
        return "numeric"
    if all(_DATE_RE.match(str(v).strip()) or _DATE_US_RE.match(str(v).strip()) for v in sample):
        return "date"
    try:
        [_try_float(v) for v in sample]
        return "numeric"
    except (ValueError, TypeError):
        pass
    if any(h in t for h in DATE_HINTS):
        return "date"
    return "text"


def _numeric_score(info: dict) -> int:
    """Prefer meaningful measure columns (amount/balance…) over id/PK columns."""
    score, name, declared = 0, info["name"].lower(), (info["type"] or "").upper()
    if info.get("pk"):
        score -= 100
    if name == "id" or name.endswith("_id"):
        score -= 50
    if any(h in declared for h in ("REAL", "FLOA", "DOUB", "DEC")):
        score += 20
    elif "INT" in declared:
        score += 5
    if any(w in name for w in _MONEY_WORDS):
        score += 40
    if info.get("distinct_count", 0) > 10:
        score += 5
    return score


# --------------------------------------------------------------------------
# Auto schema discovery from the (internal) SQLite store
# --------------------------------------------------------------------------
def qident(name: str) -> str:
    return '"' + str(name).replace('"', '""') + '"'


def discover_schema(conn: sqlite3.Connection) -> list[dict]:
    """Read every table and every column header straight from the database."""
    tables = [r["name"] for r in conn.execute(
        "SELECT name FROM sqlite_schema WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"
    ).fetchall()]
    result = []
    for table in tables:
        columns = [{"name": r["name"], "type": r["type"] or "", "notnull": bool(r["notnull"]),
                    "default": r["dflt_value"], "pk": bool(r["pk"])}
                   for r in conn.execute(f"PRAGMA table_info({qident(table)})").fetchall()]
        row_count = conn.execute(f"SELECT COUNT(*) AS c FROM {qident(table)}").fetchone()["c"]
        result.append({"name": table, "row_count": row_count, "columns": columns})
    return result


def _valid_table(conn: sqlite3.Connection, table: str) -> bool:
    return conn.execute("SELECT 1 FROM sqlite_schema WHERE type='table' AND name=?",
                        (table,)).fetchone() is not None


def table_stats(conn: sqlite3.Connection, table: str, columns: list[dict]) -> dict:
    out_columns = []
    total = conn.execute(f"SELECT COUNT(*) AS c FROM {qident(table)}").fetchone()["c"]
    for col in columns:
        name, ident = col["name"], qident(col["name"])
        sample = [r[0] for r in conn.execute(
            f"SELECT {ident} FROM {qident(table)} WHERE {ident} IS NOT NULL LIMIT 200").fetchall()]
        kind = _classify(col["type"], sample)
        row = conn.execute(
            f"SELECT COUNT({ident}) AS n, COUNT(DISTINCT {ident}) AS d,"
            f" MIN({ident}) AS mn, MAX({ident}) AS mx FROM {qident(table)}").fetchone()
        info = {**col, "kind": kind, "count": row["n"], "null_count": total - row["n"],
                "distinct_count": row["d"], "min": row["mn"], "max": row["mx"]}
        if kind == "numeric" and row["n"]:
            agg = conn.execute(f"SELECT SUM(CAST({ident} AS REAL)) AS s, AVG(CAST({ident} AS REAL)) AS a"
                               f" FROM {qident(table)}").fetchone()
            info["sum"], info["avg"] = agg["s"], agg["a"]
        if kind in ("text", "date"):
            info["top_values"] = [{"value": str(r["v"]), "count": r["c"]} for r in conn.execute(
                f"SELECT {ident} AS v, COUNT(*) AS c FROM {qident(table)}"
                f" WHERE {ident} IS NOT NULL GROUP BY {ident} ORDER BY c DESC LIMIT 8").fetchall()]
        out_columns.append(info)

    numeric_cols = [c for c in out_columns if c["kind"] == "numeric" and c["count"] > 0]
    numeric_col = max(numeric_cols, key=_numeric_score)["name"] if numeric_cols else None
    date_cols = [c for c in out_columns if c["kind"] == "date"]
    date_col = date_cols[0]["name"] if date_cols else None

    series = []
    if date_col and numeric_col:
        series = [{"label": str(r["label"]), "value": r["value"] or 0} for r in conn.execute(
            f"SELECT {qident(date_col)} AS label, SUM(CAST({qident(numeric_col)} AS REAL)) AS value"
            f" FROM {qident(table)} GROUP BY {qident(date_col)} ORDER BY {qident(date_col)}").fetchall()]
    return {"table": table, "row_count": total, "columns": out_columns,
            "numeric_column": numeric_col, "date_column": date_col, "series": series}


def table_rows(conn, table, columns, limit=100, offset=0, query=""):
    headers = [c["name"] for c in columns]
    where, params = "", []
    if query:
        where = " WHERE " + " OR ".join(f"CAST({qident(h)} AS TEXT) LIKE ?" for h in headers)
        params = [f"%{query}%"] * len(headers)
    total = conn.execute(f"SELECT COUNT(*) AS c FROM {qident(table)}{where}", params).fetchone()["c"]
    rows = conn.execute(f"SELECT * FROM {qident(table)}{where} ORDER BY rowid LIMIT ? OFFSET ?",
                        [*params, max(0, limit), max(0, offset)]).fetchall()
    return {"table": table, "headers": headers,
            "rows": [[r[h] for h in headers] for r in rows],
            "total": total, "limit": limit, "offset": offset}


# --------------------------------------------------------------------------
# Excel (.xlsx) parser — pure stdlib (zip + XML)
# --------------------------------------------------------------------------
_XML_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_XML_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_XML_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
_EXCEL_DATE_FMTS = set(range(14, 23)) | set(range(27, 37)) | {45, 46, 47, 50, 57}


def _col_index(ref: str) -> int:
    m = re.match(r"^([A-Z]+)", ref or "")
    idx = 0
    for ch in (m.group(1) if m else ""):
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


def _serial_to_str(serial: float) -> str:
    dt = datetime(1899, 12, 30) + timedelta(days=float(serial))
    return dt.date().isoformat() if dt.hour == dt.minute == dt.second == 0 else dt.strftime("%Y-%m-%d %H:%M:%S")


def _xlsx_date_styles(zf: zipfile.ZipFile) -> set:
    if "xl/styles.xml" not in zf.namelist():
        return set()
    try:
        root = ET.fromstring(zf.read("xl/styles.xml"))
    except ET.ParseError:
        return set()
    fmts = {}
    nf = root.find(f"{{{_XML_MAIN}}}numFmts")
    if nf is not None:
        for el in nf:
            fmts[int(el.get("numFmtId", -1))] = (el.get("formatCode") or "").lower()
    date_styles = set()
    xfs = root.find(f"{{{_XML_MAIN}}}cellXfs")
    if xfs is not None:
        for idx, xf in enumerate(xfs):
            fid = int(xf.get("numFmtId", 0))
            code = fmts.get(fid, "")
            if fid in _EXCEL_DATE_FMTS or any(tok in code for tok in ("yyyy", "dd", "hh", "-mm-", ":mm", "yy-")):
                date_styles.add(idx)
    return date_styles


def parse_xlsx_bytes(data: bytes) -> list[tuple[str, list, list]]:
    """Return [(sheet_name, headers, rows), ...]. First header row of each
    sheet becomes the headers; values are numbers/strings/ISO dates.
    Formula cells use their last calculated (cached) value."""
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as exc:
        raise SourceError(f"That file is not a valid Excel (.xlsx) workbook: {exc}") from exc
    names = set(zf.namelist())
    shared = []
    if "xl/sharedStrings.xml" in names:
        root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
        for si in root.findall(f"{{{_XML_MAIN}}}si"):
            shared.append("".join(t.text or "" for t in si.iter(f"{{{_XML_MAIN}}}t")))
    date_styles = _xlsx_date_styles(zf)

    rels = {}
    if "xl/_rels/workbook.xml.rels" in names:
        for rel in ET.fromstring(zf.read("xl/_rels/workbook.xml.rels")):
            rels[rel.get("Id")] = rel.get("Target") or ""
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    sheets_el = wb.find(f"{{{_XML_MAIN}}}sheets")

    datasets = []
    for sheet in (sheets_el or []):
        sheet_name = sheet.get("name") or "Sheet"
        target = rels.get(sheet.get(f"{{{_XML_R}}}id"), "")
        path = target.lstrip("/")
        if path and not path.startswith("xl/") and not path.startswith("worksheets/"):
            path = "xl/" + path
        elif path.startswith("worksheets/"):
            path = "xl/" + path
        if path not in names:
            continue
        root = ET.fromstring(zf.read(path))
        grid: dict[int, dict[int, object]] = {}
        for row_el in root.iter(f"{{{_XML_MAIN}}}row"):
            r_idx = int(row_el.get("r", 0)) - 1
            cells = {}
            for c in row_el.findall(f"{{{_XML_MAIN}}}c"):
                col = _col_index(c.get("r", ""))
                ctype = c.get("t", "")
                v_el = c.find(f"{{{_XML_MAIN}}}v")
                is_el = c.find(f"{{{_XML_MAIN}}}is")
                raw = v_el.text if v_el is not None else None
                try:
                    is_date = int(c.get("s", -1)) in date_styles
                except ValueError:
                    is_date = False
                if ctype == "s" and raw is not None:
                    val = shared[int(raw)] if int(raw) < len(shared) else ""
                elif ctype == "inlineStr" and is_el is not None:
                    val = "".join(t.text or "" for t in is_el.iter(f"{{{_XML_MAIN}}}t"))
                elif ctype == "b":
                    val = raw == "1"
                elif ctype in ("str", "e"):
                    val = raw
                elif raw is None:
                    val = None  # formula cell never calculated/saved
                elif is_date:
                    val = _serial_to_str(float(raw))
                elif re.fullmatch(r"-?\d+", raw.strip()):
                    val = int(raw)
                else:
                    try:
                        val = float(raw)
                    except ValueError:
                        val = raw
                cells[col] = val
            if cells:
                grid[r_idx] = cells
        if not grid:
            continue
        nonempty = {r: c for r, c in grid.items() if any(v not in (None, "") for v in c.values())}
        if not nonempty:
            continue
        # Header row: first row with >= 2 filled cells (skips title rows), else first filled row
        header_row = next((r for r in sorted(nonempty) if sum(v not in (None, "") for v in nonempty[r].values()) >= 2),
                          min(nonempty))
        width = max(max(c) + 1 for c in nonempty.values())
        headers = [str(nonempty[header_row].get(i, "")).strip() for i in range(width)]
        rows = []
        for r in sorted(nonempty):
            if r <= header_row:
                continue
            row = [nonempty[r].get(i) for i in range(width)]
            if any(v not in (None, "") for v in row):
                rows.append(row)
        datasets.append((sheet_name, headers, rows))
    return datasets


def parse_csv_bytes(data: bytes, fallback_name: str = "sheet") -> list[tuple[str, list, list]]:
    text = data.decode("utf-8-sig", errors="replace")
    rows_all = [r for r in csv.reader(io.StringIO(text)) if any(c.strip() for c in r)]
    if not rows_all:
        return []
    headers = [h.strip() for h in rows_all[0]]
    width = len(headers)
    rows = [(r + [""] * width)[:width] for r in rows_all[1:]]
    return [(fallback_name, headers, rows)]


def load_file_datasets(path: Path) -> list[tuple[str, list, list]]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return parse_csv_bytes(path.read_bytes(), path.stem)
    if suffix in (".xlsx", ".xlsm"):
        return parse_xlsx_bytes(path.read_bytes())
    if suffix == ".xls":
        raise SourceError("Legacy .xls files are not supported — in Excel/Google Sheets "
                          "use File → Download / Save As → .xlsx (or .csv), then upload that file.")
    raise SourceError(f"Unsupported file type '{path.suffix}'. Use .xlsx, .xlsm or .csv.")


# --------------------------------------------------------------------------
# Google Sheets — fetch via the sheet's export link (no API key needed)
# --------------------------------------------------------------------------
_PRIVATE_MSG = ("This Google Sheet could not be read. Make sure it is shared as "
                "'Anyone with the link can view' (Share button → General access), "
                "or download it as .xlsx (File → Download → Microsoft Excel) and "
                "upload the file instead.")


def parse_google_sheet_url(url: str) -> tuple[str, int, bool]:
    """Return (spreadsheet_id, gid, is_published)."""
    url = (url or "").strip()
    if re.fullmatch(r"[A-Za-z0-9_-]{20,}", url):  # bare spreadsheet ID pasted
        return url, 0, False
    m = re.search(r"/spreadsheets/d/(e/)?([^/\s?#]+)", url)
    if not m:
        raise SourceError("That doesn't look like a Google Sheet link. Paste the full URL "
                          "from the browser address bar, e.g. "
                          "https://docs.google.com/spreadsheets/d/<id>/edit...")
    gid_m = re.search(r"[?#&]gid=(\d+)", url)
    return m.group(2), int(gid_m.group(1)) if gid_m else 0, bool(m.group(1))


def _fetch_bytes(url: str, timeout: int = 20) -> bytes:
    req = Request(url, headers={"User-Agent": "Mozilla/5.0 FinanceDashboard/1.0"})
    try:
        with urlopen(req, timeout=timeout) as resp:
            return resp.read()
    except HTTPError as exc:
        raise SourceError(f"Google Sheets fetch failed (HTTP {exc.code}). {_PRIVATE_MSG}", 502) from exc
    except (URLError, TimeoutError, OSError) as exc:
        raise SourceError(f"Could not reach Google Sheets ({exc}). Check your internet "
                          f"connection, or download the sheet as .xlsx and upload it.", 502) from exc


def _looks_html(data: bytes) -> bool:
    head = data[:512].lower()
    return b"<!doctype" in head or b"<html" in head


def fetch_google_datasets(url: str) -> list[tuple[str, list, list]]:
    sheet_id, gid, published = parse_google_sheet_url(url)
    if published:  # published-to-web sheets only export single-sheet CSV/PDF
        export = (f"https://docs.google.com/spreadsheets/d/e/{sheet_id}/pub"
                  f"?gid={gid}&single=true&output=csv")
        data = _fetch_bytes(export)
        if _looks_html(data):
            raise SourceError(_PRIVATE_MSG, 502)
        return parse_csv_bytes(data, f"sheet_{gid}")
    # Whole workbook as .xlsx first — preserves every sheet/tab name
    export_xlsx = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx&gid={gid}"
    data = _fetch_bytes(export_xlsx)
    if _looks_html(data):
        raise SourceError(_PRIVATE_MSG, 502)
    if data[:2] == b"PK":
        datasets = parse_xlsx_bytes(data)
        if datasets:
            return datasets
    # Fall back to CSV export of the requested tab
    export_csv = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"
    data = _fetch_bytes(export_csv)
    if _looks_html(data):
        raise SourceError(_PRIVATE_MSG, 502)
    return parse_csv_bytes(data, f"sheet_{gid}")


# --------------------------------------------------------------------------
# Sync Excel / CSV / Google datasets into the internal SQLite cache
# --------------------------------------------------------------------------
def _safe_table_name(raw: str, fallback: str, taken: set) -> str:
    name = re.sub(r"[\\/:*?\[\]]", "_", str(raw or "").strip()).strip() or fallback
    if name.lower().startswith("sqlite_"):
        name = "source_" + name
    base, n = name, 2
    while name.lower() in taken:
        name = f"{base}_{n}"
        n += 1
    taken.add(name.lower())
    return name


def _safe_headers(raw_headers: list) -> list[str]:
    seen, out = {}, []
    for i, h in enumerate(raw_headers):
        name = re.sub(r"\s+", " ", str(h or "").strip()) or f"column_{i + 1}"
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 1
        out.append(name)
    return out


def _convert_value(v, kind: str):
    if v is None or (isinstance(v, str) and v.strip() == ""):
        return None
    if kind == "numeric":
        try:
            return _try_float(v)
        except (ValueError, TypeError):
            return None
    if isinstance(v, bool):
        return str(v)
    return v if isinstance(v, (int, float)) else str(v).strip()


def sync_datasets(datasets: list[tuple[str, list, list]]) -> list[dict]:
    datasets = [(n, h, r) for n, h, r in datasets if h and any(str(x).strip() for x in h)]
    if not datasets:
        raise SourceError("No data found — the first row of the sheet/file should contain "
                          "the headers (column names).")
    SYNCED_DB.parent.mkdir(parents=True, exist_ok=True)
    conn = connect(SYNCED_DB)
    try:
        existing = [r[0] for r in conn.execute(
            "SELECT name FROM sqlite_schema WHERE type='table' AND name NOT LIKE 'sqlite_%'").fetchall()]
        for t in existing:
            conn.execute(f"DROP TABLE IF EXISTS {qident(t)}")
        taken: set = set()
        for idx, (sheet_name, raw_headers, rows) in enumerate(datasets):
            table = _safe_table_name(sheet_name, f"sheet_{idx + 1}", taken)
            headers = _safe_headers(raw_headers)
            width = len(headers)
            norm_rows = [(list(r) + [None] * width)[:width] for r in rows]
            kinds = [_classify("", [r[i] for r in norm_rows]) for i in range(width)]
            decls = ", ".join(f"{qident(h)} {'REAL' if k == 'numeric' else 'TEXT'}"
                              for h, k in zip(headers, kinds))
            conn.execute(f"CREATE TABLE {qident(table)} ({decls})")
            converted = [[_convert_value(v, kinds[i]) for i, v in enumerate(row)] for row in norm_rows]
            conn.executemany(
                f"INSERT INTO {qident(table)} VALUES ({', '.join('?' * width)})", converted)
        conn.commit()
        schema = discover_schema(conn)
    finally:
        conn.close()
    SOURCE["last_synced"] = datetime.now().isoformat(timespec="seconds")
    _save_source_state()
    return schema


def sync_current_source() -> list[dict]:
    """(Re)read the current source. Returns its schema."""
    with _LOCK:
        if SOURCE["type"] == "sqlite":
            p = Path(SOURCE.get("path") or SQLITE_PATH)
            ensure_sample_db(p)
            SOURCE["last_synced"] = datetime.now().isoformat(timespec="seconds")
            with connect(p) as conn:
                return discover_schema(conn)
        if SOURCE["type"] == "file":
            p = Path(SOURCE["path"])
            if not p.is_file():
                raise SourceError(f"File not found: {p}", 404)
            schema = sync_datasets(load_file_datasets(p))
            SOURCE["_mtime"] = p.stat().st_mtime
            return schema
        if SOURCE["type"] == "google":
            return sync_datasets(fetch_google_datasets(SOURCE["url"]))
        raise SourceError(f"Unknown source type: {SOURCE['type']}")


def maybe_resync_file() -> None:
    """Excel/CSV files on disk: re-sync automatically when the file changes."""
    if SOURCE["type"] != "file":
        return
    p = Path(SOURCE["path"])
    if p.is_file() and p.stat().st_mtime != SOURCE.get("_mtime"):
        sync_current_source()


def set_file_source(path: Path) -> list[dict]:
    with _LOCK:
        prev = dict(SOURCE)
        SOURCE.update(type="file", label=_file_label(path), path=str(path), url=None, _mtime=None)
        try:
            return sync_current_source()
        except Exception:
            SOURCE.update(prev)
            raise


def set_google_source(url: str) -> list[dict]:
    parse_google_sheet_url(url)  # validate before touching state
    with _LOCK:
        prev = dict(SOURCE)
        SOURCE.update(type="google", label="Google Sheet", path=None, url=url.strip(), _mtime=None)
        try:
            return sync_current_source()
        except Exception:
            SOURCE.update(prev)  # keep the previous working source
            raise


def set_sample_source() -> list[dict]:
    with _LOCK:
        SOURCE.update(type="sqlite", label="SQLite database", path=str(SQLITE_PATH), url=None, _mtime=None)
        schema = sync_current_source()
        _save_source_state()
        return schema


def schema_payload() -> dict:
    maybe_resync_file()
    with connect() as conn:
        schema = discover_schema(conn)
    return {"database": effective_db_path().name, "source": public_source(), "tables": schema}


_resolve_initial_source()


# --------------------------------------------------------------------------
# HTTP server
# --------------------------------------------------------------------------
CONTENT_TYPES = {".html": "text/html; charset=utf-8", ".css": "text/css",
                 ".js": "text/javascript; charset=utf-8"}


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def _send(self, code, body, ctype="application/json"):
        data = body if isinstance(body, bytes) else json.dumps(body, default=str).encode()
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _read_json(self) -> dict:
        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0:
            return {}
        try:
            return json.loads(self.rfile.read(length).decode("utf-8"))
        except (ValueError, UnicodeDecodeError):
            raise SourceError("Request body must be valid JSON.")

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path.rstrip("/") or "/"
        qs = parse_qs(parsed.query)
        try:
            if path == "/api/health":
                return self._send(200, {"ok": True, "source": public_source(),
                                        "database": str(effective_db_path())})
            if path == "/api/schema":
                return self._send(200, schema_payload())
            if path in ("/api/table", "/api/stats"):
                table = (qs.get("name") or [""])[0]
                maybe_resync_file()
                with connect() as conn:
                    if not table or not _valid_table(conn, table):
                        return self._send(404, {"error": f"Unknown table: {table!r}"})
                    columns = {t["name"]: t for t in discover_schema(conn)}[table]["columns"]
                    if path == "/api/stats":
                        return self._send(200, table_stats(conn, table, columns))
                    return self._send(200, table_rows(
                        conn, table, columns,
                        limit=int((qs.get("limit") or ["100"])[0]),
                        offset=int((qs.get("offset") or ["0"])[0]),
                        query=(qs.get("q") or [""])[0]))
        except SourceError as exc:
            return self._send(exc.status, {"error": str(exc)})
        except (sqlite3.Error, ValueError) as exc:
            return self._send(500, {"error": str(exc)})

        rel = "index.html" if path == "/" else path.lstrip("/")
        file = (STATIC_DIR / rel).resolve()
        if file.is_file() and STATIC_DIR.resolve() in file.parents:
            return self._send(200, file.read_bytes(), CONTENT_TYPES.get(file.suffix, "application/octet-stream"))
        return self._send(404, {"error": "Not found"})

    def do_POST(self):
        path = urlparse(self.path).path.rstrip("/") or "/"
        try:
            if path == "/api/refresh":
                sync_current_source()
                return self._send(200, schema_payload())
            if path == "/api/source/google":
                url = str(self._read_json().get("url") or "")
                set_google_source(url)
                return self._send(200, schema_payload())
            if path == "/api/source/sample":
                set_sample_source()
                return self._send(200, schema_payload())
            if path == "/api/upload":
                body = self._read_json()
                filename = Path(str(body.get("filename") or "")).name
                if Path(filename).suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
                    raise SourceError("Please upload an .xlsx, .xlsm or .csv file.")
                try:
                    data = base64.b64decode(body.get("content_base64") or "", validate=True)
                except ValueError:
                    raise SourceError("Uploaded file data is invalid.")
                if not data:
                    raise SourceError("Uploaded file is empty.")
                if len(data) > MAX_UPLOAD_BYTES:
                    raise SourceError("File is too large (max 25 MB).")
                UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
                dest = UPLOAD_DIR / filename
                dest.write_bytes(data)
                set_file_source(dest)
                return self._send(200, schema_payload())
        except SourceError as exc:
            return self._send(exc.status, {"error": str(exc)})
        except (sqlite3.Error, ValueError, OSError) as exc:
            return self._send(500, {"error": str(exc)})
        return self._send(404, {"error": "Not found"})


def main():
    ap = argparse.ArgumentParser(description="Auto-header finance dashboard (SQLite / Excel / CSV / Google Sheets)")
    ap.add_argument("--port", type=int, default=int(os.environ.get("PORT", "8000")))
    ap.add_argument("--host", default="0.0.0.0")
    args = ap.parse_args()

    print(f"Source   : {SOURCE['label']} — {SOURCE.get('url') or SOURCE.get('path')}")
    try:
        schema = sync_current_source()
        for t in schema:
            print(f"  {'sheet/table'} {t['name']!r} ({t['row_count']} rows) headers: "
                  + ", ".join(c["name"] for c in t["columns"]))
    except Exception as exc:  # keep serving so the UI can show the error / fix the source
        print(f"  WARNING: could not load source yet ({exc})")
    print(f"Dashboard: http://{args.host}:{args.port}/  (Ctrl+C to stop)")
    ThreadingHTTPServer((args.host, args.port), Handler).serve_forever()


if __name__ == "__main__":
    main()
