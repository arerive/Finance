#!/usr/bin/env python3
"""Localhost server for the Finance Database System (the site in docs/).

Serves the static dashboard, transactions and suppliers pages, and
exposes a tiny JSON API so the UI reads and writes *real* data:

    GET  /                      -> index.html
    GET  /api/meta              -> {"linked": name|null, "sheets": [...]}
    GET  /api/procurement[?sheet=NAME] -> records of that sheet (JSON array)
    POST /api/procurement[?sheet=NAME] -> replace records of that sheet

LINKED DATABASE FILE (two-way Excel/CSV sync):
Copy your existing Excel database to docs/data/database.xlsx
(or a .csv to docs/data/database.csv) — any other .xlsx/.csv file
dropped into docs/data is also picked up automatically, in sorted
order (database.* first), skipping files without recognizable
headers — and the dashboard loads from it on open, no import
click needed. Add/Edit inside the dashboard saves straight back into that
same file (headers, column order, extra columns and any title
rows are preserved). If the workbook has several sheets (e.g. one
tab per year), the dashboard shows a tab per sheet and edits save
to the selected sheet — other sheets are left untouched. Without
a linked file, records are stored in docs/data/procurement.json
as before. Set env FINANCE_DB_FILE to a full path to link a file
stored elsewhere.

Run:  python server.py        (from this docs folder)
Then open http://localhost:8000/
Set PORT to change the port. Binds 127.0.0.1 by default (this PC only);
set HOST=0.0.0.0 to also reach it from your local network.
Python 3 standard library only — nothing to install.
"""

import csv
import datetime
import io
import json
import os
import re
import socket
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

ROOT = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(ROOT, "data")
# Shown by /api/meta so it's obvious which server code is live: if this
# tag is missing/stale in the browser, an old server process is still
# holding port 8000 and must be restarted (stop-site, then the launcher).
SERVER_BUILD = "2026-12-31-r15-phoneaccess"
DATA_FILE = os.path.join(DATA_DIR, "procurement.json")
HOST = os.environ.get("HOST", "127.0.0.1")
PORT = int(os.environ.get("PORT", "8000"))
MAX_BODY_BYTES = 10 * 1024 * 1024

_CONTENT_TYPES = {
    ".html": "text/html; charset=utf-8",
    ".js": "application/javascript; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".json": "application/json; charset=utf-8",
    ".csv": "text/csv; charset=utf-8",
    ".svg": "image/svg+xml",
}

# ---------------------------------------------------------------------------
# Linked database file (Excel .xlsx / .csv) — standard library only.
# The alias table mirrors HEADER_ALIASES in index.html; keep them in sync.
# ---------------------------------------------------------------------------

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

HEADER_ALIASES = {
    'id': 'id', 'no': 'id', 'recordid': 'id', 'recordno': 'id', 'entryno': 'id',
    'date': 'date', 'entrydate': 'date', 'transactiondate': 'date', 'txndate': 'date', 'postingdate': 'date', 'invoicedate': 'date', 'dateddmmyyyy': 'date', 'tarikh': 'date', 'tarikhbayaran': 'date',
    'supplier': 'supplier', 'suppliername': 'supplier', 'vendor': 'supplier', 'vendorname': 'supplier', 'payee': 'supplier', 'pembekal': 'supplier', 'namapembekal': 'supplier', 'companyname': 'supplier', 'syarikat': 'supplier', 'namasyarikat': 'supplier',
    'item': 'item', 'descriptionitem': 'item', 'itemdescription': 'item', 'description': 'item', 'items': 'item', 'itemname': 'item', 'productname': 'item', 'product': 'item', 'particulars': 'item', 'perihal': 'item', 'keterangan': 'item', 'butiran': 'item',
    'amount': 'amount', 'amountrm': 'amount', 'total': 'amount', 'totalrm': 'amount', 'totalamountrm': 'amount', 'totalamount': 'amount', 'amountdue': 'amount', 'netamount': 'amount', 'grandtotal': 'amount', 'amaun': 'amount', 'amaunrm': 'amount', 'jumlahrm': 'amount', 'jumlahbayaran': 'amount',
    'department': 'department', 'dept': 'department', 'departmentname': 'department', 'division': 'department', 'jabatan': 'department', 'bahagian': 'department',
    'accountcode': 'accountCode', 'acccode': 'accountCode', 'accountno': 'accountCode', 'accountnumber': 'accountCode', 'glcode': 'accountCode', 'kodakaun': 'accountCode', 'account': 'accountCode',
    'code': 'accountCode', 'accno': 'accountCode', 'coa': 'accountCode', 'accountid': 'accountCode', 'accountref': 'accountCode', 'acc': 'accountCode', 'ac': 'accountCode', 'acno': 'accountCode', 'acnumber': 'accountCode', 'akaun': 'accountCode', 'noakaun': 'accountCode', 'glaccount': 'accountCode',
    'submittopayment': 'submitToPayment', 'submitpayment': 'submitToPayment', 'submitteddate': 'submitToPayment', 'submitdate': 'submitToPayment',
    'deliverydate': 'deliveryDate', 'lastdeliverydate': 'deliveryDate', 'lastdelivery': 'deliveryDate', 'deliverdate': 'deliveryDate', 'receivedate': 'deliveryDate', 'receiveddate': 'deliveryDate', 'delivery': 'deliveryDate', 'tarikhserahan': 'deliveryDate', 'tarikhpenghantaran': 'deliveryDate', 'tarikhterima': 'deliveryDate',
    'po': 'po', 'ponumber': 'po', 'pono': 'po', 'nopo': 'po', 'purchaseorder': 'po', 'purchaseorderno': 'po', 'purchaseordernumber': 'po', 'ordeno': 'po',
    'voucher': 'voucher', 'vouchernumber': 'voucher', 'voucherno': 'voucher', 'voucherref': 'voucher', 'pvno': 'voucher', 'pv': 'voucher', 'nobaucer': 'voucher', 'baucer': 'voucher',
}


_DISCOVERY_CACHE = {}


def _data_file_candidates():
    """Excel/CSV files in docs/data that could autoload, best first."""
    try:
        names = os.listdir(DATA_DIR)
    except OSError:
        return []
    out = []
    for name in names:
        if name.startswith(('.', '~$')):
            continue  # hidden files and Excel lock/temp files
        low = name.lower()
        if low.endswith(('.xlsx', '.xlsm')):
            kind = 'xlsx'
        elif low.endswith('.csv'):
            kind = 'csv'
        else:
            continue
        p = os.path.join(DATA_DIR, name)
        if os.path.isfile(p):
            out.append((p, kind, name))

    def prio(item):
        # database.* first (original behaviour), then workbooks, then CSVs
        if item[2].lower().startswith('database.'):
            rank = 0
        elif item[1] == 'xlsx':
            rank = 1
        else:
            rank = 2
        return (rank, item[2].lower())

    out.sort(key=prio)
    return out


def _discover_linked_file():
    """Autoload fallback: the first usable Excel/CSV in docs/data.

    database.* names are always accepted (their errors surface via the
    existing warning/toast paths). Any other candidate must actually
    parse to records with recognizable headers on some sheet, so a
    stray export dropped in the folder cannot shadow the real data.
    The choice is cached by file name+size+mtime, so this stays cheap
    on every /api/meta request and picks up a replaced file at once.
    """
    candidates = _data_file_candidates()
    if not candidates:
        return None, None, None
    try:
        sig = tuple((name, os.stat(path).st_size, os.stat(path).st_mtime_ns)
                    for path, _, name in candidates)
    except OSError:
        sig = None
    hit = _DISCOVERY_CACHE.get('entry')
    if sig is not None and hit and hit[0] == sig:
        return hit[1]
    chosen = (None, None, None)
    for path, kind, name in candidates:
        if name.lower().startswith('database.'):
            chosen = (path, kind, name)
            break
        try:
            if kind == 'xlsx':
                ok = False
                for sheet_name, _part in xlsx_sheet_map(path):
                    try:
                        rows_to_records(read_xlsx_rows(path, sheet_name))
                        ok = True
                        break
                    except Exception:
                        continue
                if not ok:
                    continue
            else:
                rows_to_records(read_csv_rows(path))
        except Exception:
            continue
        chosen = (path, kind, name)
        break
    if sig is not None:
        _DISCOVERY_CACHE['entry'] = (sig, chosen)
    return chosen


def linked_file():
    """Return (path, kind, display_name) of the linked DB file, or Nones.

    Order: FINANCE_DB_FILE env, database.xlsx/.xlsm/.csv in docs/data,
    database.* in the docs folder itself, then autoload discovery of
    any other usable .xlsx/.csv dropped into docs/data.
    """
    env = os.environ.get('FINANCE_DB_FILE')
    if env and os.path.isfile(env):
        low = env.lower()
        if low.endswith('.xls') and not low.endswith('.xlsx'):
            return None, None, None  # legacy format — linked_warning() explains
        kind = 'xlsx' if low.endswith(('.xlsx', '.xlsm')) else 'csv'
        return env, kind, os.path.basename(env)
    for name, kind in (('database.xlsx', 'xlsx'), ('database.xlsm', 'xlsx'), ('database.csv', 'csv')):
        p = os.path.join(DATA_DIR, name)
        if os.path.isfile(p):
            return p, kind, name
    for name, kind in (('database.xlsx', 'xlsx'), ('database.xlsm', 'xlsx'), ('database.csv', 'csv')):
        p = os.path.join(ROOT, name)
        if os.path.isfile(p):
            return p, kind, name
    return _discover_linked_file()


def linked_warning():
    """Human-readable reason no linked file is usable, or None."""
    env = os.environ.get('FINANCE_DB_FILE')
    if env:
        if not os.path.isfile(env):
            return ('FINANCE_DB_FILE is set to "%s" but that file does not exist. '
                    'Fix the path or remove the variable.') % env
        if env.lower().endswith('.xls') and not env.lower().endswith('.xlsx'):
            return ('"%s" is the old .xls format, which cannot be read. In Excel use '
                    'File > Save As > Excel Workbook (.xlsx), then link the .xlsx file.'
                    ) % os.path.basename(env)
        return None
    if os.path.isfile(os.path.join(DATA_DIR, 'database.xls')):
        return ('Found database.xls in docs/data, but the old .xls format cannot be read. '
                'In Excel use File > Save As > Excel Workbook (.xlsx), then replace it '
                'with database.xlsx.')
    return None


def linked_sheet_names():
    """Sheet/tab names of the linked workbook ([] for csv / no file)."""
    path, kind, _ = linked_file()
    if not path or kind != 'xlsx':
        return []
    try:
        return [name for name, _ in xlsx_sheet_map(path)]
    except Exception:
        return []


_COUNTS_CACHE = {}


def linked_default_sheet():
    """(sheets, default_sheet) for the linked workbook.

    default_sheet is where a fresh visitor should land. Sheets are
    scored by how much they look like transaction data (filled
    supplier/item/PO/amount/ISO-date cells over non-summary rows),
    so a Summary/Cover sheet that merely comes first no longer wins
    over the real data sheet. The current-year-named sheet still
    wins when it exists and is comparably data-like (>= half the
    best score), preserving the year-tab behaviour. Counts/scores
    are cached by file size+mtime so /api/meta stays cheap.
    ([], None) for csv / no linked file."""
    path, kind, _ = linked_file()
    if not path or kind != 'xlsx':
        return [], None
    try:
        st = os.stat(path)
        key = (path, st.st_size, st.st_mtime_ns)
    except OSError:
        return linked_sheet_names(), None
    hit = _COUNTS_CACHE.get('entry')
    if hit and hit[0] == key:
        return hit[1], hit[2]
    sheets = linked_sheet_names()
    counts = {}
    scores = {}
    for name in sheets:
        try:
            _, _, _, records, _, _ = read_linked(name)
        except Exception:
            counts[name] = 0
            scores[name] = 0
            continue
        data_recs = [r for r in records if not r.get('isSummary')]
        counts[name] = len(data_recs)
        filled = 0
        for r in data_recs:
            if str(r.get('supplier') or '').strip():
                filled += 1
            if str(r.get('item') or '').strip():
                filled += 1
            if str(r.get('po') or '').strip():
                filled += 1
            try:
                if float(r.get('amount') or 0) != 0:
                    filled += 1
            except (TypeError, ValueError):
                pass
            if re.match(r'^\d{4}-\d{2}-\d{2}$', str(r.get('date') or '')):
                filled += 1
        scores[name] = filled
    current = str(datetime.date.today().year)
    by_current = next((s for s in sheets if current in s), None)
    # Most transaction-looking sheet: most filled signal, then most
    # records, then earliest in workbook order.
    best, best_key = None, None
    for idx, s in enumerate(sheets):
        if counts.get(s, 0) <= 0:
            continue
        cand = (scores.get(s, 0), counts[s], -idx)
        if best_key is None or cand > best_key:
            best, best_key = s, cand
    if by_current and counts.get(by_current, 0) > 0:
        if best is None or best == by_current or scores.get(by_current, 0) * 2 >= scores.get(best, 0):
            default = by_current
        else:
            default = best
    elif best is not None:
        default = best
    else:
        default = by_current or (sheets[0] if sheets else None)
    _COUNTS_CACHE['entry'] = (key, sheets, default)
    return sheets, default


def norm_header(h):
    return re.sub(r'[^a-z0-9]', '', str(h or '').lower())


def parse_amount(v):
    if isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r'[^0-9.\-]', '', str(v or ''))
    try:
        return float(s)
    except ValueError:
        return 0.0


def to_iso_date(v):
    """Excel serial, ISO date, or dd/mm/yyyy (day-first) -> yyyy-mm-dd."""
    if v is None or v == '':
        return ''
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        d = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=float(v))
        return d.strftime('%Y-%m-%d')
    s = str(v).strip()
    m = re.match(r'^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})', s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.match(r'^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$', re.sub(r'\s+', '', s))
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        day, month = a, b
        if a <= 12 and b > 12:
            month, day = a, b
        return f"{y:04d}-{month:02d}-{day:02d}"
    return s


def _col_index(letters):
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


def xlsx_sheet_map(path):
    """[(sheet_name, part_path)] in workbook order."""
    ns = {'m': MAIN_NS}
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        if 'xl/workbook.xml' not in names:
            return [('Sheet1', 'xl/worksheets/sheet1.xml')]
        wb = ET.fromstring(z.read('xl/workbook.xml'))
        rels = {}
        if 'xl/_rels/workbook.xml.rels' in names:
            rels_root = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
            rels = {rel.get('Id'): rel.get('Target') for rel in rels_root}
        sheets = []
        for i, sheet_el in enumerate(wb.findall('.//m:sheet', ns), start=1):
            name = sheet_el.get('name') or f'Sheet{i}'
            target = (rels.get(sheet_el.get(f'{{{REL_NS}}}id') or '') or '').lstrip('/')
            part = target if target.startswith('xl/') else 'xl/' + target if target else f'xl/worksheets/sheet{i}.xml'
            sheets.append((name, part))
        return sheets or [('Sheet1', 'xl/worksheets/sheet1.xml')]


def _resolve_sheet(sheets, sheet_name):
    """(name, part) for sheet_name if present, else the first sheet."""
    if sheet_name:
        for n, p in sheets:
            if n == sheet_name:
                return n, p
    return sheets[0] if sheets else (None, None)


def read_xlsx_rows(path, sheet_name=None):
    ns = {'m': MAIN_NS}
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        shared = []
        if 'xl/sharedStrings.xml' in names:
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            for si in root.findall('m:si', ns):
                shared.append(''.join(t.text or '' for t in si.iter(f'{{{MAIN_NS}}}t')))
        _, sheet_path = _resolve_sheet(xlsx_sheet_map(path), sheet_name)
        if not sheet_path or sheet_path not in names:
            raise ValueError('Sheet not found inside the workbook')
        root = ET.fromstring(z.read(sheet_path))
        rows = []
        for row_el in root.iter(f'{{{MAIN_NS}}}row'):
            arr = []
            for c in row_el.findall('m:c', ns):
                ref = c.get('r', '')
                m = re.match(r'[A-Za-z]+', ref)
                col = _col_index(m.group(0)) if m else len(arr)
                t = c.get('t', 'n')
                if t == 'inlineStr':
                    val = ''.join(x.text or '' for x in c.iter(f'{{{MAIN_NS}}}t'))
                else:
                    v_el = c.find('m:v', ns)
                    raw = (v_el.text or '') if v_el is not None else ''
                    if t == 's':
                        try:
                            val = shared[int(raw)]
                        except Exception:
                            val = ''
                    elif t == 'b':
                        val = 'TRUE' if raw == '1' else 'FALSE'
                    elif t == 'e':
                        val = ''
                    elif t == 'n':
                        try:
                            f = float(raw)
                            val = int(f) if f == int(f) and abs(f) < 1e15 else f
                        except ValueError:
                            val = raw
                    else:
                        val = raw
                while len(arr) < col:
                    arr.append('')
                if col == len(arr):
                    arr.append(val)
                else:
                    arr[col] = val
            rows.append(arr)
        return rows


def sniff_delimiter(text):
    counts = {',': 0, ';': 0, '\t': 0, '|': 0}
    in_q = False
    lines = 0
    for ch in text:
        if lines >= 6:
            break
        if ch == '"':
            in_q = not in_q
        elif not in_q:
            if ch in counts:
                counts[ch] += 1
            elif ch == '\n':
                lines += 1
    return max(counts, key=counts.get) if max(counts.values()) else ','


def read_csv_rows(path):
    with open(path, 'r', encoding='utf-8-sig', newline='') as f:
        text = f.read()
    reader = csv.reader(io.StringIO(text), delimiter=sniff_delimiter(text))
    return [list(r) for r in reader]


def find_header_row(rows):
    # Pick the row that looks MOST like the header (most recognized
    # column names), not merely the first row with >=2 matches — a
    # summary/title box above the real header (e.g. "Date | Total:")
    # must not win over the actual header row below it.
    best_idx, best_filled = 0, -1
    match_idx, best_matched = None, 0
    for i, r in enumerate(rows[:25]):
        matched = filled = 0
        for c in r:
            v = str(c or '').strip()
            if v:
                filled += 1
            if norm_header(v) in HEADER_ALIASES:
                matched += 1
        if matched >= 2 and matched > best_matched:
            best_matched, match_idx = matched, i
        if filled > best_filled:
            best_filled, best_idx = filled, i
    return match_idx if match_idx is not None else best_idx


def rows_to_records(rows):
    """Return (records, header, preamble_rows) for raw sheet rows."""
    if not rows:
        return [], [], []
    hi = find_header_row(rows)
    header = [str(h or '') for h in rows[hi]]
    preamble = rows[:hi]
    canon = {}
    extras = []
    _ACC_FUZZY = {'accountcode', 'acccode', 'accountno', 'accountnumber', 'glcode', 'kodakaun', 'account', 'code', 'accno', 'coa', 'accountid', 'accountref', 'acc', 'ac', 'acno', 'acnumber', 'akaun', 'noakaun', 'glaccount'}
    for idx, h in enumerate(header):
        key = HEADER_ALIASES.get(norm_header(h))
        if not key:
            n = norm_header(h)
            if 'accountCode' not in canon and (n in _ACC_FUZZY or ('account' in n and 'code' in n) or ('akaun' in n and 'kod' in n)):
                # Fuzzy account-code header ("ACC. CODE", "Account Code (GL)",
                # "Kod Akaun ..."): take values from the sheet as accountCode.
                key = 'accountCode'
            elif 'submitToPayment' not in canon and 'submit' in n and 'payment' in n:
                key = 'submitToPayment'
        if key and key not in canon:
            canon[key] = idx
        elif str(h or '').strip() != '':
            extras.append((idx, str(h)))
    if not any(k in canon for k in ('date', 'po', 'supplier')):
        seen = ', '.join(str(h)[:30] for h in header[:12])
        raise ValueError('No recognizable headers (need a date, supplier or PO column). '
                         'Row %d reads: %s' % (hi + 1, seen or '(empty)'))

    # Column-alignment repair: if the sheet's header row and data rows are
    # shifted by one column from Account Code onward (e.g. a blank header
    # cell before ACCOUNT CODE), the mapped Account Code column ends up
    # holding amounts and Amount holds codes/POs. Score the current
    # mapping and +/-1 shifts by cell types (account codes look like
    # B0229401, amounts are numeric) and keep the best-scoring alignment.
    def _cell_at(r, idx):
        return r[idx] if idx is not None and 0 <= idx < len(r) else ''

    def _is_code_like(v):
        if isinstance(v, bool) or isinstance(v, (int, float)):
            return False
        return bool(re.fullmatch(r'[A-Za-z]{0,4}[- ]?\d{2,10}', str(v or '').strip()))

    def _is_amount_like(v):
        if isinstance(v, bool):
            return False
        if isinstance(v, (int, float)):
            return True
        s = str(v or '').strip()
        if not s:
            return False
        if re.fullmatch(r'[A-Za-z]{1,4}\d[\d\-]*', s) and ',' not in s and '.' not in s:
            return False
        return bool(re.search(r'\d', s)) and parse_amount(s) != 0

    def _align_score(cmap):
        ai = cmap.get('accountCode')
        mi = cmap.get('amount')
        if ai is None or mi is None:
            return 0.0
        tot = good = seen = 0
        for r in rows[hi + 1:]:
            if not r or all(str(c or '').strip() == '' for c in r):
                continue
            seen += 1
            if seen > 200:
                break
            a = _cell_at(r, ai)
            m = _cell_at(r, mi)
            if str(a or '').strip() == '' and str(m or '').strip() == '':
                continue
            tot += 2
            if _is_code_like(a):
                good += 1
            if _is_amount_like(m):
                good += 1
        return good / tot if tot else 0.0

    if 'accountCode' in canon and 'amount' in canon:
        _orig_score = _align_score(canon)
        _best_map, _best_score = None, _orig_score
        for _thr in sorted(set(canon.values())):
            for _delta in (-1, 1):
                _cand = {}
                _ok = True
                for _f, _idx in canon.items():
                    _ni = _idx + _delta if _idx >= _thr else _idx
                    if _ni < 0:
                        _ok = False
                        break
                    _cand[_f] = _ni
                if not _ok or len(set(_cand.values())) != len(_cand):
                    continue
                _s = _align_score(_cand)
                if _s > _best_score:
                    _best_map, _best_score = _cand, _s
        if _best_map is not None and _best_score >= 0.6 and _best_score >= _orig_score + 0.25:
            canon.update(_best_map)

    def get(r, field):
        j = canon.get(field)
        return r[j] if j is not None and 0 <= j < len(r) else ''

    # TOTAL/footer-row labels: punctuation/currency stripped first, so
    # "TOTAL (RM)", "GRAND TOTAL:" and "Total Amount" all count — real
    # sheets rarely write a bare "TOTAL". Placeholder cells ('-', 'n/a')
    # count as empty for PO/voucher purposes. The filler-word list also
    # catches wordy footers ("TOTAL AMOUNT FOR 2026", "JUMLAH SEMUA",
    # "TOTAL PERBELANJAAN 2026", suffix form "AMOUNT TOTAL") while real
    # items such as "Total car park charges" (non-filler words) stay safe.
    _TOTAL_LABELS = {'total', 'sub total', 'subtotal', 'grand total', 'grandtotal',
                     'jumlah', 'jumlah keseluruhan', 'jumlah besar',
                     'total amount', 'total rm', 'total amount rm',
                     'overall total', 'combined total', 'sum',
                     'total keseluruhan', 'jumlah semua', 'total semua',
                     'year total', 'total tahun', 'grand total amount'}
    _PLACEHOLDERS = {'', '-', '--', '—', '–', '.', 'n/a', 'na', 'none', 'null'}
    _FILLER = {'total', 'subtotal', 'amount', 'amaun', 'rm', 'myr', 'usd', 'sgd',
               'keseluruhan', 'besar', 'semua', 'all', 'grand', 'overall',
               'combined', 'sum', 'for', 'year', 'years', 'tahun', 'tahunan',
               'perbelanjaan', 'belanja', 'bayaran', 'pembayaran', 'payment',
               'payments', 'expense', 'expenses', 'spend', 'spending', 'price',
               'cost', 'value', 'nilai', 'harga', 'kos', 'of',
               'jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep',
               'sept', 'oct', 'nov', 'dec', 'januari', 'februari', 'mac', 'mei',
               'julai', 'ogos', 'september', 'oktober', 'november', 'disember'}
    _FOOTER_NOTES = {'prepared', 'approved', 'verified', 'checked', 'authorised',
                     'authorized', 'noted', 'signature', 'sign', 'disahkan',
                     'disediakan', 'diluluskan', 'disemak', 'sahkan', 'semak'}

    def is_label(v):
        s = re.sub(r'[^a-z ]', ' ', str(v or '').lower())
        s = re.sub(r'\s+', ' ', s).strip()
        if s in _TOTAL_LABELS:
            return True
        words = s.split()
        if 1 < len(words) <= 6:
            if (words[0] in ('total', 'subtotal', 'jumlah', 'grand', 'overall',
                             'combined', 'sum', 'year', 'tahun')
                    and all(w in _FILLER for w in words[1:])):
                return True
            if (words[-1] in ('total', 'jumlah', 'subtotal')
                    and all(w in _FILLER for w in words[:-1])):
                return True
        return False

    def is_placeholder(v):
        return str(v or '').strip().lower() in _PLACEHOLDERS

    def is_footer_note(v):
        words = re.sub(r'[^a-z ]', ' ', str(v or '').lower()).split()
        return any(w in _FOOTER_NOTES for w in words)

    entries = []
    for n, r in enumerate(rows[hi + 1:], start=1):
        if not r or all(str(c or '').strip() == '' for c in r):
            continue
        # Repeated header row (print/page-break repeat) — not a transaction.
        canon_present = [f for f in ('date', 'supplier', 'item', 'po', 'amount') if f in canon]
        if len(canon_present) >= 2 and all(
                str(get(r, f) or '').strip().lower() == str(header[canon[f]] or '').strip().lower()
                for f in canon_present):
            continue
        rec = {
            'id': get(r, 'id') if str(get(r, 'id') or '').strip() != '' else n,
            'date': to_iso_date(get(r, 'date')),
            'supplier': str(get(r, 'supplier') or '').strip(),
            'item': str(get(r, 'item') or '').strip(),
            'department': str(get(r, 'department') or '').strip(),
            'accountCode': str(get(r, 'accountCode') or '').strip(),
            'submitToPayment': to_iso_date(get(r, 'submitToPayment')),
            'amount': parse_amount(get(r, 'amount')),
            'po': str(get(r, 'po') or '').strip(),
            'voucher': str(get(r, 'voucher') or '').strip(),
            'deliveryDate': to_iso_date(get(r, 'deliveryDate')),
        }
        for idx, name in extras:
            rec[name] = str(r[idx] or '') if idx < len(r) else ''
        entries.append((rec, str(get(r, 'date') or '').strip(),
                        any(is_label(c) for c in r)))

    # A "strong" row looks like a real transaction (real PO, or a date +
    # real supplier + real item). Rows after the last strong row are the
    # sheet footer zone: TOTAL rows (even with a company name in the
    # supplier column and a print date), signature/footnote rows and thin
    # print rows all live there and must not count as transactions.
    last_strong = -1
    for i, (rec, raw_date, _hit) in enumerate(entries):
        if (not is_placeholder(rec['po'])
                or (raw_date != ''
                    and rec['supplier'] != '' and not is_label(rec['supplier'])
                    and rec['item'] != '' and not is_label(rec['item']))):
            last_strong = i

    records = []
    running_sum = 0.0
    prev_count = 0
    for i, (rec, raw_date, label_hit) in enumerate(entries):
        trailing = i > last_strong
        no_po = is_placeholder(rec['po'])
        no_supplier = rec['supplier'] == '' or is_label(rec['supplier'])
        no_item = rec['item'] == '' or is_label(rec['item'])
        # Grand-total safety net: a row whose amount exactly equals the
        # sum of every real record above it is the sheet TOTAL row,
        # whatever wording/company name/date it carries.
        _acc_s = str(rec.get('accountCode') or '').strip()
        _acc_amt = parse_amount(_acc_s) if re.fullmatch(r'[0-9][0-9,]*(\.[0-9]+)?', _acc_s or '') else 0
        is_sum_footer = (((rec['amount'] != 0 and abs(rec['amount'] - running_sum) <= 0.01)
                          or (_acc_amt != 0 and abs(_acc_amt - running_sum) <= 0.01))
                         and prev_count >= 10
                         and (trailing or label_hit or no_po))
        if ((label_hit and no_po and no_supplier and no_item)
                or (is_label(rec['item']) and no_po and rec['amount'] != 0
                    and (raw_date == '' or is_placeholder(rec['voucher']) or trailing))
                or (trailing and label_hit and no_po and no_item)
                or (trailing and no_po and rec['amount'] == 0 and no_supplier and no_item)
                or (trailing and no_po and rec['amount'] == 0 and raw_date == ''
                    and any(is_footer_note(rec[f]) for f in ('supplier', 'item', 'department')))
                or is_sum_footer):
            # Summary/footer rows stay in the records (flagged isSummary)
            # so they are preserved on write-back, but every count, KPI,
            # chart and total excludes them.
            rec['isSummary'] = True
        else:
            running_sum += rec['amount'] or 0
            prev_count += 1
        records.append(rec)
    return records, header, preamble


def _num_or_blank(v):
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return int(v) if isinstance(v, float) and v == int(v) and abs(v) < 1e15 else v
    if v is None or str(v).strip() == '':
        return ''
    s = str(v).strip()
    try:
        f = float(s.replace(',', ''))
        return int(f) if f == int(f) and abs(f) < 1e15 else f
    except ValueError:
        return s


def records_to_rows(records, header, preamble):
    """Map dashboard records back onto the file's own header layout."""
    _ACC_KEYS = {'accountcode', 'acccode', 'accountno', 'accountnumber', 'glcode', 'kodakaun', 'account', 'code', 'accno', 'coa', 'accountid', 'accountref', 'acc', 'ac', 'acno', 'acnumber', 'akaun', 'noakaun', 'glaccount'}
    _SUB_KEYS = {'submittopayment', 'submitpayment', 'submitteddate', 'submitdate'}
    def _is_acc_key(k):
        n = norm_header(k)
        return n in _ACC_KEYS or ('account' in n and 'code' in n) or ('akaun' in n and 'kod' in n)
    def _is_submit_key(k):
        n = norm_header(k)
        return n in _SUB_KEYS or ('submit' in n and 'payment' in n)
    fields = [HEADER_ALIASES.get(norm_header(h)) for h in header]
    if 'accountCode' not in fields:
        for j, h in enumerate(header):
            n = norm_header(h)
            if n in _ACC_KEYS or ('account' in n and 'code' in n) or ('akaun' in n and 'kod' in n):
                fields[j] = 'accountCode'
                break
    if 'submitToPayment' not in fields:
        for j, h in enumerate(header):
            n = norm_header(h)
            if n in _SUB_KEYS or ('submit' in n and 'payment' in n):
                fields[j] = 'submitToPayment'
                break
    known = {f for f in fields if f}
    extra_names = []
    for rec in records:
        for k in rec.keys():
            if (k != 'isSummary' and k not in known and k not in header and k not in extra_names
                    and k not in ('accountCode', 'submitToPayment')
                    and not (_is_acc_key(k) and 'accountCode' in known)
                    and not (_is_submit_key(k) and 'submitToPayment' in known)):
                extra_names.append(k)
    out = [list(r) for r in preamble]
    out.append(list(header) + extra_names)
    for rec in records:
        row = []
        for h, f in zip(header, fields):
            if f:
                v = rec.get(f, '')
                if (v == '' or v is None) and f == 'accountCode':
                    # Older saves may carry the legacy "ACCOUNT CODE" key.
                    for k in rec.keys():
                        if _is_acc_key(k) and str(rec.get(k) or '') != '':
                            v = rec[k]
                            break
                if (v == '' or v is None) and f == 'submitToPayment':
                    for k in rec.keys():
                        if _is_submit_key(k) and str(rec.get(k) or '') != '':
                            v = rec[k]
                            break
                if f in ('amount', 'id'):
                    v = _num_or_blank(v)
                else:
                    v = '' if v is None else str(v)
            else:
                v = rec.get(h, '')
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    v = _num_or_blank(v)
                else:
                    v = '' if v is None else str(v)
            row.append(v)
        for name in extra_names:
            v = rec.get(name, '')
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                v = _num_or_blank(v)
            else:
                v = '' if v is None else str(v)
            row.append(v)
        out.append(row)
    return out


def _col_letters(idx):
    s = ''
    n = idx + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def build_sheet_xml(rows):
    sheet_rows = []
    for r_i, row in enumerate(rows, start=1):
        cells = []
        for c_i, v in enumerate(row):
            if v == '' or v is None:
                continue
            ref = f"{_col_letters(c_i)}{r_i}"
            if isinstance(v, bool):
                cells.append(f'<c r="{ref}" t="b"><v>{1 if v else 0}</v></c>')
            elif isinstance(v, (int, float)):
                cells.append(f'<c r="{ref}"><v>{v!r}</v></c>')
            else:
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>')
        sheet_rows.append(f'<row r="{r_i}">' + ''.join(cells) + '</row>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
            + ''.join(sheet_rows) + '</sheetData></worksheet>')


def write_xlsx_sheet(path, sheet_name, rows):
    """Replace one sheet's data; every other part/sheet byte-identical."""
    _, part = _resolve_sheet(xlsx_sheet_map(path), sheet_name)
    if not part:
        raise ValueError('Sheet not found inside the workbook')
    sheet_xml = build_sheet_xml(rows)
    with zipfile.ZipFile(path, 'r') as zin:
        order = zin.namelist()
        entries = {n: zin.read(n) for n in order}
    entries[part] = sheet_xml.encode('utf-8')
    tmp = path + '.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for n in order:
            zout.writestr(n, entries[n])
    os.replace(tmp, path)


def add_xlsx_sheet(path, name):
    """Add a sheet to the workbook (header row copied from the first
    sheet). Returns (sheet_names, existed_already)."""
    name = str(name or '').strip()
    if not name:
        raise ValueError('Sheet name is empty')
    if len(name) > 31:
        raise ValueError('Sheet names are at most 31 characters')
    if re.search(r'[\[\]:*?/\\]', name) or name.startswith("'") or name.endswith("'"):
        raise ValueError("Sheet name contains invalid characters: [ ] : * ? / \\")
    sheets = xlsx_sheet_map(path)
    names = [n for n, _ in sheets]
    if name in names:
        return names, True
    # Template header from the first sheet's header row.
    header = []
    if sheets:
        first_rows = read_xlsx_rows(path, sheets[0][0])
        if first_rows:
            header = list(first_rows[find_header_row(first_rows)])
    with zipfile.ZipFile(path, 'r') as zin:
        order = zin.namelist()
        entries = {n: zin.read(n) for n in order}
    k = 1
    while f'xl/worksheets/sheet{k}.xml' in entries:
        k += 1
    new_part = f'xl/worksheets/sheet{k}.xml'
    wb_xml = entries['xl/workbook.xml'].decode('utf-8')
    rels_xml = entries.get('xl/_rels/workbook.xml.rels', b'').decode('utf-8')
    used_ids = set(re.findall(r'Id="([^"]+)"', rels_xml))
    j = 1
    while f'rId{j}' in used_ids:
        j += 1
    new_rid = f'rId{j}'
    sheet_ids = [int(x) for x in re.findall(r'sheetId="(\d+)"', wb_xml)]
    new_sheet_id = (max(sheet_ids) + 1) if sheet_ids else 1
    if '</sheets>' not in wb_xml:
        raise ValueError('workbook.xml has no sheets element')
    esc_name = escape(name, {'"': '&quot;'})
    sheet_el = f'<sheet name="{esc_name}" sheetId="{new_sheet_id}" r:id="{new_rid}"/>'
    wb_xml = wb_xml.replace('</sheets>', sheet_el + '</sheets>', 1)
    if 'xmlns:r=' not in wb_xml:
        wb_xml = re.sub(r'<workbook\b', '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"', wb_xml, count=1)
    entries['xl/workbook.xml'] = wb_xml.encode('utf-8')
    rel_el = f'<Relationship Id="{new_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{k}.xml"/>'
    if '</Relationships>' in rels_xml:
        rels_xml = rels_xml.replace('</Relationships>', rel_el + '</Relationships>', 1)
    else:
        rels_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    + rel_el + '</Relationships>')
        order.append('xl/_rels/workbook.xml.rels')
    entries['xl/_rels/workbook.xml.rels'] = rels_xml.encode('utf-8')
    ct = entries.get('[Content_Types].xml', b'').decode('utf-8')
    if f'PartName="/{new_part}"' not in ct and '</Types>' in ct:
        override = f'<Override PartName="/{new_part}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        entries['[Content_Types].xml'] = ct.replace('</Types>', override + '</Types>', 1).encode('utf-8')
    entries[new_part] = build_sheet_xml([header] if header else []).encode('utf-8')
    order.append(new_part)
    tmp = path + '.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for n in order:
            zout.writestr(n, entries[n])
    os.replace(tmp, path)
    return [n for n, _ in xlsx_sheet_map(path)], False


def write_csv(path, rows):
    tmp = path + '.tmp'
    with open(tmp, 'w', encoding='utf-8', newline='') as f:
        writer = csv.writer(f)
        for row in rows:
            writer.writerow(['' if v is None else v for v in row])
    os.replace(tmp, path)


def read_linked(sheet_name=None):
    path, kind, name = linked_file()
    if not path:
        return None, None, None, [], [], []
    rows = read_xlsx_rows(path, sheet_name) if kind == 'xlsx' else read_csv_rows(path)
    records, header, preamble = rows_to_records(rows)
    return path, kind, name, records, header, preamble


def write_linked(records, sheet_name=None):
    path, kind, name = linked_file()
    if not path:
        return None
    if kind == 'xlsx':
        rows = read_xlsx_rows(path, sheet_name)
        _, header, preamble = rows_to_records(rows)
        write_xlsx_sheet(path, sheet_name, records_to_rows(records, header, preamble))
    else:
        rows = read_csv_rows(path)
        _, header, preamble = rows_to_records(rows)
        write_csv(path, records_to_rows(records, header, preamble))
    return name


def read_data():
    try:
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return []


def write_data(records):
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(records, f, indent=2, ensure_ascii=False)


class Handler(BaseHTTPRequestHandler):
    def _send_json(self, payload, status=200, extra_headers=None):
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_file(self, path):
        try:
            with open(path, "rb") as f:
                body = f.read()
        except FileNotFoundError:
            self.send_error(404, "Not Found")
            return
        ext = os.path.splitext(path)[1].lower()
        ctype = _CONTENT_TYPES.get(ext, "application/octet-stream")
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        if ext == ".html":
            # Always revalidate pages so a browser cache can never keep
            # serving a stale dashboard after files are updated.
            self.send_header("Cache-Control", "no-store, no-cache, must-revalidate")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        parsed = urlparse(self.path)
        if parsed.path == "/api/meta":
            path, kind, name = linked_file()
            warning = None if name else linked_warning()
            sheets, default_sheet = linked_default_sheet() if name else ([], None)
            # First real record exactly as parsed, plus the detected
            # header row and first raw data row — lets the user confirm
            # column mapping (e.g. accountCode vs amount) at a glance.
            sample = None
            debug = None
            if name:
                try:
                    _, _, _, recs, _hdr, _pre = read_linked(default_sheet)
                    first = next((r for r in recs if not r.get('isSummary')), None)
                    if first:
                        sample = {k: first.get(k) for k in ('id', 'date', 'supplier', 'item',
                                                            'department', 'accountCode', 'amount',
                                                            'po', 'voucher', 'deliveryDate', 'submitToPayment')}
                    try:
                        raw_rows = read_xlsx_rows(path, default_sheet) if kind == 'xlsx' else read_csv_rows(path)
                        hi = find_header_row(raw_rows)
                        first_raw = next((r for r in raw_rows[hi + 1:]
                                          if r and any(str(c or '').strip() != '' for c in r)), [])
                        debug = {"headerRow": hi + 1,
                                 "header": [str(h or '') for h in raw_rows[hi]],
                                 "firstDataRow": [str(c or '') for c in first_raw]}
                    except Exception:
                        debug = None
                except Exception as e:
                    sample = {"error": str(e)}
            self._send_json({"linked": name, "kind": kind,
                             "sheets": sheets, "defaultSheet": default_sheet,
                             "warning": warning, "dataDir": DATA_DIR,
                             "build": SERVER_BUILD, "sample": sample, "debug": debug})
            return
        if parsed.path == "/api/procurement":
            path, kind, _ = linked_file()
            if path:
                sheet = parse_qs(parsed.query).get('sheet', [None])[0]
                sheets = linked_sheet_names() if kind == 'xlsx' else []
                try:
                    _, _, _, records, _, _ = read_linked(sheet)
                    actual = (sheet if sheet in sheets else sheets[0]) if sheets else None
                except Exception as first_err:
                    # Requested/default sheet has no recognizable data
                    # (e.g. a cover/summary tab first): fall back to the
                    # first sheet that does, and tell the client via header
                    # so its saves follow the sheet actually read.
                    records, actual = None, None
                    for alt in sheets:
                        if alt == sheet:
                            continue
                        try:
                            _, _, _, records, _, _ = read_linked(alt)
                            actual = alt
                            break
                        except Exception:
                            continue
                    if records is None:
                        self._send_json({"error": str(first_err)}, status=500)
                        return
                headers = {'X-Linked-Sheet': actual} if actual else None
                self._send_json(records, extra_headers=headers)
                return
            self._send_json(read_data())
            return
        if parsed.path in ("/", "/index.html"):
            self._send_file(os.path.join(ROOT, "index.html"))
            return
        # Serve other static files (transactions/suppliers pages,
        # the example CSV, /data/procurement.json) safely.
        candidate = os.path.normpath(os.path.join(ROOT, parsed.path.lstrip("/")))
        if candidate.startswith(ROOT) and os.path.isfile(candidate):
            self._send_file(candidate)
            return
        self.send_error(404, "Not Found")

    def do_POST(self):
        parsed = urlparse(self.path)
        if parsed.path == "/api/sheets":
            length = int(self.headers.get("Content-Length", 0) or 0)
            if length > MAX_BODY_BYTES:
                self._send_json({"error": "Body too large (max 10 MB)"}, status=413)
                return
            raw = self.rfile.read(length) if length else b"{}"
            try:
                body = json.loads(raw.decode("utf-8"))
            except json.JSONDecodeError:
                self._send_json({"error": "Invalid JSON body"}, status=400)
                return
            path, kind, _ = linked_file()
            if not path or kind != 'xlsx':
                self._send_json({"error": "New tabs can only be added to a linked Excel (.xlsx) file"}, status=400)
                return
            try:
                sheets, existed = add_xlsx_sheet(path, body.get('name'))
                self._send_json({"ok": True, "exists": existed, "sheets": sheets})
            except ValueError as e:
                self._send_json({"error": str(e)}, status=400)
            except Exception as e:
                self._send_json({"error": str(e)}, status=500)
            return
        if parsed.path == "/api/procurement":
            length = int(self.headers.get("Content-Length", 0) or 0)
            if length > MAX_BODY_BYTES:
                self._send_json({"error": "Body too large (max 10 MB)"}, status=413)
                return
            raw = self.rfile.read(length) if length else b"[]"
            try:
                records = json.loads(raw.decode("utf-8"))
            except json.JSONDecodeError:
                self._send_json({"error": "Invalid JSON body"}, status=400)
                return
            if not isinstance(records, list):
                self._send_json({"error": "Expected a JSON array"}, status=400)
                return
            path, _, _ = linked_file()
            if path:
                sheet = parse_qs(parsed.query).get('sheet', [None])[0]
                try:
                    name = write_linked(records, sheet)
                    self._send_json({"ok": True, "count": len(records), "linked": name})
                except Exception as e:
                    self._send_json({"error": str(e)}, status=500)
                return
            write_data(records)
            self._send_json({"ok": True, "count": len(records)})
            return
        self.send_error(404, "Not Found")

    def log_message(self, fmt, *args):
        print("[server] " + (fmt % args))


def _lan_ipv4s():
    """This PC's usable LAN IPv4 addresses (for opening the dashboard
    from a phone/tablet on the same Wi-Fi when HOST is not localhost)."""
    ips = []
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ips.append(s.getsockname()[0])
        s.close()
    except OSError:
        pass
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            ip = info[4][0]
            if ip not in ips:
                ips.append(ip)
    except OSError:
        pass
    return [ip for ip in ips
            if not ip.startswith("127.") and not ip.startswith("169.254.")]


def main():
    os.makedirs(DATA_DIR, exist_ok=True)
    if not os.path.exists(DATA_FILE):
        write_data([])
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    print(f"[server] Finance Database System live at http://localhost:{PORT}/  (Ctrl+C to stop)")
    if HOST not in ("127.0.0.1", "localhost", "::1"):
        for ip in _lan_ipv4s():
            print(f"[server] Phone/tablet on same Wi-Fi: http://{ip}:{PORT}/")
        print("[server] NOTE: anyone on this network can open/edit the data (no real password). Home Wi-Fi only - never port-forward.")
    _, _, linked_name = linked_file()
    if linked_name:
        sheets = linked_sheet_names()
        extra = f" — sheets/tabs: {', '.join(sheets)}" if len(sheets) > 1 else ""
        print(f"[server] Linked database file: {linked_name}{extra} (dashboard edits save back to it)")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        server.shutdown()


if __name__ == "__main__":
    main()
