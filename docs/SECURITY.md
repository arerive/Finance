# Security model

## Where the data lives
- **On your own PC only.** The site runs via the localhost server
  (`docs/server.py`, binds `127.0.0.1`). Your database is the linked
  file you choose (`docs/data/database.xlsx` / `.csv`, or the file
  named by `FINANCE_DB_FILE`) or `docs/data/procurement.json`.
  Browser CSV/Excel imports are parsed locally and cached only in
  that browser's localStorage. Nothing is uploaded anywhere, and
  there is no account or sign-in anymore (Google Drive connection
  was removed).

## Portable Python on PCs without Python (no admin)
- If the PC has no Python 3, the launchers download a portable
  Python into `docs/.python-embed/` (Windows: official embeddable
  zip from python.org; Mac/Linux: python-build-standalone from
  GitHub) and run the server from there. Nothing is installed
  system-wide and no administrator/UAC prompt is involved; the
  folder is gitignored and can simply be deleted to undo it.
  First run needs internet for that one download.

## Authentication
- None needed: the server listens on `127.0.0.1` (this PC only), so
  anyone who can use your PC/browser can open the dashboard.
  Set `HOST=0.0.0.0` only if you intentionally want LAN access.
- Phone access (opt-in): `docs/Phone-Access.bat` starts the same
  server bound to the local network so an Android/iPhone on the
  SAME Wi-Fi can open `http://<this-PC's-Wi-Fi-IP>:8000/` (the server
  window prints the address; edits from the phone save back to this
  PC's database file). There is still no real login - anyone on that
  Wi-Fi could open/edit the data, so use it only on a trusted home
  network, never port-forward the router. For access from outside
  home, put PC and phone on a private overlay VPN (e.g. Tailscale)
  and use Phone-Access the same way.
- The optional passcode gate (`GATE_PASSCODE` in each HTML file) is
  cosmetic — it hides the UI from casual onlookers but provides no
  real protection.

## Import / export safety
- CSV/Excel imports are parsed locally in the browser with size
  (10 MB) and row (50,000) caps; cells are HTML-escaped at render,
  so imported markup stays inert text.
- CSV exports neutralize spreadsheet formulas (cells starting with
  `= + - @` are prefixed), so exported files can't execute anything
  when opened in Excel/Sheets.
- Linked-file writes are atomic (temp file + rename).

## Notes
- Keep a backup of your database file — dashboard edits rewrite it
  in place.
- The dormant Apps Script web-app hook (`SHEETS_WEB_APP_URL`, empty
  by default) is unused unless you configure it yourself.
