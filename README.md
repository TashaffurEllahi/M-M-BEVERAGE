# M&M Beverage — Web Edition

This is the web version of your desktop accounting + inventory software.
**All the logic is exactly the same as your original program** — same
account codes, same double-entry rules, same inventory/sales rules, same
login (`admin` / `root`). Only the interface has moved from a Tkinter
desktop window into a browser, and it now keeps a live **Excel backup**
of everything you enter.

## What's inside
```
webapp/
├── app.py                  Flask web server (routes / pages)
├── core.py                 Same DatabaseEngine + inventory/sales logic as the desktop app
├── requirements.txt        Python packages needed
├── templates/               HTML pages
│   ├── login.html
│   ├── shell.html
│   └── partials/            Dashboard, Cash, Capital, Ledger, Reports, Inventory views
├── static/
│   ├── css/style.css        All styling
│   └── js/app.js            Front-end logic (loads views, handles buttons)
└── backups/
    └── MM_Data_Backup.xlsx   <-- auto-created/updated Excel backup (created on first save)
```
The two SQLite database files (`mm_company.db` and `mm_beverages.db`) will
be created automatically the first time you run the app — exactly like
the desktop version does.

## 1. Install Python
You need Python 3.9+ installed. Check with:
```bash
python3 --version
```

## 2. Open the project in VS Code
1. Open **VS Code**.
2. `File → Open Folder…` and select the `webapp` folder you unzipped.
3. Open a terminal inside VS Code: `Terminal → New Terminal`.

## 3. Create a virtual environment (recommended) and install dependencies
In the VS Code terminal:
```bash
python3 -m venv venv
# Windows:
venv\Scripts\activate
# Mac/Linux:
source venv/bin/activate

pip install -r requirements.txt
```

## 4. Run the web app
Still in the VS Code terminal:
```bash
python app.py
```
You should see something like:
```
 * Running on http://127.0.0.1:5000
```

## 5. View the interface
- In VS Code, `Ctrl+Click` (or `Cmd+Click` on Mac) the `http://127.0.0.1:5000` link
  in the terminal output — it will open in your default browser.
- Or just open your browser manually and go to: **http://127.0.0.1:5000**
- If VS Code shows a "Open in Browser" popup when the server starts, you can click that too.
- Log in with **User ID:** `admin` **Password:** `root` (same as the desktop app).

To stop the server, click back in the terminal and press `Ctrl + C`.

## Excel backup
Every time you:
- add/delete a ledger head,
- record a cash inflow/outflow,
- record a capital injection/drawdown,
- delete a journal entry,
- wipe the ledger,
- save a restock entry, or
- print/save a sales invoice,

the app automatically rewrites `backups/MM_Data_Backup.xlsx` with the latest data.
The workbook now contains the original 7 summary sheets (Ledger Balances, Chart of
Accounts, Journal Headers/Full Entries, Inventory, Restock Logs, Sales Logs) **plus
one dedicated sheet per ledger head** (e.g. "L-Fuel Expenses", "L-Bank Account").
So anything you enter directly on the Dashboard (say, a fuel expense paid from the
Bank Account) is mirrored both in the combined journal sheet and under its own
"L-Fuel Expenses" ledger sheet.

You can also click **"Download Latest Excel Backup"** on the **Reports Panel**
page inside the app at any time to download a fresh copy.

## Settings (new)
A **⚙️ Settings** tab in the top navigation lets you:
- **Change your password** — verifies your current password, requires a new
  password of at least 6 characters, and stores it as a salted hash (never in
  plain text).
- **Switch between Light and Dark mode** — the toggle is remembered on this
  device and applied instantly across the whole app, with white text for
  readability in dark mode.

## Security (hardened for single-user use)
Because this app is meant for one person, several protections were added:
- Passwords are stored as salted hashes (`werkzeug.security`), never in plain text.
- The account locks for 15 minutes after 5 consecutive failed sign-in attempts.
- Each install generates its own random session-signing key (stored in
  `instance/secret.key`), instead of a fixed key shipped in the source.
- Session cookies are `HttpOnly` and `SameSite=Lax`, and expire after 8 hours.
- Every save/update action requires a per-session security (CSRF) token.

## Notes
- This app is meant to be run locally on your own computer (`127.0.0.1` = your machine only).
  If you want other people on your network to access it, you can run
  `app.run(host="0.0.0.0")` in `app.py` — but only do this on a trusted network.
- If you ever want to start over with a clean ledger, just delete
  `mm_company.db` and `mm_beverages.db` and restart the app — they will be
  recreated with the default chart of accounts, same as the original software.
  (This does not touch your password or theme — those live in `mm_company.db`'s
  `app_settings` table now, so deleting that file will also reset your password
  back to the default `admin` / `root`.)
