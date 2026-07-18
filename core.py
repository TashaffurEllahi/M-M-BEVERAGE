"""
core.py
--------
This module contains the EXACT same business logic as the original
desktop app (app.py). Only the tkinter/GUI parts have been removed -
every database rule, calculation, table, default account, deletion
guard, etc. is identical to the original software.

Two classes are provided:
  - DatabaseEngine   -> accounts / journal / double-entry ledger logic
  - StockSellEngine   -> inventory, restock and sales/invoicing logic

An ExcelBackup helper is also provided which mirrors every table from
both SQLite databases into a single .xlsx workbook, so that every time
data is entered in the web app, an Excel backup copy is kept up to date
automatically.
"""

import os
import sqlite3
import datetime
from werkzeug.security import generate_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_ACCOUNTS_PATH = os.path.join(BASE_DIR, "mm_company.db")
DB_STOCK_PATH = os.path.join(BASE_DIR, "mm_beverages.db")
EXCEL_BACKUP_PATH = os.path.join(BASE_DIR, "backups", "MM_Data_Backup.xlsx")

# Account codes used to automatically link completed sales (Inventory /
# Stock & Invoice -> Sales & Invoicing) to the Sales Revenue ledger head.
# SALES_REVENUE_CODE is the existing 'Sales Revenue' ledger (Dashboard ->
# Account Ledger -> Categories -> Operational Expenses grid). SALES_CLEARING_CODE
# is the pre-existing, previously-unused 'Assets' ledger head, reused here as
# the automatic clearing/counter-account for the double entry so the Sales
# Revenue ledger's credit balance always equals cumulative completed sales,
# with no manual bookkeeping entry required.
SALES_REVENUE_CODE = "4001"
SALES_CLEARING_CODE = "1003"

# The 'Stock' ledger head (Dashboard -> Account Ledger -> Categories) is
# linked to the Inventory & Stock module the same way: every restock
# intake and every completed sale automatically posts a double entry
# against it. It is guaranteed to exist automatically (see
# initialize_database below), exactly like 'Sales Revenue', so this link
# never depends on the user first creating it by hand. It is still looked
# up by name at post time (rather than a fixed code) so installs that had
# already created it manually before this guarantee was added keep their
# existing account code. It uses its own dedicated 'Stock Clearing'
# counter-account (code 1004, see default_accounts below) rather than
# sharing the 'Assets' account with Sales Revenue, so the two auto-linked
# flows stay fully independent of one another - deleting or editing one
# can never silently affect the other. No manual bookkeeping entry is
# ever required to keep it in sync.
STOCK_LEDGER_NAME = "Stock"
STOCK_CLEARING_NAME = "Stock Clearing"

# Account codes that back the automatic Dashboard <-> Inventory/Sales
# linking (Sales Revenue clearing, Stock clearing) plus the original
# structural balance accounts (Bank, Petty Cash, Capital). These can
# never be removed via the "delete ledger head" action, since doing so
# would silently break the automatic postings described above.
PROTECTED_LEDGER_CODES = ['1001', '1002', '1003', '1004', '2001', '4001']


class DatabaseEngine:
    def __init__(self, db_path=DB_ACCOUNTS_PATH):
        self.db_path = db_path
        self.initialize_database()

    def get_connection(self):
        conn = sqlite3.connect(self.db_path)
        conn.execute("PRAGMA foreign_keys = ON;")
        return conn

    def initialize_database(self):
        with self.get_connection() as conn:
            cursor = conn.cursor()

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS accounts (
                    account_id INTEGER PRIMARY KEY AUTOINCREMENT,
                    account_code TEXT UNIQUE NOT NULL,
                    account_name TEXT NOT NULL,
                    account_type TEXT NOT NULL CHECK(account_type IN ('Asset', 'Liability', 'Equity', 'Revenue', 'Expense'))
                )
            """)

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS journal (
                    journal_id INTEGER PRIMARY KEY AUTOINCREMENT,
                    entry_date TEXT NOT NULL,
                    description TEXT,
                    reference TEXT,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            """)

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS journal_details (
                    detail_id INTEGER PRIMARY KEY AUTOINCREMENT,
                    journal_id INTEGER NOT NULL,
                    account_id INTEGER NOT NULL,
                    debit REAL DEFAULT 0,
                    credit REAL DEFAULT 0,
                    FOREIGN KEY (journal_id) REFERENCES journal(journal_id) ON DELETE CASCADE,
                    FOREIGN KEY (account_id) REFERENCES accounts(account_id) ON DELETE CASCADE
                )
            """)

            # Generic key/value store used for app security & preference
            # settings: the login password hash, failed-login lockout
            # bookkeeping, and the user's theme preference. Kept separate
            # from the accounting tables on purpose.
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS app_settings (
                    setting_key TEXT PRIMARY KEY,
                    setting_value TEXT
                )
            """)

            default_accounts = [
                ('1001', 'Bank Account', 'Asset'),
                ('1002', 'Petty Cash', 'Asset'),
                ('1003', 'Assets', 'Asset'),
                ('1004', 'Stock Clearing', 'Asset'),
                ('2001', 'Capital', 'Equity'),
                ('4001', 'Sales Revenue', 'Revenue'),
                ('5001', 'Office Rent', 'Expense'),
                ('5002', 'Fuel Expenses', 'Expense'),
                ('5003', 'Food & Refreshment', 'Expense'),
                ('5004', 'Printing & Stationery', 'Expense'),
                ('5005', 'Travelling & Conveyance', 'Expense'),
                ('5006', 'Repair & Maintenance (General)', 'Expense'),
                ('5007', 'Toll Taxes', 'Expense'),
                ('5008', 'Carriage Expenses', 'Expense'),
                ('5009', 'Vendor', 'Expense'),
                ('5010', 'Utilities Bills', 'Expense'),
                ('5011', 'Taxes', 'Expense'),
                ('5012', 'Employee Salary', 'Expense')
            ]
            cursor.executemany("INSERT OR IGNORE INTO accounts (account_code, account_name, account_type) VALUES (?, ?, ?)", default_accounts)

            # Guarantee the 'Stock' ledger head always exists, the same way
            # 'Sales Revenue' is guaranteed above - so Inventory & Stock
            # activity is *always* linked to the Stock Ledger automatically,
            # with no dependency on the user first creating a custom ledger
            # head with that exact name. Matched by name (not a fixed code,
            # since installs that already created it manually keep their
            # existing code and are left untouched here).
            cursor.execute("SELECT COUNT(*) FROM accounts WHERE account_name = ?", (STOCK_LEDGER_NAME,))
            if cursor.fetchone()[0] == 0:
                cursor.execute("SELECT MAX(CAST(account_code AS INTEGER)) FROM accounts WHERE account_code LIKE '3%'")
                max_code = cursor.fetchone()[0]
                stock_code = str(max_code + 1) if max_code else "3001"
                cursor.execute(
                    "INSERT INTO accounts (account_code, account_name, account_type) VALUES (?, ?, ?)",
                    (stock_code, STOCK_LEDGER_NAME, "Asset")
                )

            conn.commit()

    # -------------------------------------------------------------
    # Generic settings store (security + preferences)
    # -------------------------------------------------------------
    def get_setting(self, key, default=None):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT setting_value FROM app_settings WHERE setting_key = ?", (key,))
            row = cursor.fetchone()
            return row[0] if row is not None else default

    def set_setting(self, key, value):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(
                "INSERT INTO app_settings (setting_key, setting_value) VALUES (?, ?) "
                "ON CONFLICT(setting_key) DO UPDATE SET setting_value = excluded.setting_value",
                (key, value)
            )
            conn.commit()

    def get_password_hash(self):
        """Returns the stored password hash, bootstrapping it with the
        original default credential (admin / root) the very first time
        the app runs, so upgrading existing installs never locks anyone
        out. From then on this hash is the single source of truth and is
        only ever changed via the Settings page."""
        existing = self.get_setting("password_hash")
        if existing:
            return existing
        default_hash = generate_password_hash("root")
        self.set_setting("password_hash", default_hash)
        return default_hash

    def set_password(self, password_hash):
        self.set_setting("password_hash", password_hash)

    def get_theme(self):
        return self.get_setting("theme", "light")

    def set_theme(self, theme):
        if theme not in ("light", "dark"):
            theme = "light"
        self.set_setting("theme", theme)

    def add_custom_ledger(self, name, ac_type):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            prefix = "5" if ac_type == "Expense" else "3"
            cursor.execute("SELECT MAX(CAST(account_code AS INTEGER)) FROM accounts WHERE account_code LIKE ?", (f"{prefix}%",))
            max_code = cursor.fetchone()[0]
            next_code = str(max_code + 1) if max_code else f"{prefix}001"

            cursor.execute("INSERT INTO accounts (account_code, account_name, account_type) VALUES (?, ?, ?)", (next_code, name, ac_type))
            conn.commit()

    def update_ledger(self, account_code, new_name, new_type):
        """Combined Ledger Edit: updates BOTH the descriptor name (e.g.
        'Food & Refreshment', 'Fuel Expenses') and the classification type
        (Asset / Liability / Equity / Revenue / Expense) for any ledger
        head in a single action, driven by the Ledger page's single
        "Edit" button. Every journal entry already posted against this
        ledger is left completely untouched - only the accounts row
        (its display name and/or its type) changes, and only from this
        point forward.

        The exact NAME of the structural system accounts (Bank Account,
        Petty Cash, Capital, the shared 'Assets'/'Stock Clearing'
        clearing accounts, Sales Revenue, and Stock) is left locked,
        because other modules (Inventory & Stock, Sales & Invoicing,
        the Dashboard's top summary cards) look several of them up by
        their exact name rather than by code - renaming would silently
        break that automatic linking. Their CLASSIFICATION can still be
        changed freely, exactly as before. Every other (custom) ledger
        head can have its name freely edited."""
        valid_types = ('Asset', 'Liability', 'Equity', 'Revenue', 'Expense')
        if new_type not in valid_types:
            return False, f"Invalid classification type. Must be one of: {', '.join(valid_types)}."
        new_name = (new_name or "").strip()
        if not new_name:
            return False, "Ledger head name cannot be empty."

        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT account_name FROM accounts WHERE account_code = ?", (account_code,))
            row = cursor.fetchone()
            if not row:
                return False, "Ledger head not found."
            old_name = row[0]

            name_locked = account_code in PROTECTED_LEDGER_CODES or old_name == STOCK_LEDGER_NAME
            final_name = old_name if name_locked else new_name

            if not name_locked and final_name != old_name:
                cursor.execute(
                    "SELECT COUNT(*) FROM accounts WHERE account_name = ? AND account_code != ?",
                    (final_name, account_code)
                )
                if cursor.fetchone()[0] > 0:
                    return False, f"A ledger head named '{final_name}' already exists."

            cursor.execute(
                "UPDATE accounts SET account_name = ?, account_type = ? WHERE account_code = ?",
                (final_name, new_type, account_code)
            )
            conn.commit()

            if name_locked and new_name != old_name and new_name:
                return True, (
                    f"Classification updated to {new_type}. Note: '{old_name}' is a structural system "
                    f"ledger name relied on elsewhere in the app, so its name was kept unchanged."
                )
            if final_name != old_name:
                return True, f"Ledger head renamed to '{final_name}' and reclassified to {new_type} successfully."
            return True, f"Ledger head '{final_name}' reclassified to {new_type} successfully."

    def update_ledger_type(self, account_code, new_type):
        """Ledger Classification Update: lets any ledger head — including
        the structural Bank Account / Petty Cash / Capital heads and the
        auto-linked Sales Revenue / Stock heads, not just custom ones —
        be re-classified (e.g. Asset -> Liability, Expense -> Asset) after
        it was set up incorrectly. Only the classification changes; the
        account code, name, and every journal entry already posted
        against it are left completely untouched, so historical figures
        never move — only how the balance is presented (which side is its
        normal balance, and which report/section it appears under) changes
        from this point forward."""
        valid_types = ('Asset', 'Liability', 'Equity', 'Revenue', 'Expense')
        if new_type not in valid_types:
            return False, f"Invalid classification type. Must be one of: {', '.join(valid_types)}."
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT account_name FROM accounts WHERE account_code = ?", (account_code,))
            row = cursor.fetchone()
            if not row:
                return False, "Ledger head not found."
            cursor.execute("UPDATE accounts SET account_type = ? WHERE account_code = ?", (new_type, account_code))
            conn.commit()
            return True, f"Ledger head '{row[0]}' reclassified to {new_type} successfully."

    def get_journal_entry(self, journal_id):
        """Returns the full double-entry detail for one journal entry (its
        date, description, reference, the debit account, the credit
        account, and the amount common to both sides) so it can be
        prefilled into an edit form. Returns None if not found or if the
        entry isn't a standard 2-line double entry."""
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT entry_date, description, reference FROM journal WHERE journal_id = ?", (journal_id,))
            header = cursor.fetchone()
            if not header:
                return None
            cursor.execute("""
                SELECT a.account_code, a.account_name, jd.debit, jd.credit
                FROM journal_details jd
                JOIN accounts a ON jd.account_id = a.account_id
                WHERE jd.journal_id = ?
                ORDER BY jd.detail_id ASC
            """, (journal_id,))
            lines = cursor.fetchall()
            if len(lines) != 2:
                return None
            dr_line = next((l for l in lines if l[2] > 0), None)
            cr_line = next((l for l in lines if l[3] > 0), None)
            if not dr_line or not cr_line:
                return None
            return {
                "journal_id": journal_id,
                "date": header[0],
                "description": header[1],
                "reference": header[2],
                "debit_code": dr_line[0], "debit_name": dr_line[1],
                "credit_code": cr_line[0], "credit_name": cr_line[1],
                "amount": dr_line[2],
            }

    def update_journal_entry(self, journal_id, date_str, description, amount):
        """Fixes a wrong journal entry in place: corrects its date,
        description and/or amount without disturbing which two ledger
        heads it posted against (the debit and credit accounts stay
        exactly as they were originally posted). Both journal_details rows
        are kept equal to the corrected amount so the entry stays balanced
        (debit = credit), preserving standard double-entry integrity."""
        if amount <= 0:
            return False, "Amount must be greater than zero."
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT journal_id FROM journal WHERE journal_id = ?", (journal_id,))
            if not cursor.fetchone():
                return False, "Journal entry not found."
            cursor.execute(
                "UPDATE journal SET entry_date = ?, description = ? WHERE journal_id = ?",
                (date_str, description, journal_id)
            )
            cursor.execute(
                "UPDATE journal_details SET debit = ? WHERE journal_id = ? AND debit > 0",
                (amount, journal_id)
            )
            cursor.execute(
                "UPDATE journal_details SET credit = ? WHERE journal_id = ? AND credit > 0",
                (amount, journal_id)
            )
            conn.commit()
            return True, "Journal entry corrected successfully."

    def delete_journal_by_reference(self, reference):
        """Removes every journal entry (and its double-entry detail lines,
        via ON DELETE CASCADE) that was auto-posted against a given
        reference — used when a Sales Invoice is deleted from Sales &
        Invoicing, so its Sales Revenue booking, Stock movement, and any
        Outstanding Receivable posting are all reversed together instead
        of leaving orphaned ledger entries behind."""
        if not reference:
            return
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("DELETE FROM journal WHERE reference = ?", (reference,))
            conn.commit()

    def delete_custom_ledger(self, account_code):
        if account_code in PROTECTED_LEDGER_CODES:
            return False, "Cannot delete structural system balance accounts."

        with self.get_connection() as conn:
            cursor = conn.cursor()
            # The Stock ledger head is a user-created custom account (its
            # code isn't fixed like the accounts above), but the Inventory
            # & Stock module auto-posts to it by exact name, so it needs
            # the same delete protection as the fixed-code accounts.
            cursor.execute("SELECT account_name FROM accounts WHERE account_code = ?", (account_code,))
            row = cursor.fetchone()
            if row and row[0] == STOCK_LEDGER_NAME:
                return False, "Cannot delete the Stock ledger head — it is automatically linked to the Inventory & Stock module."

            cursor.execute("DELETE FROM accounts WHERE account_code = ?", (account_code,))
            conn.commit()
            return True, "Account ledger deleted successfully."

    def get_or_create_receivable_ledger(self, client_name):
        """Payment Status Enhancement: every customer that is left with an
        outstanding (partially paid) balance on a Sales Invoice gets their
        own dedicated Asset-type ledger head, e.g. 'Receivable - Acme Traders',
        so the unpaid amount is tracked per-customer and can be recovered
        later (Dashboard -> Account Ledger -> that customer's ledger).
        Reuses the exact same add_custom_ledger mechanism already used for
        other user-created ledger heads (like 'Stock'), so no new account
        numbering scheme or table is introduced. If the ledger head already
        exists for this customer (e.g. from a previous partially paid
        invoice), it is reused rather than duplicated."""
        ledger_name = f"Receivable - {client_name}"
        balances = self.get_ledger_balances()
        if ledger_name not in balances:
            self.add_custom_ledger(ledger_name, "Asset")
            balances = self.get_ledger_balances()
        return ledger_name, balances[ledger_name]["code"]

    def post_double_entry(self, description, reference, date_str, debit_code, credit_code, amount):
        if amount <= 0:
            return
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT account_id FROM accounts WHERE account_code = ?", (debit_code,))
            dr_res = cursor.fetchone()
            cursor.execute("SELECT account_id FROM accounts WHERE account_code = ?", (credit_code,))
            cr_res = cursor.fetchone()

            if not dr_res or not cr_res:
                return

            dr_id, cr_id = dr_res[0], cr_res[0]

            cursor.execute("INSERT INTO journal (entry_date, description, reference) VALUES (?, ?, ?)", (date_str, description, reference))
            jid = cursor.lastrowid

            cursor.execute("INSERT INTO journal_details (journal_id, account_id, debit, credit) VALUES (?, ?, ?, 0)", (jid, dr_id, amount))
            cursor.execute("INSERT INTO journal_details (journal_id, account_id, debit, credit) VALUES (?, ?, 0, ?)", (jid, cr_id, amount))
            conn.commit()

    def remove_journal_entry(self, journal_id):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("DELETE FROM journal WHERE journal_id = ?", (journal_id,))
            conn.commit()

    def clear_imported_data(self):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("DELETE FROM journal")
            cursor.execute("DELETE FROM sqlite_sequence WHERE name='journal' OR name='journal_details'")
            conn.commit()

    def get_ledger_balances(self, start_date=None, end_date=None):
        # start_date/end_date are optional "YYYY-MM-DD" strings. When both are
        # given, balances are computed only from journal entries whose
        # entry_date falls within that inclusive range — used by the Reports
        # module's manual date-range filter. Existing callers that don't pass
        # these keep getting the all-time balances exactly as before.
        balances = {}
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT account_code, account_name, account_type FROM accounts")
            accounts = cursor.fetchall()

            use_range = bool(start_date and end_date)

            for code, name, acc_type in accounts:
                if use_range:
                    cursor.execute("""
                        SELECT SUM(jd.debit), SUM(jd.credit)
                        FROM journal_details jd
                        JOIN journal j ON jd.journal_id = j.journal_id
                        WHERE jd.account_id = (SELECT account_id FROM accounts WHERE account_code = ?)
                          AND j.entry_date BETWEEN ? AND ?
                    """, (code, start_date, end_date))
                else:
                    cursor.execute("""
                        SELECT SUM(debit), SUM(credit)
                        FROM journal_details
                        WHERE account_id = (SELECT account_id FROM accounts WHERE account_code = ?)
                    """, (code,))
                dr, cr = cursor.fetchone()
                balances[name] = {
                    "code": code,
                    "dr": dr if dr else 0.0,
                    "cr": cr if cr else 0.0,
                    "type": acc_type
                }
        return balances

    def get_account_ledger_entries_with_ids(self, lookup_value):
        entries = []
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT j.journal_id, j.entry_date, j.description, jd.debit, jd.credit
                FROM journal_details jd
                JOIN journal j ON jd.journal_id = j.journal_id
                JOIN accounts a ON jd.account_id = a.account_id
                WHERE a.account_code = ? OR a.account_name = ?
                ORDER BY j.entry_date ASC, jd.detail_id ASC
            """, (lookup_value, lookup_value))
            entries = cursor.fetchall()
        return entries


class StockSellEngine:
    """Ported 1:1 from the inventory / sales portion of the desktop app
    (init_stock_sell_db, save_restock_entry, add_item_to_invoice_manifest,
    commit_sales_to_database, generate_text_invoice_layout, etc.)"""

    CARTON_SIZES = ["500ml", "1.5L", "6L", "12L", "18L"]

    def __init__(self, db_path=DB_STOCK_PATH):
        self.db_path = db_path
        self.conn = sqlite3.connect(self.db_path, check_same_thread=False)
        self.cursor = self.conn.cursor()
        self._init_db()

    def _init_db(self):
        self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS inventory (
                size TEXT PRIMARY KEY,
                initial_stock INTEGER DEFAULT 0,
                total_received INTEGER DEFAULT 0,
                total_sold INTEGER DEFAULT 0,
                remaining_stock INTEGER DEFAULT 0,
                price REAL DEFAULT 0,
                invoice_no TEXT DEFAULT ''
            )
        ''')

        # Migration guard: older databases created before the Price /
        # Invoice Number columns existed won't have them yet. Add them
        # in place (without touching any existing stock figures) so
        # upgrading never wipes or resets current inventory data.
        self.cursor.execute("PRAGMA table_info(inventory)")
        existing_cols = {row[1] for row in self.cursor.fetchall()}
        if "price" not in existing_cols:
            self.cursor.execute("ALTER TABLE inventory ADD COLUMN price REAL DEFAULT 0")
        if "invoice_no" not in existing_cols:
            self.cursor.execute("ALTER TABLE inventory ADD COLUMN invoice_no TEXT DEFAULT ''")
        self.conn.commit()

        self.cursor.execute("SELECT COUNT(*) FROM inventory")
        if self.cursor.fetchone()[0] == 0:
            for size in self.CARTON_SIZES:
                self.cursor.execute("INSERT INTO inventory (size, remaining_stock) VALUES (?, 0)", (size,))
            self.conn.commit()

        self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS restock_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                invoice_no TEXT,
                date TEXT,
                city TEXT,
                client_name TEXT,
                size TEXT,
                qty INTEGER,
                price REAL
            )
        ''')

        self.cursor.execute('''
            CREATE TABLE IF NOT EXISTS sales_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                bill_no TEXT,
                date TEXT,
                city TEXT,
                client_name TEXT,
                size TEXT,
                qty INTEGER,
                rate REAL,
                amount REAL
            )
        ''')

        # Migration guard: older databases created before the Sales Invoice
        # Payment Status columns existed won't have them yet. Add them in
        # place (without touching any existing sales figures) so upgrading
        # never wipes or resets sales history. These simply persist, per
        # saved invoice line, the same Amount Received / Remaining Balance
        # figures the Sales Invoice screen already computes at save/print
        # time - nothing about the accounting/business logic changes.
        self.cursor.execute("PRAGMA table_info(sales_logs)")
        existing_sales_cols = {row[1] for row in self.cursor.fetchall()}
        if "amount_received" not in existing_sales_cols:
            self.cursor.execute("ALTER TABLE sales_logs ADD COLUMN amount_received REAL")
        if "remaining_balance" not in existing_sales_cols:
            self.cursor.execute("ALTER TABLE sales_logs ADD COLUMN remaining_balance REAL")
        self.conn.commit()

    def save_restock_entry(self, no, dt_val, city, name, size, qty, price):
        self.cursor.execute("INSERT INTO restock_logs (invoice_no, date, city, client_name, size, qty, price) VALUES (?,?,?,?,?,?,?)",
                             (no, dt_val, city, name, size, qty, price))

        self.cursor.execute("SELECT total_received, remaining_stock FROM inventory WHERE size=?", (size,))
        tr, rem = self.cursor.fetchone()

        new_tr = tr + qty
        new_rem = rem + qty

        # Also record the per-carton Price and the Invoice Number from this
        # restock intake against the product's Current Stock Sheet row, so
        # the sheet always reflects the latest price/invoice for that
        # carton size alongside its stock counts.
        self.cursor.execute(
            "UPDATE inventory SET total_received=?, remaining_stock=?, price=?, invoice_no=? WHERE size=?",
            (new_tr, new_rem, price, no, size)
        )
        self.conn.commit()

    def reset_inventory_entry(self, size):
        """Removes an incorrect inventory record by resetting that carton
        size's row back to a clean zero state (received/sold/remaining/
        price/invoice number). The row itself is kept (its size is one of
        the fixed CARTON_SIZES keys the rest of the app expects to always
        exist), but every figure a data-entry mistake could have affected
        is cleared, exactly as if that size had never been stocked."""
        self.cursor.execute(
            "UPDATE inventory SET total_received=0, total_sold=0, remaining_stock=0, price=0, invoice_no='' WHERE size=?",
            (size,)
        )
        self.conn.commit()

    def get_inventory_rows(self):
        self.cursor.execute("SELECT size, total_received, total_sold, remaining_stock, price, invoice_no FROM inventory")
        return self.cursor.fetchall()

    def get_low_stock(self, threshold=5):
        self.cursor.execute("SELECT size FROM inventory WHERE remaining_stock < ?", (threshold,))
        return [r[0] for r in self.cursor.fetchall()]

    def get_remaining_stock(self, size):
        self.cursor.execute("SELECT remaining_stock FROM inventory WHERE size=?", (size,))
        row = self.cursor.fetchone()
        return row[0] if row else 0

    def get_price_for_size(self, size):
        """Returns the latest recorded per-carton price for a size, used
        as the cost basis when automatically valuing stock movements for
        the Stock Ledger (Dashboard -> Account Ledger -> Categories)."""
        self.cursor.execute("SELECT price FROM inventory WHERE size=?", (size,))
        row = self.cursor.fetchone()
        return row[0] if row and row[0] else 0.0

    def get_stock_valuation(self):
        """Automatically derives current stock holding figures (units
        received, sold, remaining, and current stock value at latest
        recorded price) straight from the inventory table - no manual
        entry required. Used by the Stock Ledger view so it always
        reflects the live Inventory & Stock module data."""
        self.cursor.execute("SELECT total_received, total_sold, remaining_stock, price FROM inventory")
        rows = self.cursor.fetchall()
        return {
            "total_received": sum(r[0] or 0 for r in rows),
            "total_sold": sum(r[1] or 0 for r in rows),
            "total_remaining": sum(r[2] or 0 for r in rows),
            "total_value": sum((r[2] or 0) * (r[3] or 0) for r in rows),
        }

    def commit_sales_to_database(self, bill_no, date, city, name, items, amount_received=None, remaining_balance=None):
        # amount_received / remaining_balance are the same Payment Status
        # figures the Sales Invoice screen already computes (via
        # _resolve_payment_status) at save/print time. They're optional and
        # default to None so any existing caller that doesn't pass them
        # keeps working exactly as before; they're stored per line purely
        # so the Sales Ledger Excel backup can report each invoice's
        # payment status without touching any other accounting table.
        for item in items:
            self.cursor.execute(
                "INSERT INTO sales_logs (bill_no, date, city, client_name, size, qty, rate, amount, amount_received, remaining_balance) VALUES (?,?,?,?,?,?,?,?,?,?)",
                (bill_no, date, city, name, item["size"], item["qty"], item["rate"], item["amount"], amount_received, remaining_balance)
            )
            self.cursor.execute("SELECT total_sold, remaining_stock FROM inventory WHERE size=?", (item["size"],))
            ts, rem = self.cursor.fetchone()
            self.cursor.execute("UPDATE inventory SET total_sold=?, remaining_stock=? WHERE size=?", (ts + item["qty"], rem - item["qty"], item["size"]))

        self.conn.commit()

    def delete_sale_by_bill_no(self, bill_no):
        """Deletes an entire saved invoice (every carton-size line saved
        under this Bill No) from the Sales Ledger, and reverses its effect
        on stock: each sold quantity is added back onto remaining_stock
        and subtracted back off total_sold, exactly undoing what
        commit_sales_to_database did when the invoice was saved. Returns
        (success, message)."""
        self.cursor.execute("SELECT size, qty FROM sales_logs WHERE bill_no = ?", (bill_no,))
        rows = self.cursor.fetchall()
        if not rows:
            return False, "Invoice not found."

        for size, qty in rows:
            self.cursor.execute("SELECT total_sold, remaining_stock FROM inventory WHERE size=?", (size,))
            res = self.cursor.fetchone()
            if res:
                ts, rem = res
                self.cursor.execute(
                    "UPDATE inventory SET total_sold=?, remaining_stock=? WHERE size=?",
                    (max(0, ts - qty), rem + qty, size)
                )

        self.cursor.execute("DELETE FROM sales_logs WHERE bill_no = ?", (bill_no,))
        self.conn.commit()
        return True, f"Invoice #{bill_no} deleted and stock quantities restored."

    def get_sales_totals(self):
        """Automatically derives Today / This-Week / This-Month / This-Year
        sales totals straight from sales_logs - no manual entry required.
        Used by the Sales Revenue ledger view."""
        self.cursor.execute("SELECT date, amount FROM sales_logs")
        rows = self.cursor.fetchall()

        today = datetime.date.today()
        today_year, today_week, _ = today.isocalendar()

        totals = {"daily": 0.0, "weekly": 0.0, "monthly": 0.0, "yearly": 0.0, "all_time": 0.0}

        for date_str, amount in rows:
            amt = amount or 0.0
            totals["all_time"] += amt
            try:
                d = datetime.datetime.strptime((date_str or "")[:10], "%Y-%m-%d").date()
            except ValueError:
                continue

            if d == today:
                totals["daily"] += amt

            d_year, d_week, _ = d.isocalendar()
            if d_year == today_year and d_week == today_week:
                totals["weekly"] += amt

            if d.year == today.year and d.month == today.month:
                totals["monthly"] += amt

            if d.year == today.year:
                totals["yearly"] += amt

        return totals

    def get_sales_log_rows(self, limit=200):
        """Returns itemized sales rows (one row per product line, exactly
        as saved by commit_sales_to_database) for the Sales List shown on
        the Sales Revenue panel. When a single invoice contains several
        different carton sizes/quantities for the same customer, every
        line is preserved and returned here under its shared Bill No, so
        the full breakdown of that sale is visible - not just its total."""
        self.cursor.execute(
            "SELECT bill_no, date, city, client_name, size, qty, rate, amount, amount_received, remaining_balance "
            "FROM sales_logs ORDER BY id DESC LIMIT ?",
            (limit,)
        )
        return self.cursor.fetchall()

    def get_receivables_aging(self):
        """Outstanding Balance Aging: for every saved invoice (Bill No)
        that still has a remaining balance, works out how long ago it was
        raised (days outstanding, from its invoice date to today) and
        buckets it into the standard receivables-aging periods - Current
        (0-30 days), 31-60 Days, 61-90 Days, and 90+ Days overdue - the
        same buckets accountants use to see which customers still owe
        money the longest. Reads only the existing sales_logs table (the
        same data already shown on the Sales Revenue -> Sales List); it
        does not add, remove, or change any stored figure. One row per
        Bill No (not per product line), since the remaining balance is
        recorded once per invoice, not per line."""
        self.cursor.execute(
            "SELECT bill_no, date, client_name, amount, amount_received, remaining_balance "
            "FROM sales_logs ORDER BY id ASC"
        )
        rows = self.cursor.fetchall()

        invoices = {}
        order = []
        for bill_no, date_str, client_name, amount, amount_received, remaining_balance in rows:
            if bill_no not in invoices:
                invoices[bill_no] = {
                    "bill_no": bill_no, "date": date_str, "client_name": client_name,
                    "gross_total": 0.0,
                    "amount_paid": amount_received if amount_received is not None else 0.0,
                    "remaining_balance": remaining_balance if remaining_balance is not None else 0.0,
                }
                order.append(bill_no)
            invoices[bill_no]["gross_total"] += amount or 0.0

        today = datetime.date.today()
        buckets_order = ["Current (0-30 Days)", "31-60 Days", "61-90 Days", "90+ Days"]
        summary = {b: 0.0 for b in buckets_order}
        aging_rows = []

        for bill_no in order:
            inv = invoices[bill_no]
            balance = inv["remaining_balance"] or 0.0
            if balance <= 0.0001:
                continue
            try:
                d = datetime.datetime.strptime((inv["date"] or "")[:10], "%Y-%m-%d").date()
                days_outstanding = (today - d).days
            except ValueError:
                days_outstanding = 0

            if days_outstanding <= 30:
                bucket = "Current (0-30 Days)"
            elif days_outstanding <= 60:
                bucket = "31-60 Days"
            elif days_outstanding <= 90:
                bucket = "61-90 Days"
            else:
                bucket = "90+ Days"

            summary[bucket] += balance
            aging_rows.append({
                "bill_no": bill_no, "date": inv["date"], "client_name": inv["client_name"],
                "gross_total": inv["gross_total"], "amount_paid": inv["amount_paid"],
                "remaining_balance": balance, "days_outstanding": max(days_outstanding, 0),
                "bucket": bucket,
            })

        aging_rows.sort(key=lambda r: r["days_outstanding"], reverse=True)
        total_outstanding = sum(summary.values())
        return {
            "rows": aging_rows,
            "summary": [{"bucket": b, "amount": summary[b]} for b in buckets_order],
            "total_outstanding": total_outstanding,
        }

    def get_sales_ledger_rows(self):
        """Returns one row per invoice line (bill_no, date, client_name,
        size, qty, rate, amount, amount_received, remaining_balance),
        used only to build the 'Sales Ledger' sheet of the Excel backup
        so it mirrors the Sales Invoice screen's Current Invoice Data
        table. Does not touch/alter the raw 'Sales Logs' data or any
        other sheet/table."""
        self.cursor.execute(
            "SELECT bill_no, date, client_name, size, qty, rate, amount, amount_received, remaining_balance "
            "FROM sales_logs ORDER BY id ASC"
        )
        return self.cursor.fetchall()

    @staticmethod
    def generate_text_invoice_layout(bill, dt_str, city, client, items, total, amount_received=None, remaining_balance=None):
        divider = "=" * 50 + "\n"
        dashed = "-" * 50 + "\n"
        out = "        M&M BEVERAGE \n"
        out += "       Offline Enterprise Billing Systems\n"
        out += divider
        out += f"Invoice Ref No: #{bill:<15} Date: {dt_str}\n"
        out += f"Target Region:  {city:<15} Name: {client}\n"
        out += divider
        out += f"{'Product Desc':<20}{'Qty':<6}{'Rate':<10}{'Total':<10}\n"
        out += dashed
        for i in items:
            desc = i["size"]
            out += f"{desc:<20}{i['qty']:<6}{int(i['rate']):<10}{int(i['amount']):<10}\n"
        out += divider
        out += f"FINAL DECLARED BILL TOTAL SUM:      Rs. {int(total):,}\n"

        # Payment Status: only shown when the caller supplies payment figures
        # (Sales Invoice Payment Status Enhancement). Older/other callers
        # that don't pass these arguments get the exact same invoice layout
        # as before.
        if amount_received is not None and remaining_balance is not None:
            out += divider
            if remaining_balance <= 0:
                out += "PAYMENT STATUS:                     FULLY PAID\n"
            else:
                out += "PAYMENT STATUS:                     PARTIALLY PAID\n"
                out += f"Total Invoice Amount:               Rs. {int(total):,}\n"
                out += f"Amount Received:                    Rs. {int(amount_received):,}\n"
                out += f"Remaining Balance (Outstanding):    Rs. {int(remaining_balance):,}\n"

        out += divider
        out += "   Thank you for working with M&M Beverage!   \n"
        return out


class ExcelBackup:
    """Keeps an always-up-to-date Excel (.xlsx) mirror of every table in
    both SQLite databases. Called after every write operation so the
    user always has a live spreadsheet backup of everything entered in
    the web app."""

    def __init__(self, db_engine: DatabaseEngine, stock_engine: StockSellEngine, path=EXCEL_BACKUP_PATH):
        self.db_engine = db_engine
        self.stock_engine = stock_engine
        self.path = path
        os.makedirs(os.path.dirname(path), exist_ok=True)

    def sync_all(self):
        import pandas as pd

        with self.db_engine.get_connection() as conn:
            accounts_df = pd.read_sql_query("SELECT * FROM accounts", conn)
            journal_df = pd.read_sql_query("SELECT * FROM journal", conn)
            journal_details_df = pd.read_sql_query("""
                SELECT jd.detail_id, j.journal_id, j.entry_date, j.description, j.reference,
                       a.account_code, a.account_name, jd.debit, jd.credit
                FROM journal_details jd
                JOIN journal j ON jd.journal_id = j.journal_id
                JOIN accounts a ON jd.account_id = a.account_id
                ORDER BY j.entry_date ASC, jd.detail_id ASC
            """, conn)

        balances = self.db_engine.get_ledger_balances()
        balances_rows = [
            {"Account Code": v["code"], "Account Name": k, "Type": v["type"], "Total Debit": v["dr"], "Total Credit": v["cr"]}
            for k, v in balances.items()
        ]
        balances_df = pd.DataFrame(balances_rows)

        sconn = self.stock_engine.conn
        inventory_df = pd.read_sql_query("SELECT * FROM inventory", sconn)
        restock_df = pd.read_sql_query("SELECT * FROM restock_logs", sconn)
        # Kept to its exact original columns (id, bill_no, date, city,
        # client_name, size, qty, rate, amount) - the raw, unmodified
        # "Sales Logs" sheet - even though the underlying table now also
        # carries the new Payment Status columns used only below to build
        # the separate "Sales Ledger" sheet.
        sales_df = pd.read_sql_query(
            "SELECT id, bill_no, date, city, client_name, size, qty, rate, amount FROM sales_logs", sconn
        )

        # Sales Ledger sheet: mirrors the Sales Invoice screen's Current
        # Invoice Data table exactly (same columns, same grouping of
        # multiple carton types under their shared invoice). Built fresh
        # from sales_logs on every sync so it's always in step with
        # whatever was last saved/printed on the Sales Invoice screen.
        ledger_rows = self.stock_engine.get_sales_ledger_rows()
        bill_totals = {}
        for bill_no, date, client_name, size, qty, rate, amount, amount_received, remaining_balance in ledger_rows:
            bill_totals[bill_no] = bill_totals.get(bill_no, 0.0) + (amount or 0.0)
        ledger_out = []
        for bill_no, date, client_name, size, qty, rate, amount, amount_received, remaining_balance in ledger_rows:
            total_due = bill_totals.get(bill_no, 0.0)
            paid = amount_received if amount_received is not None else total_due
            balance = remaining_balance if remaining_balance is not None else 0.0
            remarks = "Paid" if balance <= 0 else "Balance Remaining"
            ledger_out.append({
                "Date": date,
                "Customer Name": client_name,
                "Invoice Number": bill_no,
                "Rate": rate,
                "Product/Carton Details": size,
                "Quantity": qty,
                "Total Payment Due": round(total_due, 2),
                "Amount Paid": round(paid, 2),
                "Remaining Balance": round(balance, 2),
                "Remarks": remarks,
            })
        sales_ledger_df = pd.DataFrame(
            ledger_out,
            columns=["Date", "Customer Name", "Invoice Number", "Rate", "Product/Carton Details",
                     "Quantity", "Total Payment Due", "Amount Paid", "Remaining Balance", "Remarks"]
        )

        # Build one dedicated sheet PER LEDGER HEAD (e.g. "Fuel Expenses",
        # "Bank Account", "Sales Revenue"...) so that whatever is entered
        # directly on the Dashboard is also backed up broken out under its
        # own ledger head, in addition to the combined journal sheet above.
        used_sheet_names = {
            "Ledger Balances", "Chart of Accounts", "Journal (Headers)",
            "Journal (Full Entries)", "Inventory", "Restock Logs", "Sales Logs",
            "Sales Ledger",
        }

        def _safe_sheet_name(name):
            cleaned = "".join(c for c in str(name) if c not in ':\\/?*[]').strip() or "Ledger"
            candidate = f"L-{cleaned}"[:31]
            i = 1
            base = candidate
            while candidate in used_sheet_names:
                suffix = f"_{i}"
                candidate = base[:31 - len(suffix)] + suffix
                i += 1
            used_sheet_names.add(candidate)
            return candidate

        ledger_sheets = []
        if not journal_details_df.empty:
            for name in accounts_df["account_name"]:
                entries = journal_details_df[journal_details_df["account_name"] == name][
                    ["entry_date", "description", "reference", "debit", "credit"]
                ]
                ledger_sheets.append((_safe_sheet_name(name), entries))

        with pd.ExcelWriter(self.path, engine="openpyxl") as writer:
            balances_df.to_excel(writer, sheet_name="Ledger Balances", index=False)
            accounts_df.to_excel(writer, sheet_name="Chart of Accounts", index=False)
            journal_df.to_excel(writer, sheet_name="Journal (Headers)", index=False)
            journal_details_df.to_excel(writer, sheet_name="Journal (Full Entries)", index=False)
            inventory_df.to_excel(writer, sheet_name="Inventory", index=False)
            restock_df.to_excel(writer, sheet_name="Restock Logs", index=False)
            sales_df.to_excel(writer, sheet_name="Sales Logs", index=False)
            sales_ledger_df.to_excel(writer, sheet_name="Sales Ledger", index=False)
            for sheet_name, entries_df in ledger_sheets:
                entries_df.to_excel(writer, sheet_name=sheet_name, index=False)


class BalanceSheetReport:
    """Generates a British-format (vertical) Balance Sheet directly from the
    live double-entry ledger balances already used by the Reports / Trial
    Balance page (DatabaseEngine.get_ledger_balances()). Nothing new is
    stored and no existing table or posting logic is touched — this class
    only reads balances that the double-entry journal already produces.

    Because every journal entry is posted as an equal Dr/Cr pair, the
    trial balance's Dr total always equals its Cr total. Rearranging that
    identity (Assets + Expenses = Liabilities + Equity + Revenue) gives
    Assets = Liabilities + Equity + (Revenue - Expenses), i.e.
    Assets = Capital + Liabilities. So the accounting equation below is
    guaranteed to tie out automatically, not computed separately.
    """

    def __init__(self, db):
        self.db = db

    def generate(self):
        balances = self.db.get_ledger_balances()

        fixed_assets, current_assets = [], []
        longterm_liabilities, current_liabilities = [], []
        capital_rows = []

        total_assets = 0.0
        total_liabilities = 0.0
        total_capital = 0.0
        total_revenue = 0.0
        total_expense = 0.0

        for name, info in balances.items():
            net = info["dr"] - info["cr"]
            acc_type = info["type"]
            row = {"code": info["code"], "name": name}

            if acc_type == "Asset":
                # Normal (debit) balance. The chart of accounts doesn't
                # currently distinguish Fixed vs Current assets, so every
                # Asset ledger head (Bank, Petty Cash, Stock, Receivables,
                # etc.) is presented under Current Assets, per standard
                # British practice for trading/working-capital items.
                row["amount"] = net
                total_assets += net
                if abs(net) > 0.0001:
                    current_assets.append(row)
            elif acc_type == "Liability":
                # Normal (credit) balance.
                bal = -net
                row["amount"] = bal
                total_liabilities += bal
                if abs(bal) > 0.0001:
                    current_liabilities.append(row)
            elif acc_type == "Equity":
                bal = -net
                row["amount"] = bal
                total_capital += bal
                if abs(bal) > 0.0001:
                    capital_rows.append(row)
            elif acc_type == "Revenue":
                total_revenue += -net
            elif acc_type == "Expense":
                total_expense += net

        fixed_assets.sort(key=lambda r: r["code"])
        current_assets.sort(key=lambda r: r["code"])
        longterm_liabilities.sort(key=lambda r: r["code"])
        current_liabilities.sort(key=lambda r: r["code"])
        capital_rows.sort(key=lambda r: r["code"])

        total_fixed_assets = sum(r["amount"] for r in fixed_assets)
        total_current_assets = sum(r["amount"] for r in current_assets)
        total_longterm_liabilities = sum(r["amount"] for r in longterm_liabilities)
        total_current_liabilities = sum(r["amount"] for r in current_liabilities)

        net_profit = total_revenue - total_expense
        net_current_assets = total_current_assets - total_current_liabilities
        total_assets_less_current_liabilities = total_fixed_assets + net_current_assets
        net_assets = total_assets_less_current_liabilities - total_longterm_liabilities
        total_capital_employed = total_capital + net_profit

        return {
            "fixed_assets": fixed_assets,
            "total_fixed_assets": total_fixed_assets,
            "current_assets": current_assets,
            "total_current_assets": total_current_assets,
            "longterm_liabilities": longterm_liabilities,
            "total_longterm_liabilities": total_longterm_liabilities,
            "current_liabilities": current_liabilities,
            "total_current_liabilities": total_current_liabilities,
            "net_current_assets": net_current_assets,
            "total_assets_less_current_liabilities": total_assets_less_current_liabilities,
            "net_assets": net_assets,
            "capital_rows": capital_rows,
            "total_capital": total_capital,
            "net_profit": net_profit,
            "total_capital_employed": total_capital_employed,
            "total_assets": total_assets,
            "total_liabilities": total_liabilities,
            "is_balanced": abs(net_assets - total_capital_employed) < 0.01,
        }


class ProfitLossReport:
    """Generates a Profit & Loss statement purely by READING the Excel
    backup workbook that ExcelBackup already keeps in sync on disk
    (backups/MM_Data_Backup.xlsx). It never touches the live SQLite
    databases and never changes how data is stored - it only opens the
    existing .xlsx file and derives figures from its 'Ledger Balances' and
    'Journal (Full Entries)' sheets."""

    def __init__(self, path=EXCEL_BACKUP_PATH):
        self.path = path

    def generate(self, from_date=None, to_date=None):
        import pandas as pd

        if not os.path.exists(self.path):
            return {"exists": False}

        try:
            sheets = pd.read_excel(self.path, sheet_name=None, engine="openpyxl")
        except Exception:
            return {"exists": False}

        balances_df = sheets.get("Ledger Balances")
        journal_df = sheets.get("Journal (Full Entries)")
        if balances_df is None:
            return {"exists": False}

        revenue_rows, expense_rows = [], []
        total_revenue, total_expense = 0.0, 0.0

        for _, row in balances_df.iterrows():
            acc_type = row.get("Type")
            name = row.get("Account Name")
            dr = float(row.get("Total Debit") or 0)
            cr = float(row.get("Total Credit") or 0)

            if acc_type == "Revenue":
                net = cr - dr
                revenue_rows.append({"name": name, "amount": net})
                total_revenue += net
            elif acc_type == "Expense":
                net = dr - cr
                expense_rows.append({"name": name, "amount": net})
                total_expense += net

        revenue_rows.sort(key=lambda r: r["name"])
        expense_rows.sort(key=lambda r: r["name"])
        net_profit = total_revenue - total_expense

        # Month-wise Profit & Loss breakdown, derived from the full journal
        # entries sheet so the statement shows how revenue/expenses moved
        # over time, exactly as recorded in the Excel backup file.
        monthly = {}
        if journal_df is not None and not journal_df.empty:
            type_lookup = dict(zip(balances_df.get("Account Name", []), balances_df.get("Type", [])))
            for _, row in journal_df.iterrows():
                acc_type = type_lookup.get(row.get("account_name"))
                if acc_type not in ("Revenue", "Expense"):
                    continue
                date_str = str(row.get("entry_date") or "")[:10]
                try:
                    d = datetime.datetime.strptime(date_str, "%Y-%m-%d").date()
                except ValueError:
                    continue
                month_key = d.strftime("%Y-%m")
                dr = float(row.get("debit") or 0)
                cr = float(row.get("credit") or 0)

                bucket = monthly.setdefault(month_key, {"revenue": 0.0, "expense": 0.0})
                if acc_type == "Revenue":
                    bucket["revenue"] += (cr - dr)
                else:
                    bucket["expense"] += (dr - cr)

        monthly_rows = [
            {"month": m, "revenue": v["revenue"], "expense": v["expense"], "net": v["revenue"] - v["expense"]}
            for m, v in sorted(monthly.items())
        ]

        # Live Daily / Weekly / Monthly / Yearly Profit & Loss, using the
        # rule: compare Sales (Revenue) against Expenses for that period —
        # if Sales > Expenses the period shows a Profit of (Sales - Expenses),
        # otherwise it shows a Loss of (Expenses - Sales).
        today = datetime.date.today()
        today_year, today_week, _ = today.isocalendar()
        periods = {
            "daily": {"revenue": 0.0, "expense": 0.0},
            "weekly": {"revenue": 0.0, "expense": 0.0},
            "monthly": {"revenue": 0.0, "expense": 0.0},
            "yearly": {"revenue": 0.0, "expense": 0.0},
        }

        if journal_df is not None and not journal_df.empty:
            type_lookup = dict(zip(balances_df.get("Account Name", []), balances_df.get("Type", [])))
            for _, row in journal_df.iterrows():
                acc_type = type_lookup.get(row.get("account_name"))
                if acc_type not in ("Revenue", "Expense"):
                    continue
                date_str = str(row.get("entry_date") or "")[:10]
                try:
                    d = datetime.datetime.strptime(date_str, "%Y-%m-%d").date()
                except ValueError:
                    continue
                dr = float(row.get("debit") or 0)
                cr = float(row.get("credit") or 0)
                field = "revenue" if acc_type == "Revenue" else "expense"
                value = (cr - dr) if acc_type == "Revenue" else (dr - cr)

                if d == today:
                    periods["daily"][field] += value
                d_year, d_week, _ = d.isocalendar()
                if d_year == today_year and d_week == today_week:
                    periods["weekly"][field] += value
                if d.year == today.year and d.month == today.month:
                    periods["monthly"][field] += value
                if d.year == today.year:
                    periods["yearly"][field] += value

        for bucket in periods.values():
            sales = bucket["revenue"]
            expenses = bucket["expense"]
            if sales > expenses:
                bucket["status"] = "Profit"
                bucket["amount"] = sales - expenses
            elif expenses > sales:
                bucket["status"] = "Loss"
                bucket["amount"] = expenses - sales
            else:
                bucket["status"] = "Break-even"
                bucket["amount"] = 0.0

        # Manual "From / To" date range (British-format Trading and Profit
        # & Loss Account for a user-chosen period, e.g. a financial
        # quarter or a custom audit window) - computed the same way as
        # the Month-wise breakdown above, straight from the full journal
        # entries sheet of the Excel backup, filtered to the inclusive
        # [from_date, to_date] window. Entirely additive: the fixed
        # Today/Week/Month/Year cards and the all-time Revenue/Expense
        # breakdown above are completely unaffected.
        custom_range = {
            "active": False, "from_date": from_date, "to_date": to_date,
            "revenue_rows": [], "expense_rows": [],
            "total_revenue": 0.0, "total_expense": 0.0, "net_profit": 0.0,
        }
        if from_date and to_date:
            try:
                from_d = datetime.datetime.strptime(from_date, "%Y-%m-%d").date()
                to_d = datetime.datetime.strptime(to_date, "%Y-%m-%d").date()
            except ValueError:
                from_d = to_d = None

            if from_d and to_d and journal_df is not None and not journal_df.empty:
                type_lookup = dict(zip(balances_df.get("Account Name", []), balances_df.get("Type", [])))
                range_rev, range_exp = {}, {}
                for _, row in journal_df.iterrows():
                    acc_name = row.get("account_name")
                    acc_type = type_lookup.get(acc_name)
                    if acc_type not in ("Revenue", "Expense"):
                        continue
                    date_str = str(row.get("entry_date") or "")[:10]
                    try:
                        d = datetime.datetime.strptime(date_str, "%Y-%m-%d").date()
                    except ValueError:
                        continue
                    if not (from_d <= d <= to_d):
                        continue
                    dr = float(row.get("debit") or 0)
                    cr = float(row.get("credit") or 0)
                    if acc_type == "Revenue":
                        range_rev[acc_name] = range_rev.get(acc_name, 0.0) + (cr - dr)
                    else:
                        range_exp[acc_name] = range_exp.get(acc_name, 0.0) + (dr - cr)

                range_revenue_rows = [{"name": k, "amount": v} for k, v in sorted(range_rev.items())]
                range_expense_rows = [{"name": k, "amount": v} for k, v in sorted(range_exp.items())]
                range_total_revenue = sum(range_rev.values())
                range_total_expense = sum(range_exp.values())

                custom_range.update({
                    "active": True,
                    "revenue_rows": range_revenue_rows,
                    "expense_rows": range_expense_rows,
                    "total_revenue": range_total_revenue,
                    "total_expense": range_total_expense,
                    "net_profit": range_total_revenue - range_total_expense,
                })

        return {
            "exists": True,
            "revenue_rows": revenue_rows,
            "expense_rows": expense_rows,
            "total_revenue": total_revenue,
            "total_expense": total_expense,
            "net_profit": net_profit,
            "monthly_rows": monthly_rows,
            "periods": periods,
            "custom_range": custom_range,
        }
