"""
M&M Beverage - Web Edition
-----------------------------------------
Flask web application version of the original Tkinter desktop software.
All business logic (double-entry bookkeeping rules, account codes,
inventory/sales rules, invoice generation) is unchanged - see core.py.

New in the web version:
  - Runs in the browser instead of a desktop window
  - Every time data is saved, an Excel workbook backup is automatically
    refreshed at backups/MM_Data_Backup.xlsx
"""

import io
import os
import secrets
import datetime
import functools

from flask import (
    Flask, render_template, request, redirect, url_for,
    session, jsonify, send_file, flash
)
from werkzeug.security import generate_password_hash, check_password_hash

from core import (
    DatabaseEngine, StockSellEngine, ExcelBackup, ProfitLossReport, BalanceSheetReport,
    SALES_REVENUE_CODE, SALES_CLEARING_CODE, STOCK_LEDGER_NAME, STOCK_CLEARING_NAME,
    PROTECTED_LEDGER_CODES
)

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
INSTANCE_DIR = os.path.join(BASE_DIR, "instance")
SECRET_KEY_PATH = os.path.join(INSTANCE_DIR, "secret.key")


def _load_or_create_secret_key():
    """Every install gets its own random session-signing key instead of a
    hardcoded one shipped in source control. Generated once and persisted
    on disk so existing logged-in sessions survive app restarts."""
    os.makedirs(INSTANCE_DIR, exist_ok=True)
    if os.path.exists(SECRET_KEY_PATH):
        with open(SECRET_KEY_PATH, "r") as f:
            key = f.read().strip()
            if key:
                return key
    key = secrets.token_hex(32)
    with open(SECRET_KEY_PATH, "w") as f:
        f.write(key)
    return key


app = Flask(__name__)
app.secret_key = _load_or_create_secret_key()
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    PERMANENT_SESSION_LIFETIME=datetime.timedelta(hours=8),
)

db = DatabaseEngine()
stock = StockSellEngine()
backup = ExcelBackup(db, stock)
profit_loss = ProfitLossReport()
balance_sheet = BalanceSheetReport(db)

SYSTEM_RESERVED = ["Bank Account", "Petty Cash", "Capital"]

# Ledger Classification Update: full list of account types any ledger head
# (including Bank Account / Petty Cash / Capital) can be re-classified to.
LEDGER_TYPE_OPTIONS = ["Asset", "Liability", "Equity", "Revenue", "Expense"]

# Single-user login hardening: lock the account out for a cooldown period
# after too many wrong-password attempts in a row.
MAX_LOGIN_ATTEMPTS = 5
LOCKOUT_MINUTES = 15

# Run one backup at startup so the workbook exists immediately.
try:
    backup.sync_all()
except Exception:
    pass


def login_required(view):
    @functools.wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("logged_in"):
            return redirect(url_for("login"))
        return view(*args, **kwargs)
    return wrapped


@app.before_request
def _csrf_protect():
    """Lightweight CSRF guard for every state-changing POST request.
    A per-session token is issued at login and must be echoed back on
    every POST; requests missing or mismatching it are rejected. GET
    requests (including the Excel backup download) are read-only and
    are not affected."""
    if request.method != "POST" or request.endpoint == "do_login":
        return None
    token = session.get("csrf_token")
    sent = request.form.get("csrf_token", "")
    if not token or not sent or not secrets.compare_digest(token, sent):
        return jsonify(success=False, message="Your session security token expired. Please refresh the page and try again."), 400
    return None


def sync_backup():
    """Refresh the Excel backup workbook. Never let a backup failure
    break the actual save operation the user is waiting on."""
    try:
        backup.sync_all()
    except Exception as e:
        print("Excel backup failed:", e)


def _post_sale_to_sales_revenue(bill_no, date, gross_total):
    """Automatically links a completed Sales & Invoicing sale to the Sales
    Revenue ledger (Dashboard -> Account Ledger -> Categories) with no
    manual entry required. Never let this break the sale the user is
    already waiting on."""
    try:
        db.post_double_entry(
            f"Automatic Sales Revenue Posting: Invoice #{bill_no}",
            bill_no, date, SALES_CLEARING_CODE, SALES_REVENUE_CODE, gross_total
        )
    except Exception as e:
        print("Sales Revenue auto-posting failed:", e)


def _post_outstanding_receivable(bill_no, date, client_name, remaining_balance):
    """Payment Status Enhancement: when a Sales Invoice is only partially
    paid, the unpaid portion is automatically moved out of the generic
    'Assets' sales-clearing account and into a dedicated per-customer
    receivable ledger head, so it is clearly recorded as an outstanding
    amount owed by that customer and can be tracked down for recovery
    later (Dashboard -> Account Ledger -> 'Receivable - <Customer>').
    This is a supplementary re-classification entry only - it never
    changes the original Sales Revenue posting (the full invoice amount
    is still recognised as revenue exactly as before), so existing
    accounting logic is completely unaffected for invoices that are
    fully paid. Never let this break the sale the user is already
    waiting on."""
    try:
        ledger_name, receivable_code = db.get_or_create_receivable_ledger(client_name)
        db.post_double_entry(
            f"Outstanding Balance Receivable: Invoice #{bill_no} ({client_name})",
            bill_no, date, receivable_code, SALES_CLEARING_CODE, remaining_balance
        )
    except Exception as e:
        print("Outstanding receivable auto-posting failed:", e)


def _post_stock_movement(description, reference, date, amount, direction):
    """Automatically links Inventory & Stock module activity (restock
    intake and completed sales) to the Stock ledger (Dashboard -> Account
    Ledger -> Categories) with no manual entry required, the same way
    completed sales are linked to Sales Revenue above. 'Stock' is a
    user-created ledger head rather than a guaranteed default account, so
    its code is looked up by name at post time; if it (or the shared
    'Assets' clearing account) has been removed, this silently no-ops
    instead of breaking the inventory action the user is waiting on.
    direction='in' (restock, stock value increases) debits Stock;
    direction='out' (sale, stock value decreases) credits Stock."""
    try:
        if amount <= 0:
            return
        balances = db.get_ledger_balances()
        stock_code = balances.get(STOCK_LEDGER_NAME, {}).get("code")
        clearing_code = balances.get(STOCK_CLEARING_NAME, {}).get("code")
        if not stock_code or not clearing_code:
            return
        if direction == "in":
            db.post_double_entry(description, reference, date, stock_code, clearing_code, amount)
        else:
            db.post_double_entry(description, reference, date, clearing_code, stock_code, amount)
    except Exception as e:
        print("Stock Ledger auto-posting failed:", e)


# ---------------------------------------------------------------------
# AUTH
# ---------------------------------------------------------------------
@app.route("/", methods=["GET"])
def login():
    if session.get("logged_in"):
        return redirect(url_for("app_shell"))
    return render_template("login.html", error=None)


@app.route("/login", methods=["POST"])
def do_login():
    username = request.form.get("username", "").strip()
    password = request.form.get("password", "")

    locked_until_raw = db.get_setting("login_locked_until", "")
    if locked_until_raw:
        try:
            locked_until = datetime.datetime.fromisoformat(locked_until_raw)
        except ValueError:
            locked_until = None
        if locked_until and datetime.datetime.utcnow() < locked_until:
            remaining = int((locked_until - datetime.datetime.utcnow()).total_seconds() // 60) + 1
            return render_template("login.html", error=f"Too many failed attempts. Try again in {remaining} minute(s).")

    if username == "admin" and check_password_hash(db.get_password_hash(), password):
        db.set_setting("login_fail_count", "0")
        db.set_setting("login_locked_until", "")
        session.clear()
        session.permanent = True
        session["logged_in"] = True
        session["csrf_token"] = secrets.token_hex(16)
        session["invoice_items"] = []
        return redirect(url_for("app_shell"))

    fails = int(db.get_setting("login_fail_count", "0") or "0") + 1
    if fails >= MAX_LOGIN_ATTEMPTS:
        lock_time = datetime.datetime.utcnow() + datetime.timedelta(minutes=LOCKOUT_MINUTES)
        db.set_setting("login_locked_until", lock_time.isoformat())
        db.set_setting("login_fail_count", "0")
        return render_template("login.html", error=f"Too many failed attempts. Account locked for {LOCKOUT_MINUTES} minutes.")

    db.set_setting("login_fail_count", str(fails))
    return render_template("login.html", error="INVALID PASSWORD")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


# ---------------------------------------------------------------------
# APP SHELL
# ---------------------------------------------------------------------
@app.route("/app")
@login_required
def app_shell():
    if not session.get("csrf_token"):
        session["csrf_token"] = secrets.token_hex(16)
    return render_template("shell.html", csrf_token=session["csrf_token"], theme=db.get_theme())


# ---------------------------------------------------------------------
# VIEW PARTIALS (server-rendered fragments, loaded via fetch)
# ---------------------------------------------------------------------
@app.route("/view/dashboard")
@login_required
def view_dashboard():
    balances = db.get_ledger_balances()
    top_three = []
    for title, key, desc in [
        ("Capital Account", "Capital", "Capital Investment (Equity)"),
        ("Bank Account", "Bank Account", "Asset / Liquid Bank Cash"),
        ("Petty Cash", "Petty Cash", "Asset / Operational Vault"),
    ]:
        data = balances.get(key, {"dr": 0.0, "cr": 0.0, "code": "", "type": ""})
        top_three.append({
            "title": title, "key": key, "desc": desc, "dr": data["dr"], "cr": data["cr"],
            "code": data.get("code", ""), "type": data.get("type", ""),
        })

    other_accounts = [
        {
            "name": name,
            **info,
            "protected": info.get("code") in PROTECTED_LEDGER_CODES or name == STOCK_LEDGER_NAME,
        }
        for name, info in balances.items() if name not in SYSTEM_RESERVED
    ]

    return render_template("partials/dashboard.html", top_three=top_three, other_accounts=other_accounts,
                            stock_ledger_name=STOCK_LEDGER_NAME, ledger_types=LEDGER_TYPE_OPTIONS)


@app.route("/view/cash/<account_type>")
@login_required
def view_cash(account_type):
    if account_type not in ("Petty Cash", "Bank Account"):
        return "Invalid account", 404
    balances = db.get_ledger_balances()
    acc = balances[account_type]
    curr_bal = acc["dr"] - acc["cr"]
    all_accounts = [a for a in balances.keys() if a != account_type and a != "Capital"]
    entries = db.get_account_ledger_entries_with_ids(account_type)
    today = datetime.date.today().strftime("%Y-%m-%d")
    acc_code = acc.get("code")
    acc_type = acc.get("type")
    return render_template("partials/cash.html", account_type=account_type, curr_bal=curr_bal,
                            acc=acc, all_accounts=all_accounts, entries=entries, today=today,
                            acc_code=acc_code, acc_type=acc_type, ledger_types=LEDGER_TYPE_OPTIONS)


@app.route("/view/capital")
@login_required
def view_capital():
    balances = db.get_ledger_balances()
    cap = balances.get("Capital", {"dr": 0.0, "cr": 0.0})
    cap_bal = cap["cr"] - cap["dr"]
    vault_accounts = [a for a in ["Bank Account", "Petty Cash"] if a in balances]
    entries = db.get_account_ledger_entries_with_ids("Capital")
    today = datetime.date.today().strftime("%Y-%m-%d")
    return render_template("partials/capital.html", cap_bal=cap_bal, cap=cap,
                            vault_accounts=vault_accounts, entries=entries, today=today,
                            ledger_types=LEDGER_TYPE_OPTIONS)


@app.route("/view/salesrevenue")
@login_required
def view_salesrevenue():
    balances = db.get_ledger_balances()
    sr = balances.get("Sales Revenue", {"dr": 0.0, "cr": 0.0, "code": SALES_REVENUE_CODE})
    sr_bal = sr["cr"] - sr["dr"]
    vault_accounts = [a for a in ["Bank Account", "Petty Cash"] if a in balances]
    entries = db.get_account_ledger_entries_with_ids("Sales Revenue")
    today = datetime.date.today().strftime("%Y-%m-%d")
    sales_totals = stock.get_sales_totals()
    raw_sales_rows = stock.get_sales_log_rows()

    # Outstanding Balance Aging: tag every itemized sales line with how
    # many days its invoice has been outstanding (and which aging bucket
    # that falls into) purely for display in the Sales List, using the
    # exact same buckets as the dedicated Outstanding Receivables Aging
    # panel below. Only lines with a remaining balance get a bucket.
    sales_rows = []
    for bill_no, date, city, client_name, size, qty, rate, amount, amount_received, remaining_balance in raw_sales_rows:
        balance = remaining_balance if remaining_balance is not None else 0.0
        days_outstanding, bucket = (None, None)
        if balance > 0.0001:
            days_outstanding, bucket = _aging_bucket(date)
        sales_rows.append({
            "bill_no": bill_no, "date": date, "city": city, "client_name": client_name,
            "size": size, "qty": qty, "rate": rate, "amount": amount,
            "amount_received": amount_received, "remaining_balance": remaining_balance,
            "days_outstanding": days_outstanding, "bucket": bucket,
        })

    receivables_aging = stock.get_receivables_aging()

    return render_template("partials/salesrevenue.html", sr_bal=sr_bal, sr=sr,
                            vault_accounts=vault_accounts, entries=entries, today=today,
                            sales_totals=sales_totals, sales_rows=sales_rows,
                            receivables_aging=receivables_aging,
                            ledger_types=LEDGER_TYPE_OPTIONS)


@app.route("/view/stockledger")
@login_required
def view_stockledger():
    balances = db.get_ledger_balances()
    sl = balances.get(STOCK_LEDGER_NAME, {"dr": 0.0, "cr": 0.0, "code": ""})
    sl_bal = sl["dr"] - sl["cr"]
    entries = db.get_account_ledger_entries_with_ids(STOCK_LEDGER_NAME)
    inv_rows = stock.get_inventory_rows()
    low_stock = stock.get_low_stock()
    stock_valuation = stock.get_stock_valuation()
    return render_template("partials/stockledger.html", sl_bal=sl_bal, sl=sl,
                            entries=entries, inv_rows=inv_rows, low_stock=low_stock,
                            stock_valuation=stock_valuation, ledger_types=LEDGER_TYPE_OPTIONS)


@app.route("/view/ledger/<name>")
@login_required
def view_ledger(name):
    balances = db.get_ledger_balances()
    if name not in balances:
        return "Not found", 404
    info = balances[name]
    bal_val = info["dr"] - info["cr"] if info["type"] in ["Asset", "Expense"] else info["cr"] - info["dr"]
    entries = db.get_account_ledger_entries_with_ids(name)
    name_locked = info.get("code") in PROTECTED_LEDGER_CODES or name == STOCK_LEDGER_NAME
    return render_template("partials/ledger.html", name=name, info=info, bal_val=bal_val, entries=entries,
                            name_locked=name_locked, ledger_types=LEDGER_TYPE_OPTIONS)


def _aging_bucket(date_str, today=None):
    """Shared by the Sales Revenue itemized list and the Outstanding
    Receivables Aging summary: works out how many days ago an invoice
    date was, and which standard receivables-aging period that falls
    into (Current 0-30 / 31-60 / 61-90 / 90+ days). Returns
    (days_outstanding, bucket_label); returns (0, None) if the date
    can't be parsed."""
    today = today or datetime.date.today()
    try:
        d = datetime.datetime.strptime((date_str or "")[:10], "%Y-%m-%d").date()
    except ValueError:
        return 0, None
    days = (today - d).days
    if days <= 30:
        bucket = "Current (0-30 Days)"
    elif days <= 60:
        bucket = "31-60 Days"
    elif days <= 90:
        bucket = "61-90 Days"
    else:
        bucket = "90+ Days"
    return max(days, 0), bucket


def _valid_date(s):
    try:
        datetime.datetime.strptime(s, "%Y-%m-%d")
        return True
    except ValueError:
        return False


def _resolve_reports_date_filter(from_date, to_date):
    """Shared by the Reports view and its Save As PDF export so both apply
    the exact same From/To validation rules and produce identical figures
    for a given range."""
    date_filter_active = False
    date_filter_error = None
    if from_date or to_date:
        if not (from_date and to_date):
            date_filter_error = "Please select both a From date and a To date."
        elif not (_valid_date(from_date) and _valid_date(to_date)):
            date_filter_error = "Invalid date format."
        elif from_date > to_date:
            date_filter_error = "The From date must be on or before the To date."
        else:
            date_filter_active = True
    return date_filter_active, date_filter_error


def _compute_trial_balance(from_date, to_date, date_filter_active):
    # Trial balance: each ledger head (Bank, Petty Cash, and every other
    # account) shows a single net balance figure — its debit total minus
    # its credit total — placed on the Dr side if positive or the Cr side
    # if negative. This is the standard trial balance presentation (not
    # the raw double-entry journal, which always shows equal gross Dr/Cr
    # movement by construction). Because a properly balanced ledger's net
    # balances always sum to zero, the Dr and Cr column totals below still
    # tie out to the same figure.
    if date_filter_active:
        balances = db.get_ledger_balances(from_date, to_date)
    else:
        balances = db.get_ledger_balances()

    trial_rows = []
    total_dr = 0.0
    total_cr = 0.0
    for name, info in balances.items():
        net = info["dr"] - info["cr"]
        dr_bal = net if net >= 0 else 0.0
        cr_bal = -net if net < 0 else 0.0
        total_dr += dr_bal
        total_cr += cr_bal
        trial_rows.append({
            "code": info["code"], "name": name, "type": info["type"],
            "dr_bal": dr_bal, "cr_bal": cr_bal,
        })
    trial_rows.sort(key=lambda r: r["code"])
    return trial_rows, total_dr, total_cr


@app.route("/view/reports")
@login_required
def view_reports():
    # Optional manual From-To date range filter for this report. When both
    # dates are supplied (and valid) the trial balance below is computed
    # only from journal entries within that inclusive range; otherwise the
    # report falls back to the existing all-time behavior unchanged.
    from_date = (request.args.get("from_date") or "").strip()
    to_date = (request.args.get("to_date") or "").strip()

    date_filter_active, date_filter_error = _resolve_reports_date_filter(from_date, to_date)
    trial_rows, total_dr, total_cr = _compute_trial_balance(from_date, to_date, date_filter_active)

    return render_template(
        "partials/reports.html", trial_rows=trial_rows, total_dr=total_dr, total_cr=total_cr,
        from_date=from_date, to_date=to_date,
        date_filter_active=date_filter_active, date_filter_error=date_filter_error,
    )


@app.route("/view/profitloss")
@login_required
def view_profitloss():
    # Ensure the Excel backup file on disk reflects the latest saved data
    # before reading it back in — the P&L module never reads from SQLite
    # directly, only from the .xlsx workbook, per the existing backup
    # architecture.
    sync_backup()
    from_date = (request.args.get("from_date") or "").strip()
    to_date = (request.args.get("to_date") or "").strip()
    date_filter_active, date_filter_error = _resolve_reports_date_filter(from_date, to_date)
    report = profit_loss.generate(from_date if date_filter_active else None, to_date if date_filter_active else None)
    return render_template(
        "partials/profitloss.html", report=report,
        from_date=from_date, to_date=to_date,
        date_filter_active=date_filter_active, date_filter_error=date_filter_error,
    )


@app.route("/view/balancesheet")
@login_required
def view_balancesheet():
    report = balance_sheet.generate()
    return render_template("partials/balancesheet.html", report=report)


def _pdf_styles():
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('MMTitle', fontName='Helvetica-Bold', fontSize=17, leading=21, alignment=1, textColor=colors.HexColor('#002b5c'))
    sub_style = ParagraphStyle('MMSub', fontName='Helvetica', fontSize=10, leading=13, alignment=1, textColor=colors.HexColor('#555555'))
    section_style = ParagraphStyle('MMSection', fontName='Helvetica-Bold', fontSize=11.5, leading=15, textColor=colors.HexColor('#004080'), spaceBefore=10, spaceAfter=4)
    return styles, title_style, sub_style, section_style


def _pdf_totals_table_style():
    return TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#004080')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9.5),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 6),
        ('TOPPADDING', (0, 0), (-1, 0), 6),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#dddddd')),
        ('ALIGN', (-2, 0), (-1, -1), 'RIGHT'),
        ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
        ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#f0f4f8')),
    ])


@app.route("/action/balancesheet/save", methods=["GET"])
@login_required
def action_balancesheet_save():
    """Balance Sheet 'Save As' — exports the exact figures shown on the
    Balance Sheet screen as a properly formatted PDF, laid out per
    standard British ('vertical'/narrative) balance sheet conventions:
    Fixed Assets, Current Assets less Current Liabilities to give Net
    Current Assets, less Long-term Liabilities to give Net Assets,
    financed by Capital & Reserves plus Net Profit for the period."""
    if not REPORTLAB_AVAILABLE:
        return jsonify(success=False, message="PDF export is unavailable on this server (reportlab not installed)."), 500

    report = balance_sheet.generate()
    styles, title_style, sub_style, section_style = _pdf_styles()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter, topMargin=36, bottomMargin=36)
    story = []

    story.append(Paragraph("M&amp;M BEVERAGE", title_style))
    story.append(Paragraph("Balance Sheet (British Format)", sub_style))
    story.append(Paragraph(f"As at {datetime.date.today().strftime('%d %B %Y')}", sub_style))
    story.append(Spacer(1, 14))

    def section_table(rows, dr_col=True):
        data = [["Code", "Ledger Head", "Amount (Rs.)"]]
        for r in rows:
            data.append([r["code"], r["name"], f"{r['amount']:,.2f}"])
        if not rows:
            data.append(["—", "None recorded", "0.00"])
        t = Table(data, colWidths=[60, 300, 110])
        t.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#e8eef5')),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, -1), 9.5),
            ('GRID', (0, 0), (-1, -1), 0.4, colors.HexColor('#dddddd')),
            ('ALIGN', (2, 0), (2, -1), 'RIGHT'),
        ]))
        return t

    def total_line(label, amount, bold=True):
        style = ParagraphStyle('MMTotalLine', fontName='Helvetica-Bold' if bold else 'Helvetica', fontSize=10.5, alignment=2)
        story.append(Paragraph(f"{label}: Rs. {amount:,.2f}", style))

    story.append(Paragraph("Fixed Assets", section_style))
    story.append(section_table(report["fixed_assets"]))
    total_line("Total Fixed Assets", report["total_fixed_assets"])
    story.append(Spacer(1, 8))

    story.append(Paragraph("Current Assets", section_style))
    story.append(section_table(report["current_assets"]))
    total_line("Total Current Assets", report["total_current_assets"])
    story.append(Spacer(1, 8))

    story.append(Paragraph("Current Liabilities", section_style))
    story.append(section_table(report["current_liabilities"]))
    total_line("Total Current Liabilities", report["total_current_liabilities"])
    story.append(Spacer(1, 10))

    total_line("Net Current Assets (Current Assets less Current Liabilities)", report["net_current_assets"])
    total_line("Total Assets less Current Liabilities", report["total_assets_less_current_liabilities"])
    story.append(Spacer(1, 8))

    story.append(Paragraph("Long-term Liabilities", section_style))
    story.append(section_table(report["longterm_liabilities"]))
    total_line("Total Long-term Liabilities", report["total_longterm_liabilities"])
    story.append(Spacer(1, 10))

    total_line("NET ASSETS", report["net_assets"])
    story.append(Spacer(1, 10))

    story.append(Paragraph("Financed By: Capital &amp; Reserves", section_style))
    story.append(section_table(report["capital_rows"]))
    total_line("Total Capital", report["total_capital"])
    total_line(
        "Add: Net Profit for the Period" if report["net_profit"] >= 0 else "Less: Net Loss for the Period",
        report["net_profit"]
    )
    total_line("Total Capital Employed", report["total_capital_employed"])
    story.append(Spacer(1, 12))

    check_style = ParagraphStyle('MMCheck', fontName='Helvetica-Bold', fontSize=10.5, alignment=1,
                                  textColor=colors.HexColor('#1a7f37') if report["is_balanced"] else colors.HexColor('#b42318'))
    story.append(Paragraph(
        "BALANCED - Net Assets equal Capital Employed" if report["is_balanced"] else "OUT OF BALANCE - please review journal entries",
        check_style
    ))

    doc.build(story)
    buf.seek(0)
    filename = f"MM_Beverage_BalanceSheet_{datetime.date.today().strftime('%Y%m%d')}.pdf"
    return send_file(buf, as_attachment=True, download_name=filename, mimetype="application/pdf")


@app.route("/action/profitloss/save", methods=["GET"])
@login_required
def action_profitloss_save():
    """Profit & Loss 'Save As' — exports a properly formatted PDF laid out
    per standard British ('Trading and Profit and Loss Account')
    conventions: Turnover (Revenue) less Expenses gives the Net Profit or
    Net Loss for the period. Honours the same manual From/To date range
    selected on the Profit & Loss screen (or the all-time figures already
    shown there, if no range is set), so the PDF always matches exactly
    what's on screen."""
    if not REPORTLAB_AVAILABLE:
        return jsonify(success=False, message="PDF export is unavailable on this server (reportlab not installed)."), 500

    sync_backup()
    from_date = (request.args.get("from_date") or "").strip()
    to_date = (request.args.get("to_date") or "").strip()
    date_filter_active, date_filter_error = _resolve_reports_date_filter(from_date, to_date)
    if date_filter_error:
        return jsonify(success=False, message=date_filter_error), 400

    report = profit_loss.generate(from_date if date_filter_active else None, to_date if date_filter_active else None)
    if not report.get("exists"):
        return jsonify(success=False, message="No Excel backup file was found yet — save at least one transaction first."), 400

    if date_filter_active:
        revenue_rows = report["custom_range"]["revenue_rows"]
        expense_rows = report["custom_range"]["expense_rows"]
        total_revenue = report["custom_range"]["total_revenue"]
        total_expense = report["custom_range"]["total_expense"]
        net_profit = report["custom_range"]["net_profit"]
    else:
        revenue_rows = report["revenue_rows"]
        expense_rows = report["expense_rows"]
        total_revenue = report["total_revenue"]
        total_expense = report["total_expense"]
        net_profit = report["net_profit"]

    styles, title_style, sub_style, section_style = _pdf_styles()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter, topMargin=36, bottomMargin=36)
    story = []

    story.append(Paragraph("M&amp;M BEVERAGE", title_style))
    story.append(Paragraph("Trading and Profit and Loss Account (British Format)", sub_style))
    if date_filter_active:
        from_disp = datetime.datetime.strptime(from_date, "%Y-%m-%d").strftime("%d %B %Y")
        to_disp = datetime.datetime.strptime(to_date, "%Y-%m-%d").strftime("%d %B %Y")
        story.append(Paragraph(f"For the period {from_disp} to {to_disp}", sub_style))
    else:
        story.append(Paragraph("For the period ended " + datetime.date.today().strftime("%d %B %Y") + " (All-Time)", sub_style))
    story.append(Paragraph(f"Generated {datetime.date.today().strftime('%d %B %Y')}", sub_style))
    story.append(Spacer(1, 14))

    def line_items_table(rows):
        data = [["Ledger Head", "Amount (Rs.)"]]
        for r in rows:
            data.append([r["name"], f"{r['amount']:,.2f}"])
        if not rows:
            data.append(["None recorded", "0.00"])
        t = Table(data, colWidths=[350, 120])
        t.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#e8eef5')),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, -1), 9.5),
            ('GRID', (0, 0), (-1, -1), 0.4, colors.HexColor('#dddddd')),
            ('ALIGN', (1, 0), (1, -1), 'RIGHT'),
        ]))
        return t

    def total_line(label, amount, bold=True):
        style = ParagraphStyle('MMTotalLinePL', fontName='Helvetica-Bold' if bold else 'Helvetica', fontSize=10.5, alignment=2)
        story.append(Paragraph(f"{label}: Rs. {amount:,.2f}", style))

    story.append(Paragraph("Turnover (Sales / Revenue)", section_style))
    story.append(line_items_table(revenue_rows))
    total_line("Total Turnover", total_revenue)
    story.append(Spacer(1, 10))

    story.append(Paragraph("Less: Expenses", section_style))
    story.append(line_items_table(expense_rows))
    total_line("Total Expenses", total_expense)
    story.append(Spacer(1, 12))

    result_style = ParagraphStyle(
        'MMPLResult', fontName='Helvetica-Bold', fontSize=12.5, alignment=2,
        textColor=colors.HexColor('#1a7f37') if net_profit >= 0 else colors.HexColor('#b42318')
    )
    label = "NET PROFIT FOR THE PERIOD" if net_profit >= 0 else "NET LOSS FOR THE PERIOD"
    story.append(Paragraph(f"{label}: Rs. {abs(net_profit):,.2f}", result_style))

    doc.build(story)
    buf.seek(0)
    range_tag = f"{from_date}_to_{to_date}" if date_filter_active else "all_time"
    filename = f"MM_Beverage_ProfitLoss_{range_tag}.pdf"
    return send_file(buf, as_attachment=True, download_name=filename, mimetype="application/pdf")


@app.route("/action/reports/save", methods=["GET"])
@login_required
def action_reports_save():
    """Reports (Trial Balance) 'Save As' — exports the currently selected
    From/To date range (or the all-time report, if no range is set) as a
    PDF, using the exact same figures the Reports screen shows."""
    if not REPORTLAB_AVAILABLE:
        return jsonify(success=False, message="PDF export is unavailable on this server (reportlab not installed)."), 500

    from_date = (request.args.get("from_date") or "").strip()
    to_date = (request.args.get("to_date") or "").strip()
    date_filter_active, date_filter_error = _resolve_reports_date_filter(from_date, to_date)
    if date_filter_error:
        return jsonify(success=False, message=date_filter_error), 400

    trial_rows, total_dr, total_cr = _compute_trial_balance(from_date, to_date, date_filter_active)

    styles, title_style, sub_style, section_style = _pdf_styles()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter, topMargin=36, bottomMargin=36)
    story = []

    story.append(Paragraph("M&amp;M BEVERAGE", title_style))
    story.append(Paragraph("Trial Balance Report", sub_style))
    if date_filter_active:
        story.append(Paragraph(f"For the period {from_date} to {to_date}", sub_style))
    else:
        story.append(Paragraph("All-time (no date range selected)", sub_style))
    story.append(Paragraph(f"Generated {datetime.date.today().strftime('%d %B %Y')}", sub_style))
    story.append(Spacer(1, 16))

    data = [["Code", "Ledger Head", "Type", "Debit (Dr) Rs.", "Credit (Cr) Rs."]]
    for r in trial_rows:
        data.append([
            r["code"], r["name"], r["type"],
            f"{r['dr_bal']:,.2f}" if r["dr_bal"] else "—",
            f"{r['cr_bal']:,.2f}" if r["cr_bal"] else "—",
        ])
    data.append(["", "", "", f"{total_dr:,.2f}", f"{total_cr:,.2f}"])
    if len(data) == 2:
        data.insert(1, ["—", "No ledger heads found", "", "0.00", "0.00"])

    t = Table(data, colWidths=[55, 195, 75, 90, 90])
    t.setStyle(_pdf_totals_table_style())
    story.append(t)

    doc.build(story)
    buf.seek(0)
    range_tag = f"{from_date}_to_{to_date}" if date_filter_active else "all_time"
    filename = f"MM_Beverage_TrialBalance_{range_tag}.pdf"
    return send_file(buf, as_attachment=True, download_name=filename, mimetype="application/pdf")


@app.route("/view/settings")
@login_required
def view_settings():
    return render_template("partials/settings.html", theme=db.get_theme())


@app.route("/action/settings/password", methods=["POST"])
@login_required
def action_settings_password():
    old_password = request.form.get("old_password", "")
    new_password = request.form.get("new_password", "")
    confirm_password = request.form.get("confirm_password", "")

    if not check_password_hash(db.get_password_hash(), old_password):
        return jsonify(success=False, message="Current password is incorrect."), 400
    if len(new_password) < 6:
        return jsonify(success=False, message="New password must be at least 6 characters long."), 400
    if new_password != confirm_password:
        return jsonify(success=False, message="New password and confirmation do not match."), 400
    if new_password == old_password:
        return jsonify(success=False, message="New password must be different from the current password."), 400

    db.set_password(generate_password_hash(new_password))
    return jsonify(success=True, message="Password updated successfully. Use your new password next time you sign in.")


@app.route("/action/settings/theme", methods=["POST"])
@login_required
def action_settings_theme():
    theme = request.form.get("theme", "light")
    db.set_theme(theme)
    return jsonify(success=True, message=f"{theme.capitalize()} mode saved.")


@app.route("/view/inventory")
@login_required
def view_inventory():
    inv_rows = stock.get_inventory_rows()
    low_stock = stock.get_low_stock()
    items = session.get("invoice_items", [])
    gross_total = sum(i["amount"] for i in items)
    today = datetime.date.today().strftime("%Y-%m-%d")

    # Multi-Product Invoice UI: the "Products In This Invoice" table on the
    # Sales & Invoicing screen now lists each queued line item exactly as
    # it was added (rather than aggregated per fixed carton size), so a
    # customer can buy several different carton sizes - or the same size
    # added more than once - in a single invoice, with each line editable/
    # removable independently by its position (index) in invoice_items.
    # This is a display-only change - invoice_items itself, and everything
    # that reads it (Add Item, Save/Print, commit_sales_to_database), is
    # untouched.

    # Current Invoice Data (invoice history): purely a read-only, display-
    # side aggregation of the already-saved Sales Ledger rows
    # (get_sales_ledger_rows - unchanged, existing query) grouped by their
    # shared Bill No, so each previously saved invoice appears as ONE row
    # with a combined summary of every carton size/quantity purchased on
    # it. Does not touch the database, sales_logs table, or the Sales
    # Ledger sheet written to the Excel backup - it only changes how that
    # same underlying data is grouped for display on this screen.
    ledger_rows = stock.get_sales_ledger_rows()
    invoice_history = {}
    bill_order = []
    for bill_no, ldate, client_name, size, qty, rate, amount, amount_received, remaining_balance in ledger_rows:
        if bill_no not in invoice_history:
            invoice_history[bill_no] = {
                "bill_no": bill_no, "date": ldate, "client_name": client_name,
                "products": [], "total_cartons": 0, "total_qty": 0, "gross_total": 0.0,
                "amount_paid": amount_received, "remaining_balance": remaining_balance,
            }
            bill_order.append(bill_no)
        entry = invoice_history[bill_no]
        entry["products"].append(f"{size} × {qty}")
        entry["total_cartons"] += 1
        entry["total_qty"] += qty
        entry["gross_total"] += amount or 0.0

    invoice_history_rows = []
    for bill_no in reversed(bill_order):
        entry = invoice_history[bill_no]
        amount_paid = entry["amount_paid"] if entry["amount_paid"] is not None else entry["gross_total"]
        remaining_balance = entry["remaining_balance"] if entry["remaining_balance"] is not None else 0.0
        invoice_history_rows.append({
            "date": entry["date"], "client_name": entry["client_name"], "bill_no": bill_no,
            "product_details": ", ".join(entry["products"]),
            "total_cartons": entry["total_cartons"], "total_qty": entry["total_qty"],
            "gross_total": entry["gross_total"], "amount_paid": amount_paid,
            "remaining_balance": remaining_balance,
            "fully_paid": remaining_balance <= 0,
        })

    return render_template(
        "partials/inventory.html",
        inv_rows=inv_rows, low_stock=low_stock, carton_sizes=StockSellEngine.CARTON_SIZES,
        items=items, gross_total=gross_total, today=today,
        invoice_history_rows=invoice_history_rows
    )


# ---------------------------------------------------------------------
# ACCOUNTS / LEDGER ACTIONS
# ---------------------------------------------------------------------
@app.route("/action/ledger/add", methods=["POST"])
@login_required
def action_ledger_add():
    name = request.form.get("name", "").strip()
    ac_type = request.form.get("type", "Expense")
    if not name:
        return jsonify(success=False, message="Please input a valid name descriptor string."), 400
    try:
        db.add_custom_ledger(name, ac_type)
        sync_backup()
        return jsonify(success=True, message=f"Ledger Head '{name}' successfully initialized inside system engine.")
    except Exception as e:
        return jsonify(success=False, message=f"Failed to initialize account head: {str(e)}"), 400


@app.route("/action/ledger/delete", methods=["POST"])
@login_required
def action_ledger_delete():
    code = request.form.get("code", "")
    success, msg = db.delete_custom_ledger(code)
    if success:
        sync_backup()
    return jsonify(success=success, message=msg)


@app.route("/action/ledger/update", methods=["POST"])
@login_required
def action_ledger_update():
    """Combined Ledger Edit: the Ledger page's single 'Edit' button posts
    here to update BOTH the descriptor name (e.g. 'Food & Refreshment',
    'Fuel Expenses') and the classification (Asset / Liability / Equity /
    Revenue / Expense) for any ledger head in one action. Structural
    system ledger names stay locked server-side (see
    DatabaseEngine.update_ledger) even if a name value is submitted for
    one of them, so the automatic Inventory/Sales linking never breaks."""
    code = request.form.get("code", "").strip()
    name = request.form.get("name", "").strip()
    new_type = request.form.get("type", "").strip()
    if not code or not new_type:
        return jsonify(success=False, message="Ledger code and new classification type are required."), 400
    success, msg = db.update_ledger(code, name, new_type)
    if success:
        sync_backup()
    return jsonify(success=success, message=msg)


@app.route("/action/ledger/update-type", methods=["POST"])
@login_required
def action_ledger_update_type():
    """Ledger Classification Update: works for EVERY ledger head, including
    the structural Bank Account / Petty Cash / Capital accounts and the
    auto-linked Sales Revenue / Stock heads — not just custom ones — so a
    ledger set up under the wrong classification (e.g. Liability instead
    of Expense) can be corrected without deleting and recreating it."""
    code = request.form.get("code", "").strip()
    new_type = request.form.get("type", "").strip()
    if not code or not new_type:
        return jsonify(success=False, message="Ledger code and new classification type are required."), 400
    success, msg = db.update_ledger_type(code, new_type)
    if success:
        sync_backup()
    return jsonify(success=success, message=msg)


@app.route("/action/journal/get", methods=["POST"])
@login_required
def action_journal_get():
    """Returns one journal entry's editable detail (date, description,
    amount) so the front-end 'Edit Entry' modal can be prefilled before
    the user corrects a wrong entry."""
    journal_id = request.form.get("journal_id", "").strip()
    try:
        entry = db.get_journal_entry(int(journal_id))
    except (TypeError, ValueError):
        entry = None
    if not entry:
        return jsonify(success=False, message="Journal entry not found or is not a standard editable entry."), 404
    return jsonify(success=True, entry=entry)


@app.route("/action/journal/update", methods=["POST"])
@login_required
def action_journal_update():
    """Corrects a wrong journal entry's date, description and/or amount in
    place. The debit and credit ledger heads the entry was originally
    posted against are left unchanged — only the figures are fixed."""
    journal_id = request.form.get("journal_id", "").strip()
    date_str = request.form.get("date", "").strip()
    description = request.form.get("description", "").strip()
    amount_s = request.form.get("amount", "").strip()

    if not journal_id or not date_str or not description or not amount_s:
        return jsonify(success=False, message="Date, description and amount are all required."), 400
    try:
        amount = float(amount_s)
    except ValueError:
        return jsonify(success=False, message="Amount must be a valid number."), 400
    if amount <= 0:
        return jsonify(success=False, message="Amount must be greater than zero."), 400

    try:
        success, msg = db.update_journal_entry(int(journal_id), date_str, description, amount)
    except (TypeError, ValueError):
        return jsonify(success=False, message="Invalid journal entry reference."), 400

    if success:
        sync_backup()
    return jsonify(success=success, message=msg)


@app.route("/action/cash", methods=["POST"])
@login_required
def action_cash():
    account_type = request.form.get("account_type")
    direction = request.form.get("direction")  # "in" or "out"
    date = request.form.get("date", "").strip()
    desc = request.form.get("description", "").strip()
    ref = request.form.get("reference", "").strip()
    target_head = request.form.get("target_head", "")
    try:
        amt = float(request.form.get("amount", 0))
    except ValueError:
        return jsonify(success=False, message="Amount parameter must evaluate to a numeric value."), 400

    if amt <= 0:
        return jsonify(success=False, message="Amount parameter must evaluate greater than zero values."), 400
    if not desc or not target_head:
        return jsonify(success=False, message="Required descriptions fields or ledger target reference missing."), 400

    balances = db.get_ledger_balances()
    if account_type not in balances or target_head not in balances:
        return jsonify(success=False, message="Unknown ledger head."), 400

    src_code = balances[account_type]["code"]
    target_code = balances[target_head]["code"]

    try:
        if direction == "in":
            db.post_double_entry(desc, ref, date, src_code, target_code, amt)
        else:
            db.post_double_entry(desc, ref, date, target_code, src_code, amt)
        sync_backup()
        return jsonify(success=True, message="Double-Entry Transaction validated and successfully saved to standard ledger tables!")
    except Exception as e:
        return jsonify(success=False, message=f"Failed to parse operation command sequence: {str(e)}"), 400


@app.route("/action/capital", methods=["POST"])
@login_required
def action_capital():
    direction = request.form.get("direction")  # "in" (injection) or "out" (drawdown)
    date = request.form.get("date", "").strip()
    desc = request.form.get("description", "").strip()
    ref = request.form.get("reference", "").strip()
    vault_head = request.form.get("vault_head", "")
    try:
        amt = float(request.form.get("amount", 0))
    except ValueError:
        return jsonify(success=False, message="Invalid numeric amount."), 400

    if amt <= 0:
        return jsonify(success=False, message="Amount must be greater than zero."), 400
    if not desc:
        return jsonify(success=False, message="Injected capital rationale tracking string data field missing."), 400

    balances = db.get_ledger_balances()
    if "Capital" not in balances or vault_head not in balances:
        return jsonify(success=False, message="Unknown ledger head."), 400

    cap_code = balances["Capital"]["code"]
    vault_code = balances[vault_head]["code"]

    try:
        if direction == "in":
            db.post_double_entry(f"Capital Injection: {desc}", ref, date, vault_code, cap_code, amt)
        else:
            db.post_double_entry(f"Capital Drawdown Reversal: {desc}", ref, date, cap_code, vault_code, amt)
        sync_backup()
        return jsonify(success=True, message="Equity Capital ledger modifications synchronized correctly across database channels.")
    except Exception as e:
        return jsonify(success=False, message=str(e)), 400


@app.route("/action/salesrevenue", methods=["POST"])
@login_required
def action_salesrevenue():
    direction = request.form.get("direction")  # "in" (manual booking) — transfer-out was removed
    date = request.form.get("date", "").strip()
    desc = request.form.get("description", "").strip()
    ref = request.form.get("reference", "").strip()
    vault_head = request.form.get("vault_head", "")
    try:
        amt = float(request.form.get("amount", 0))
    except ValueError:
        return jsonify(success=False, message="Invalid numeric amount."), 400

    if amt <= 0:
        return jsonify(success=False, message="Amount must be greater than zero."), 400
    if not desc:
        return jsonify(success=False, message="Sales revenue rationale tracking string data field missing."), 400
    if direction != "in":
        return jsonify(success=False, message="This action is no longer available."), 400

    balances = db.get_ledger_balances()
    if "Sales Revenue" not in balances or vault_head not in balances:
        return jsonify(success=False, message="Unknown ledger head."), 400

    sr_code = balances["Sales Revenue"]["code"]
    vault_code = balances[vault_head]["code"]

    try:
        db.post_double_entry(f"Sales Revenue Booking: {desc}", ref, date, vault_code, sr_code, amt)
        sync_backup()
        return jsonify(success=True, message="Sales Revenue ledger modifications synchronized correctly across database channels.")
    except Exception as e:
        return jsonify(success=False, message=str(e)), 400


@app.route("/action/journal/delete", methods=["POST"])
@login_required
def action_journal_delete():
    journal_id = request.form.get("journal_id")
    try:
        db.remove_journal_entry(int(journal_id))
        sync_backup()
        return jsonify(success=True, message="Journal entry removed.")
    except Exception as e:
        return jsonify(success=False, message=str(e)), 400


@app.route("/action/wipe", methods=["POST"])
@login_required
def action_wipe():
    db.clear_imported_data()
    sync_backup()
    return jsonify(success=True, message="Dynamic company ledger entries wiped and re-indexed smoothly.")


# ---------------------------------------------------------------------
# INVENTORY / SALES ACTIONS
# ---------------------------------------------------------------------
@app.route("/action/inventory/restock", methods=["POST"])
@login_required
def action_inventory_restock():
    no = request.form.get("inv_no", "").strip()
    dt_val = request.form.get("inv_date", "").strip()
    city = request.form.get("inv_city", "").strip()
    name = request.form.get("inv_name", "").strip()
    size = request.form.get("inv_size", "")
    qty_s = request.form.get("inv_qty", "").strip()
    price_s = request.form.get("inv_price", "").strip()

    if not all([no, dt_val, city, name, qty_s, price_s]):
        return jsonify(success=False, message="All operational input fields must be provided completely!"), 400

    try:
        qty = int(qty_s)
        price = float(price_s)
    except ValueError:
        return jsonify(success=False, message="Quantity must be an Integer number and Price field must evaluate into Numeric values!"), 400

    stock.save_restock_entry(no, dt_val, city, name, size, qty, price)
    _post_stock_movement(
        f"Automatic Stock Ledger Posting: Restock Intake #{no} ({size})",
        no, dt_val, qty * price, "in"
    )
    sync_backup()
    return jsonify(success=True, message=f"Intake record saved! {qty} boxes added smoothly into standard stock databases.")


@app.route("/action/inventory/delete", methods=["POST"])
@login_required
def action_inventory_delete():
    size = request.form.get("size", "").strip()
    if size not in StockSellEngine.CARTON_SIZES:
        return jsonify(success=False, message="Unknown carton size."), 400
    stock.reset_inventory_entry(size)
    sync_backup()
    return jsonify(success=True, message=f"Inventory record for {size} removed and stock counters reset to zero.")


@app.route("/action/invoice/delete-bill", methods=["POST"])
@login_required
def action_invoice_delete_bill():
    """Current Invoice Data 'Delete' action: removes an entire previously
    saved invoice (every carton-size line under that Bill No) from the
    Sales Ledger, restores the stock quantities it had sold, and reverses
    every automatic journal posting that invoice triggered (Sales Revenue
    booking, Stock Ledger movement, and any Outstanding Receivable entry),
    so nothing is left orphaned in the books."""
    bill_no = request.form.get("bill_no", "").strip()
    if not bill_no:
        return jsonify(success=False, message="Invoice number is required."), 400

    success, msg = stock.delete_sale_by_bill_no(bill_no)
    if not success:
        return jsonify(success=False, message=msg), 400

    db.delete_journal_by_reference(bill_no)
    sync_backup()
    return jsonify(success=True, message=msg)


@app.route("/action/invoice/remove-item", methods=["POST"])
@login_required
def action_invoice_remove_item():
    index_s = request.form.get("index", "").strip()
    try:
        index = int(index_s)
    except ValueError:
        return jsonify(success=False, message="Invalid item index."), 400

    items = session.get("invoice_items", [])
    if index < 0 or index >= len(items):
        return jsonify(success=False, message="Item no longer exists in this bill."), 400

    items.pop(index)
    session["invoice_items"] = items
    return jsonify(success=True, message="Item removed from bill.")


@app.route("/action/invoice/remove-size", methods=["POST"])
@login_required
def action_invoice_remove_size():
    # Companion to /action/invoice/remove-item: the breakdown table now
    # shows one row per carton size (aggregating all queued line items for
    # that size), so its delete control clears every queued item matching
    # that size rather than a single list index.
    size = request.form.get("size", "").strip()
    items = session.get("invoice_items", [])
    remaining = [i for i in items if i["size"] != size]
    if len(remaining) == len(items):
        return jsonify(success=False, message="No queued quantity for this carton size."), 400
    session["invoice_items"] = remaining
    return jsonify(success=True, message=f"Cleared queued quantity for {size}.")


@app.route("/action/invoice/add-item", methods=["POST"])
@login_required
def action_invoice_add_item():
    size = request.form.get("sale_size", "")
    qty_s = request.form.get("sale_qty", "").strip()
    rate_s = request.form.get("sale_rate", "").strip()

    if not qty_s or not rate_s:
        return jsonify(success=False, message="Quantity or unit values are completely missing in configuration!"), 400

    try:
        qty = int(qty_s)
        rate = float(rate_s)
    except ValueError:
        return jsonify(success=False, message="Please make sure fields contain integers or exact floating numbers parameters!"), 400

    rem = stock.get_remaining_stock(size)
    if qty > rem:
        return jsonify(success=False, message=f"Cannot execute allocation processing request! Current storage contains only {rem} boxes of {size}."), 400

    amount = qty * rate
    items = session.get("invoice_items", [])
    items.append({"size": size, "qty": qty, "rate": rate, "amount": amount})
    session["invoice_items"] = items
    return jsonify(success=True, message="Item added to bill.")


@app.route("/action/invoice/clear", methods=["POST"])
@login_required
def action_invoice_clear():
    session["invoice_items"] = []
    return jsonify(success=True)


def _get_invoice_header():
    bill_no = request.form.get("bill_no", "").strip()
    date = request.form.get("sale_date", "").strip()
    city = request.form.get("sale_city", "").strip()
    name = request.form.get("sale_name", "").strip()
    amount_received_s = request.form.get("amount_received", "").strip()
    return bill_no, date, city, name, amount_received_s


def _resolve_payment_status(gross_total, amount_received_s):
    """Payment Status Enhancement: Amount Received is optional - leaving it
    blank preserves the exact original behaviour (the invoice is treated as
    fully paid, and no receivable entry is posted), so every invoice raised
    the old way before this feature existed continues to work identically.
    Returns (amount_received, remaining_balance, fully_paid, error_message)."""
    if not amount_received_s:
        return gross_total, 0.0, True, None
    try:
        amount_received = float(amount_received_s)
    except ValueError:
        return None, None, None, "Amount Received must be a valid number."
    if amount_received < 0:
        return None, None, None, "Amount Received cannot be negative."
    # Overpayment isn't a case this feature needs to handle - simply treat
    # anything at or above the invoice total as fully paid.
    if amount_received >= gross_total:
        return amount_received, 0.0, True, None
    remaining_balance = round(gross_total - amount_received, 2)
    return amount_received, remaining_balance, False, None


@app.route("/action/invoice/print", methods=["POST"])
@login_required
def action_invoice_print():
    bill_no, date, city, name, amount_received_s = _get_invoice_header()
    items = session.get("invoice_items", [])

    if not items:
        return jsonify(success=False, message="Manifest items matrix empty. Please queue components onto billing boards first!"), 400
    if not all([bill_no, date, city, name]):
        return jsonify(success=False, message="Required header attributes like Invoice Code or Client fields missing."), 400

    gross_total = sum(i["amount"] for i in items)
    amount_received, remaining_balance, fully_paid, payment_error = _resolve_payment_status(gross_total, amount_received_s)
    if payment_error:
        return jsonify(success=False, message=payment_error), 400

    stock_cost = sum(i["qty"] * stock.get_price_for_size(i["size"]) for i in items)
    stock.commit_sales_to_database(bill_no, date, city, name, items, amount_received, remaining_balance)
    _post_sale_to_sales_revenue(bill_no, date, gross_total)
    if not fully_paid:
        _post_outstanding_receivable(bill_no, date, name, remaining_balance)
    _post_stock_movement(
        f"Automatic Stock Ledger Posting: Invoice #{bill_no}",
        bill_no, date, stock_cost, "out"
    )
    sync_backup()
    text_invoice = stock.generate_text_invoice_layout(bill_no, date, city, name, items, gross_total, amount_received, remaining_balance)
    session["invoice_items"] = []
    return jsonify(
        success=True, invoice_text=text_invoice,
        fully_paid=fully_paid, amount_received=amount_received, remaining_balance=remaining_balance
    )


@app.route("/action/invoice/save", methods=["POST"])
@login_required
def action_invoice_save():
    bill_no, date, city, name, amount_received_s = _get_invoice_header()
    items = session.get("invoice_items", [])

    if not items:
        return jsonify(success=False, message="Manifest items matrix empty. Please queue components onto billing boards first!"), 400
    if not all([bill_no, date, city, name]):
        return jsonify(success=False, message="Required header attributes like Invoice Code or Client fields missing."), 400

    gross_total = sum(i["amount"] for i in items)
    amount_received, remaining_balance, fully_paid, payment_error = _resolve_payment_status(gross_total, amount_received_s)
    if payment_error:
        return jsonify(success=False, message=payment_error), 400

    stock_cost = sum(i["qty"] * stock.get_price_for_size(i["size"]) for i in items)
    stock.commit_sales_to_database(bill_no, date, city, name, items, amount_received, remaining_balance)
    _post_sale_to_sales_revenue(bill_no, date, gross_total)
    if not fully_paid:
        _post_outstanding_receivable(bill_no, date, name, remaining_balance)
    _post_stock_movement(
        f"Automatic Stock Ledger Posting: Invoice #{bill_no}",
        bill_no, date, stock_cost, "out"
    )
    sync_backup()
    session["invoice_items"] = []

    if REPORTLAB_AVAILABLE:
        buf = io.BytesIO()
        doc = SimpleDocTemplate(buf, pagesize=letter)
        story = []
        styles = getSampleStyleSheet()

        title_style = ParagraphStyle('TitleStyle', fontName='Helvetica-Bold', fontSize=18, leading=22, alignment=1, textColor=colors.HexColor('#002b5c'))
        meta_style = ParagraphStyle('MetaStyle', fontName='Helvetica', fontSize=10, leading=14)
        paid_style = ParagraphStyle('PaidStyle', fontName='Helvetica-Bold', fontSize=12, leading=16, textColor=colors.HexColor('#1a7f37'))
        partial_style = ParagraphStyle('PartialStyle', fontName='Helvetica-Bold', fontSize=12, leading=16, textColor=colors.HexColor('#b42318'))

        story.append(Paragraph("M&M BEVERAGE", title_style))
        story.append(Spacer(1, 15))

        meta_text = f"<b>Bill No:</b> #{bill_no} &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; <b>Date:</b> {date}<br/><b>City:</b> {city} &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; <b>Client Name:</b> {name}"
        story.append(Paragraph(meta_text, meta_style))
        story.append(Spacer(1, 20))

        table_data = [["Product Size Description", "Quantity", "Unit Rate (Rs.)", "Amount (Rs.)"]]
        for i in items:
            table_data.append([i["size"], str(i["qty"]), f"{i['rate']:,.2f}", f"{i['amount']:,.2f}"])
        table_data.append(["", "", "Gross Total:", f"{gross_total:,.2f}"])

        t = Table(table_data, colWidths=[200, 80, 110, 110])
        t.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#004080')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
            ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 11),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
            ('BACKGROUND', (0, 1), (-1, -2), colors.HexColor('#f8f9fa')),
            ('GRID', (0, 0), (-1, -2), 0.5, colors.HexColor('#dddddd')),
            ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
            ('ALIGN', (2, -1), (3, -1), 'RIGHT'),
        ]))
        story.append(t)
        story.append(Spacer(1, 16))

        # Payment Status Enhancement: clearly show on the printed/saved
        # invoice whether it is fully paid, or - for a partial payment -
        # the total, amount received, and remaining outstanding balance.
        if fully_paid:
            story.append(Paragraph("PAYMENT STATUS: FULLY PAID", paid_style))
        else:
            story.append(Paragraph("PAYMENT STATUS: PARTIALLY PAID", partial_style))
            story.append(Spacer(1, 6))
            story.append(Paragraph(
                f"Total Invoice Amount: Rs. {gross_total:,.2f} &nbsp;&nbsp;&nbsp; "
                f"Amount Received: Rs. {amount_received:,.2f} &nbsp;&nbsp;&nbsp; "
                f"Remaining Balance: Rs. {remaining_balance:,.2f}",
                meta_style
            ))

        doc.build(story)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name=f"Invoice_{bill_no}.pdf", mimetype="application/pdf")
    else:
        text_invoice = stock.generate_text_invoice_layout(bill_no, date, city, name, items, gross_total, amount_received, remaining_balance)
        buf = io.BytesIO(text_invoice.encode("utf-8"))
        return send_file(buf, as_attachment=True, download_name=f"Invoice_{bill_no}.txt", mimetype="text/plain")


# ---------------------------------------------------------------------
# EXCEL BACKUP DOWNLOAD
# ---------------------------------------------------------------------
@app.route("/backup/download")
@login_required
def backup_download():
    try:
        backup.sync_all()
    except Exception as e:
        print("Excel backup failed:", e)
        if not os.path.exists(backup.path):
            return jsonify(success=False, message=f"Could not generate the Excel backup file: {e}"), 500
    if not os.path.exists(backup.path):
        return jsonify(success=False, message="Backup file could not be found or generated."), 500
    return send_file(
        backup.path,
        as_attachment=True,
        download_name="MM_Data_Backup.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        max_age=0,
    )


if __name__ == "__main__":
    debug_mode = os.environ.get("MM_DEBUG", "0") == "1"
    app.run(debug=debug_mode, host="127.0.0.1", port=5000)
