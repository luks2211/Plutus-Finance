"""
Plutus Finance (Smart Accounting) - Automated Accounting Information System
IT215 Accounting Principles - PIT / Exam Project

Desktop application (Python + Tkinter + SQLite).

Modules
  0. Plutus Finance Sign-In / Create Account Front Page
  1. Chart of Accounts          5. Unadjusted Trial Balance
  2. Transaction Input          6. Adjusting Entries (stored separately)
  3. General Journal            7. Adjusted Trial Balance
  4. General Ledger             8. Income Statement

Design notes
  * Original transactions (journal_entries / journal_lines) and adjusting entries
    (adjustments / adjustment_lines) live in SEPARATE tables. Adjusting entries never
    modify original records.
  * Ledger, trial balances and the income statement are always computed from the stored
    journal lines - no report figures are saved or manually edited.
  * Money is stored as integer centavos and computed with Decimal (no float errors).
"""
import calendar
import csv
import datetime as dt
import hashlib
import json
import os
import re
import secrets
import sqlite3
import sys
import tempfile
import time
from decimal import Decimal as D, InvalidOperation, ROUND_HALF_UP
from xml.sax.saxutils import escape

import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk, messagebox, filedialog, simpledialog

APP_NAME = "Plutus Finance"
FONT = "Segoe UI"
PESO = "\u20b1"


# ---- modern look ----
BG = "#F7F5F0"          # warm off-white page background
NAVY = "#173A31"        # main text / headings (deep forest green)
MUTED = "#7A7F78"
BORDER = "#E4E0D6"
TEAL, TEAL_D = "#173A31", "#0F2A23"
RED, RED_D = "#B54A3C", "#963B2F"
SOFT = "#EFEBDF"        # soft sand for headers / hover
SOFT_D = "#E6E0D0"
ACCENT = "#2F6B5A"      # adjusting-entry highlight

# ---- Plutus Finance front-page palette ----
PLUTUS_DARK = "#173A31"     # Deep forest green for headings and SIGN IN button
PLUTUS_HOVER = "#0F2A23"    # Darker forest green on button hover
PLUTUS_SAGE = "#C8C6B4"     # Warm stone/sage fallback tone for left panel
PLUTUS_INPUT = "#F2F4F2"    # Soft off-white input background
PLUTUS_BORDER = "#CBD5D1"   # Subtle sage-grey input border


def data_dir():
    """Where businesses are stored. User-writable, so it also works when installed in Program Files."""
    base = os.environ.get("SMARTACC_DATA")
    if not base:
        if os.name == "nt":
            base = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "SmartAccounting")
        else:
            base = os.path.join(os.path.expanduser("~"), ".smart_accounting")
    os.makedirs(os.path.join(base, "businesses"), exist_ok=True)
    return base


class Registry:
    """List of businesses (businesses.json). Each business has its own SQLite database file."""

    def __init__(self, base=None):
        self.base = base or data_dir()
        os.makedirs(os.path.join(self.base, "businesses"), exist_ok=True)
        self.file = os.path.join(self.base, "businesses.json")
        self.items = self._load()

    def _load(self):
        try:
            with open(self.file, encoding="utf-8") as f:
                return [b for b in json.load(f).get("businesses", []) if os.path.exists(self.db_path(b["id"]))]
        except (OSError, ValueError):
            return []

    def _save(self):
        with open(self.file, "w", encoding="utf-8") as f:
            json.dump({"businesses": self.items}, f, indent=2)

    def db_path(self, rid):
        return os.path.join(self.base, "businesses", f"{rid}.db")

    def add(self, name, owner, start, end):
        rid = f"b{int(time.time() * 1000)}"
        self.items.append({"id": rid, "name": name, "owner": owner, "start": start, "end": end})
        self._save()
        return rid

    def get(self, rid):
        return next((b for b in self.items if b["id"] == rid), None)

    def update(self, rid, **kw):
        b = self.get(rid)
        if b:
            b.update(kw)
            self._save()

    def delete(self, rid):
        self.items = [b for b in self.items if b["id"] != rid]
        self._save()
        try:
            os.remove(self.db_path(rid))
        except FileNotFoundError:
            pass


CLASSES = ["Assets", "Liabilities", "Owner's Equity", "Revenue", "Expenses"]
DEFAULT_NORMAL = {"Assets": "Debit", "Liabilities": "Credit", "Owner's Equity": "Credit",
                  "Revenue": "Credit", "Expenses": "Debit"}

DEFAULT_ACCOUNTS = [
    ("1001", "Cash", "Assets", "Debit"),
    ("1002", "Accounts Receivable", "Assets", "Debit"),
    ("1003", "Accrued Revenue Receivable", "Assets", "Debit"),
    ("1004", "Supplies", "Assets", "Debit"),
    ("1005", "Prepaid Rent", "Assets", "Debit"),
    ("1006", "Prepaid Insurance", "Assets", "Debit"),
    ("1007", "Equipment", "Assets", "Debit"),
    ("1008", "Accumulated Depreciation - Equipment", "Assets", "Credit"),
    ("2001", "Accounts Payable", "Liabilities", "Credit"),
    ("2002", "Salaries Payable", "Liabilities", "Credit"),
    ("2003", "Utilities Payable", "Liabilities", "Credit"),
    ("2004", "Unearned Revenue", "Liabilities", "Credit"),
    ("2005", "Notes Payable", "Liabilities", "Credit"),
    ("3001", "Owner's Capital", "Owner's Equity", "Credit"),
    ("3002", "Owner's Drawings", "Owner's Equity", "Debit"),
    ("4001", "Service Revenue", "Revenue", "Credit"),
    ("4002", "Sales Revenue", "Revenue", "Credit"),
    ("4003", "Interest Income", "Revenue", "Credit"),
    ("5001", "Salaries Expense", "Expenses", "Debit"),
    ("5002", "Rent Expense", "Expenses", "Debit"),
    ("5003", "Utilities Expense", "Expenses", "Debit"),
    ("5004", "Supplies Expense", "Expenses", "Debit"),
    ("5005", "Depreciation Expense", "Expenses", "Debit"),
    ("5006", "Insurance Expense", "Expenses", "Debit"),
    ("5007", "Miscellaneous Expense", "Expenses", "Debit"),
]

# adjustment type -> (suggested debit account, suggested credit account)
ADJ_TYPES = {
    "Supplies Used": ("Supplies Expense", "Supplies"),
    "Prepaid Expense Expired (Rent)": ("Rent Expense", "Prepaid Rent"),
    "Prepaid Expense Expired (Insurance)": ("Insurance Expense", "Prepaid Insurance"),
    "Depreciation Expense": ("Depreciation Expense", "Accumulated Depreciation - Equipment"),
    "Accrued Expense": ("Salaries Expense", "Salaries Payable"),
    "Accrued Revenue": ("Accrued Revenue Receivable", "Service Revenue"),
    "Unearned Revenue Earned": ("Unearned Revenue", "Service Revenue"),
    "Other Adjustment": (None, None),
}

SCHEMA = """
CREATE TABLE IF NOT EXISTS accounts(
    account_id INTEGER PRIMARY KEY AUTOINCREMENT,
    account_code TEXT UNIQUE NOT NULL,
    account_name TEXT UNIQUE NOT NULL,
    account_type TEXT NOT NULL,
    normal_balance TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS journal_entries(
    entry_id INTEGER PRIMARY KEY AUTOINCREMENT,
    entry_date TEXT NOT NULL,
    reference_no TEXT UNIQUE NOT NULL,
    description TEXT NOT NULL,
    entry_type TEXT NOT NULL DEFAULT 'ORIGINAL',
    status TEXT NOT NULL DEFAULT 'DRAFT',
    created_at TEXT,
    void_reason TEXT);
CREATE TABLE IF NOT EXISTS journal_lines(
    line_id INTEGER PRIMARY KEY AUTOINCREMENT,
    entry_id INTEGER NOT NULL REFERENCES journal_entries(entry_id) ON DELETE CASCADE,
    account_id INTEGER NOT NULL REFERENCES accounts(account_id),
    debit INTEGER NOT NULL DEFAULT 0,
    credit INTEGER NOT NULL DEFAULT 0);
CREATE TABLE IF NOT EXISTS adjustments(
    adjustment_id INTEGER PRIMARY KEY AUTOINCREMENT,
    adjustment_date TEXT NOT NULL,
    reference_no TEXT UNIQUE NOT NULL,
    adj_type TEXT,
    description TEXT NOT NULL,
    reason TEXT NOT NULL,
    entry_type TEXT NOT NULL DEFAULT 'ADJUSTING',
    status TEXT NOT NULL DEFAULT 'POSTED',
    created_at TEXT,
    void_reason TEXT);
CREATE TABLE IF NOT EXISTS adjustment_lines(
    line_id INTEGER PRIMARY KEY AUTOINCREMENT,
    adjustment_id INTEGER NOT NULL REFERENCES adjustments(adjustment_id) ON DELETE CASCADE,
    account_id INTEGER NOT NULL REFERENCES accounts(account_id),
    debit INTEGER NOT NULL DEFAULT 0,
    credit INTEGER NOT NULL DEFAULT 0);
CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS audit_log(
    id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT, action TEXT, ref TEXT, details TEXT);
"""


# ----------------------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------------------
def cents(x):
    return int((D(x) * 100).to_integral_value(ROUND_HALF_UP))


def uncents(c):
    return (D(int(c)) / 100).quantize(D("0.01"))


def fmt(x):
    """Peso amount, blank when zero (for report columns)."""
    x = D(x)
    return "" if x == 0 else f"{PESO}{x:,.2f}"


def fmt0(x):
    return f"{PESO}{D(x):,.2f}"


def balstr(bal):
    bal = D(bal)
    if bal == 0:
        return f"{PESO}0.00"
    return f"{PESO}{abs(bal):,.2f} {'Dr' if bal > 0 else 'Cr'}"


def parse_date(s):
    s = (s or "").strip()
    for f in ("%Y-%m-%d", "%m/%d/%Y", "%m-%d-%Y"):
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def parse_amount(s):
    """Return (Decimal, error_message). Empty text -> 0."""
    t = ("" if s is None else str(s)).replace(",", "").replace(PESO, "").strip()
    if t == "":
        return D(0), None
    try:
        v = D(t)
    except InvalidOperation:
        return None, f"'{s}' is not a valid amount."
    if not v.is_finite():
        return None, f"'{s}' is not a valid amount."
    return v.quantize(D("0.01"), ROUND_HALF_UP), None


def long_date(d):
    return f"{d.strftime('%B')} {d.day}, {d.year}"


# ----------------------------------------------------------------------------------------
# Accounting engine (database + business rules)
# ----------------------------------------------------------------------------------------
class Accounting:
    def __init__(self, path, init=None):
        self.conn = sqlite3.connect(path)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA foreign_keys=ON")
        self.conn.executescript(SCHEMA)
        self._seed()
        for k, v in (init or {}).items():
            self.set_setting(k, v)

    def close(self):
        self.conn.close()

    def _seed(self):
        with self.conn:
            if self.conn.execute("SELECT COUNT(*) FROM accounts").fetchone()[0] == 0:
                self.conn.executemany(
                    "INSERT INTO accounts(account_code,account_name,account_type,normal_balance) VALUES(?,?,?,?)",
                    DEFAULT_ACCOUNTS)
            today = dt.date.today()
            first = today.replace(day=1)
            nxt = (first + dt.timedelta(days=32)).replace(day=1)
            last = nxt - dt.timedelta(days=1)
            for k, v in (("business_name", "My Small Business"),
                         ("owner", ""),
                         ("period_start", first.isoformat()),
                         ("period_end", last.isoformat()),
                         ("supervisor_pin", "1234")):
                self.conn.execute("INSERT OR IGNORE INTO settings(key,value) VALUES(?,?)", (k, v))

    # ---- settings / audit ----
    def get_setting(self, key):
        r = self.conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        return r[0] if r else ""

    def set_setting(self, key, value):
        with self.conn:
            self.conn.execute("INSERT INTO settings(key,value) VALUES(?,?) "
                              "ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, value))

    def _log(self, action, ref="", details=""):
        self.conn.execute("INSERT INTO audit_log(ts,action,ref,details) VALUES(?,?,?,?)",
                          (dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), action, ref, details))

    def period_text(self):
        s, e = parse_date(self.get_setting("period_start")), parse_date(self.get_setting("period_end"))
        if s and e:
            return f"For the period {long_date(s)} to {long_date(e)}"
        return ""

    def check_pin(self, pin):
        return pin is not None and pin == self.get_setting("supervisor_pin")

    # ---- chart of accounts ----
    def list_accounts(self):
        return self.conn.execute("SELECT * FROM accounts ORDER BY account_code").fetchall()

    def accounts_by_id(self):
        return {r["account_id"]: r for r in self.list_accounts()}

    def account_by_name(self, name):
        return self.conn.execute("SELECT * FROM accounts WHERE account_name=?", (name,)).fetchone()

    def account_by_code(self, code):
        return self.conn.execute("SELECT * FROM accounts WHERE account_code=?", (code,)).fetchone()

    def account_used(self, aid):
        return self.conn.execute(
            "SELECT 1 FROM journal_lines WHERE account_id=? UNION ALL "
            "SELECT 1 FROM adjustment_lines WHERE account_id=? LIMIT 1", (aid, aid)).fetchone() is not None

    def _check_account_fields(self, code, name, typ, normal):
        if not code.strip() or not name.strip():
            raise ValueError("Account number and account name are required.")
        if typ not in CLASSES:
            raise ValueError("Please choose an account classification.")
        if normal not in ("Debit", "Credit"):
            raise ValueError("Please choose the normal balance (Debit or Credit).")

    def add_account(self, code, name, typ, normal):
        self._check_account_fields(code, name, typ, normal)
        try:
            with self.conn:
                self.conn.execute("INSERT INTO accounts(account_code,account_name,account_type,normal_balance) "
                                  "VALUES(?,?,?,?)", (code.strip(), name.strip(), typ, normal))
                self._log("ACCOUNT_ADD", code.strip(), name.strip())
        except sqlite3.IntegrityError:
            raise ValueError("Account number or account name already exists.")

    def update_account(self, aid, code, name, typ, normal):
        self._check_account_fields(code, name, typ, normal)
        old = self.conn.execute("SELECT * FROM accounts WHERE account_id=?", (aid,)).fetchone()
        if old and self.account_used(aid) and (old["account_type"] != typ or old["normal_balance"] != normal):
            raise ValueError("This account already has postings, so its classification and normal "
                             "balance cannot be changed. (You may still rename it.)")
        try:
            with self.conn:
                self.conn.execute("UPDATE accounts SET account_code=?,account_name=?,account_type=?,normal_balance=? "
                                  "WHERE account_id=?", (code.strip(), name.strip(), typ, normal, aid))
                self._log("ACCOUNT_EDIT", code.strip(), name.strip())
        except sqlite3.IntegrityError:
            raise ValueError("Account number or account name already exists.")

    def delete_account(self, aid):
        if self.account_used(aid):
            raise ValueError("This account is used in recorded transactions and cannot be deleted.")
        with self.conn:
            self.conn.execute("DELETE FROM accounts WHERE account_id=?", (aid,))
            self._log("ACCOUNT_DELETE", str(aid))

    # ---- references ----
    def next_reference(self, prefix):
        n = 0
        rows = self.conn.execute("SELECT reference_no FROM journal_entries UNION "
                                 "SELECT reference_no FROM adjustments").fetchall()
        for r in rows:
            ref = r[0]
            if ref.upper().startswith(prefix + "-") and ref[len(prefix) + 1:].isdigit():
                n = max(n, int(ref[len(prefix) + 1:]))
        return f"{prefix}-{n + 1:03d}"

    def ref_taken(self, ref, exclude_entry=None):
        r = self.conn.execute("SELECT entry_id FROM journal_entries WHERE reference_no=? COLLATE NOCASE",
                              (ref,)).fetchone()
        if r and r["entry_id"] != exclude_entry:
            return True
        return self.conn.execute("SELECT 1 FROM adjustments WHERE reference_no=? COLLATE NOCASE",
                                 (ref,)).fetchone() is not None

    # ---- journal entries (original transactions) ----
    def validate_entry(self, date_s, ref, desc, lines, exclude_entry=None):
        """lines: list of dicts {account_id, debit(Decimal), credit(Decimal)}. -> (errors, iso_date)"""
        errs = []
        d = parse_date(date_s)
        if not (date_s or "").strip():
            errs.append("Transaction date is required.")
        elif d is None:
            errs.append("Transaction date is invalid (use YYYY-MM-DD).")
        if not (desc or "").strip():
            errs.append("Transaction description is required.")
        if not (ref or "").strip():
            errs.append("Reference number is required.")
        elif self.ref_taken(ref.strip(), exclude_entry):
            errs.append(f"Reference number '{ref.strip()}' is already used.")
        if len(lines) < 2:
            errs.append("At least two account lines are required.")
        td = tc = D(0)
        for i, l in enumerate(lines, 1):
            if l.get("account_id") is None:
                errs.append(f"Line {i}: no account selected.")
            if l["debit"] < 0 or l["credit"] < 0:
                errs.append(f"Line {i}: negative amounts are not accepted.")
            elif l["debit"] > 0 and l["credit"] > 0:
                errs.append(f"Line {i}: a line cannot have both a debit and a credit amount.")
            elif l["debit"] == 0 and l["credit"] == 0:
                errs.append(f"Line {i}: enter a debit or a credit amount.")
            td += l["debit"]
            tc += l["credit"]
        if lines and td != tc:
            errs.append(f"Entry is unbalanced: total debit {fmt0(td)} vs total credit {fmt0(tc)} "
                        f"(difference {fmt0(abs(td - tc))}).")
        return errs, (d.isoformat() if d else None)

    def save_entry(self, entry_id, date_s, ref, desc, lines, status="DRAFT"):
        errs, iso = self.validate_entry(date_s, ref, desc, lines, entry_id)
        if errs:
            raise ValueError("\n".join("\u2022 " + e for e in errs))
        ref, desc = ref.strip(), desc.strip()
        with self.conn:
            if entry_id:
                cur = self.conn.execute("SELECT status FROM journal_entries WHERE entry_id=?", (entry_id,)).fetchone()
                if not cur or cur["status"] != "DRAFT":
                    raise ValueError("Only unposted (draft) entries can be edited.")
                self.conn.execute("UPDATE journal_entries SET entry_date=?,reference_no=?,description=?,status=? "
                                  "WHERE entry_id=?", (iso, ref, desc, status, entry_id))
                self.conn.execute("DELETE FROM journal_lines WHERE entry_id=?", (entry_id,))
                action = "EDIT"
            else:
                cur = self.conn.execute("INSERT INTO journal_entries(entry_date,reference_no,description,entry_type,"
                                        "status,created_at) VALUES(?,?,?,?,?,?)",
                                        (iso, ref, desc, "ORIGINAL", status,
                                         dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
                entry_id = cur.lastrowid
                action = "CREATE"
            for l in lines:
                self.conn.execute("INSERT INTO journal_lines(entry_id,account_id,debit,credit) VALUES(?,?,?,?)",
                                  (entry_id, l["account_id"], cents(l["debit"]), cents(l["credit"])))
            self._log(f"ENTRY_{action}", ref, f"status={status}")
            if status == "POSTED":
                self._log("ENTRY_POST", ref, "posted")
        return entry_id

    def post_entry(self, entry_id):
        h, ls = self.get_entry(entry_id)
        if h["status"] != "DRAFT":
            raise ValueError("Only draft entries can be posted.")
        lines = [{"account_id": l["account_id"], "debit": uncents(l["debit"]), "credit": uncents(l["credit"])}
                 for l in ls]
        errs, _ = self.validate_entry(h["entry_date"], h["reference_no"], h["description"], lines, entry_id)
        if errs:
            raise ValueError("\n".join("\u2022 " + e for e in errs))
        with self.conn:
            self.conn.execute("UPDATE journal_entries SET status='POSTED' WHERE entry_id=?", (entry_id,))
            self._log("ENTRY_POST", h["reference_no"], "posted")

    def delete_entry(self, entry_id):
        h, _ = self.get_entry(entry_id)
        if not h or h["status"] != "DRAFT":
            raise ValueError("Only unposted (draft) entries can be deleted. "
                             "Posted entries can only be voided with supervisor authorization.")
        with self.conn:
            self.conn.execute("DELETE FROM journal_entries WHERE entry_id=?", (entry_id,))
            self._log("ENTRY_DELETE", h["reference_no"], "draft deleted")

    def void(self, kind, rec_id, reason):
        """Void a POSTED record (kept for the audit trail but excluded from all reports)."""
        t, idc, rc = (("journal_entries", "entry_id", "reference_no") if kind == "ORIGINAL"
                      else ("adjustments", "adjustment_id", "reference_no"))
        r = self.conn.execute(f"SELECT * FROM {t} WHERE {idc}=?", (rec_id,)).fetchone()
        if not r or r["status"] != "POSTED":
            raise ValueError("Only posted records can be voided.")
        if not reason.strip():
            raise ValueError("A reason is required to void a posted record.")
        with self.conn:
            self.conn.execute(f"UPDATE {t} SET status='VOID', void_reason=? WHERE {idc}=?", (reason.strip(), rec_id))
            self._log(f"{kind}_VOID", r[rc], reason.strip())

    def get_entry(self, entry_id):
        h = self.conn.execute("SELECT * FROM journal_entries WHERE entry_id=?", (entry_id,)).fetchone()
        ls = self.conn.execute("SELECT l.*, a.account_code, a.account_name FROM journal_lines l "
                               "JOIN accounts a USING(account_id) WHERE entry_id=? ORDER BY line_id",
                               (entry_id,)).fetchall()
        return h, ls

    def list_entries(self, field="All", text=""):
        q = ("SELECT e.*, COALESCE((SELECT SUM(debit) FROM journal_lines WHERE entry_id=e.entry_id),0) total "
             "FROM journal_entries e")
        text = (text or "").strip()
        args = []
        if text:
            d = parse_date(text)
            dtext = d.isoformat() if d else text
            like = f"%{text}%"
            acct = ("EXISTS(SELECT 1 FROM journal_lines l JOIN accounts a USING(account_id) "
                    "WHERE l.entry_id=e.entry_id AND (a.account_name LIKE ? OR a.account_code LIKE ?))")
            if field == "Date":
                q += " WHERE e.entry_date LIKE ?"
                args = [f"%{dtext}%"]
            elif field == "Reference No.":
                q += " WHERE e.reference_no LIKE ?"
                args = [like]
            elif field == "Account":
                q += " WHERE " + acct
                args = [like, like]
            else:
                q += f" WHERE e.entry_date LIKE ? OR e.reference_no LIKE ? OR e.description LIKE ? OR {acct}"
                args = [f"%{dtext}%", like, like, like, like]
        q += " ORDER BY e.entry_date, e.entry_id"
        return self.conn.execute(q, args).fetchall()

    # ---- adjusting entries (separate tables) ----
    def validate_adjustment(self, date_s, ref, debit_id, credit_id, amount, reason):
        errs = []
        d = parse_date(date_s)
        if not (date_s or "").strip():
            errs.append("Adjustment date is required.")
        elif d is None:
            errs.append("Adjustment date is invalid (use YYYY-MM-DD).")
        if not (ref or "").strip():
            errs.append("Adjustment reference number is required.")
        elif self.ref_taken(ref.strip()):
            errs.append(f"Reference number '{ref.strip()}' is already used.")
        if debit_id is None:
            errs.append("Select the account to be debited.")
        if credit_id is None:
            errs.append("Select the account to be credited.")
        if debit_id is not None and debit_id == credit_id:
            errs.append("The debit and credit accounts must be different.")
        if amount is None or amount <= 0:
            errs.append("Amount must be greater than zero (negative amounts are not accepted).")
        if not (reason or "").strip():
            errs.append("An explanation / reason for the adjustment is required.")
        return errs, (d.isoformat() if d else None)

    def save_adjustment(self, date_s, ref, adj_type, debit_id, credit_id, amount, reason):
        errs, iso = self.validate_adjustment(date_s, ref, debit_id, credit_id, amount, reason)
        if errs:
            raise ValueError("\n".join("\u2022 " + e for e in errs))
        ref, reason = ref.strip(), reason.strip()
        desc = f"{adj_type}: {reason}" if adj_type and adj_type != "Other Adjustment" else reason
        with self.conn:
            cur = self.conn.execute(
                "INSERT INTO adjustments(adjustment_date,reference_no,adj_type,description,reason,status,created_at) "
                "VALUES(?,?,?,?,?,'POSTED',?)",
                (iso, ref, adj_type, desc, reason, dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
            aid = cur.lastrowid
            self.conn.execute("INSERT INTO adjustment_lines(adjustment_id,account_id,debit,credit) VALUES(?,?,?,0)",
                              (aid, debit_id, cents(amount)))
            self.conn.execute("INSERT INTO adjustment_lines(adjustment_id,account_id,debit,credit) VALUES(?,?,0,?)",
                              (aid, credit_id, cents(amount)))
            self._log("ADJUSTMENT_POST", ref, desc)
        return aid

    def list_adjustments(self):
        return self.conn.execute(
            "SELECT a.*, "
            "(SELECT SUM(debit) FROM adjustment_lines WHERE adjustment_id=a.adjustment_id) amt, "
            "(SELECT ac.account_name FROM adjustment_lines l JOIN accounts ac USING(account_id) "
            " WHERE l.adjustment_id=a.adjustment_id AND l.debit>0) dname, "
            "(SELECT ac.account_name FROM adjustment_lines l JOIN accounts ac USING(account_id) "
            " WHERE l.adjustment_id=a.adjustment_id AND l.credit>0) cname "
            "FROM adjustments a ORDER BY a.adjustment_date, a.adjustment_id").fetchall()

    # ---- report data (always derived from stored journal lines) ----
    def posted_lines(self, mode):
        """mode: 'original' | 'adjusting' | 'adjusted'. Only POSTED records; VOID/DRAFT are excluded."""
        rows = []
        if mode in ("original", "adjusted"):
            for r in self.conn.execute(
                    "SELECT e.entry_date d, e.reference_no ref, e.description descr, e.entry_id eid, l.line_id lid, "
                    "l.account_id, l.debit, l.credit FROM journal_lines l "
                    "JOIN journal_entries e ON e.entry_id=l.entry_id WHERE e.status='POSTED'"):
                rows.append(dict(r, kind="ORIGINAL"))
        if mode in ("adjusting", "adjusted"):
            for r in self.conn.execute(
                    "SELECT a.adjustment_date d, a.reference_no ref, a.description descr, a.adjustment_id eid, "
                    "l.line_id lid, l.account_id, l.debit, l.credit FROM adjustment_lines l "
                    "JOIN adjustments a ON a.adjustment_id=l.adjustment_id WHERE a.status='POSTED'"):
                rows.append(dict(r, kind="ADJUSTING"))
        for r in rows:
            r["debit"], r["credit"] = uncents(r["debit"]), uncents(r["credit"])
        rows.sort(key=lambda r: (r["d"], 0 if r["kind"] == "ORIGINAL" else 1, r["eid"], r["lid"]))
        return rows

    def balances(self, mode):
        out = {}
        for l in self.posted_lines(mode):
            b = out.setdefault(l["account_id"], [D(0), D(0)])
            b[0] += l["debit"]
            b[1] += l["credit"]
        return out

    def net(self, bal, aid):
        b = bal.get(aid)
        return (b[0] - b[1]) if b else D(0)

    # ---- sample data ----
    def has_records(self):
        return bool(self.conn.execute("SELECT 1 FROM journal_entries UNION ALL SELECT 1 FROM adjustments LIMIT 1")
                    .fetchone())

    def load_sample(self):
        if self.has_records():
            return False
        self.set_setting("period_start", "2026-12-01")
        self.set_setting("period_end", "2026-12-31")

        def A(n):
            return self.account_by_name(n)["account_id"]

        def L(*parts):
            return [{"account_id": A(n), "debit": D(str(d)), "credit": D(str(c))} for n, d, c in parts]

        tx = [
            ("2026-12-01", "JE-001", "Owner invested cash in the business",
             L(("Cash", 200000, 0), ("Owner's Capital", 0, 200000))),
            ("2026-12-02", "JE-002", "Purchased supplies for cash",
             L(("Supplies", 10000, 0), ("Cash", 0, 10000))),
            ("2026-12-03", "JE-003", "Purchased printing equipment: half in cash, half on account",
             L(("Equipment", 60000, 0), ("Cash", 0, 30000), ("Accounts Payable", 0, 30000))),
            ("2026-12-05", "JE-004", "Paid three months' rent in advance",
             L(("Prepaid Rent", 18000, 0), ("Cash", 0, 18000))),
            ("2026-12-08", "JE-005", "Printing services rendered for cash",
             L(("Cash", 45000, 0), ("Service Revenue", 0, 45000))),
            ("2026-12-10", "JE-006", "Printing services rendered on account",
             L(("Accounts Receivable", 25000, 0), ("Service Revenue", 0, 25000))),
            ("2026-12-12", "JE-007", "Received advance payment from a client for future services",
             L(("Cash", 12000, 0), ("Unearned Revenue", 0, 12000))),
            ("2026-12-15", "JE-008", "Paid employee salaries",
             L(("Salaries Expense", 15000, 0), ("Cash", 0, 15000))),
            ("2026-12-20", "JE-009", "Paid electricity and water bills",
             L(("Utilities Expense", 4500, 0), ("Cash", 0, 4500))),
            ("2026-12-28", "JE-010", "Owner withdrew cash for personal use",
             L(("Owner's Drawings", 5000, 0), ("Cash", 0, 5000))),
        ]
        for d, ref, desc, lines in tx:
            self.save_entry(None, d, ref, desc, lines, "POSTED")
        adj = [
            ("2026-12-31", "ADJ-001", "Supplies Used", "Supplies Expense", "Supplies", 3000,
             "Supplies used during December (P10,000 on hand, P7,000 left)"),
            ("2026-12-31", "ADJ-002", "Prepaid Expense Expired (Rent)", "Rent Expense", "Prepaid Rent", 6000,
             "One month of the P18,000 prepaid rent expired"),
            ("2026-12-31", "ADJ-003", "Depreciation Expense", "Depreciation Expense",
             "Accumulated Depreciation - Equipment", 1000, "Monthly depreciation of printing equipment"),
            ("2026-12-31", "ADJ-004", "Unearned Revenue Earned", "Unearned Revenue", "Service Revenue", 4000,
             "Services delivered out of the advance payment"),
            ("2026-12-31", "ADJ-005", "Accrued Expense", "Salaries Expense", "Salaries Payable", 2500,
             "Salaries earned but unpaid at month end"),
            ("2026-12-31", "ADJ-006", "Accrued Revenue", "Accrued Revenue Receivable", "Service Revenue", 3500,
             "Services rendered but not yet billed"),
        ]
        for d, ref, typ, dr, cr, amt, why in adj:
            self.save_adjustment(d, ref, typ, A(dr), A(cr), D(amt), why)
        return True


# ----------------------------------------------------------------------------------------
# Report builders -> report dict (used for on-screen display AND CSV/Excel/PDF export)
# ----------------------------------------------------------------------------------------
def _base(db, title, headers, aligns, widths):
    return {"business": db.get_setting("business_name"), "title": title, "period": db.period_text(),
            "headers": headers, "aligns": aligns, "widths": widths, "rows": [], "tags": [], "summary": []}


def rep_coa(db, mode=None, extra=None):
    r = _base(db, "Chart of Accounts", ["Account No.", "Account Name", "Classification", "Normal Balance"],
              ["w", "w", "w", "w"], [110, 360, 160, 140])
    r["period"] = ""
    for a in db.list_accounts():
        r["rows"].append([a["account_code"], a["account_name"], a["account_type"], a["normal_balance"]])
        r["tags"].append("")
    return r


def rep_journal(db, mode="original", extra=None):
    titles = {"original": "General Journal (Original / Unadjusted Entries)",
              "adjusted": "General Journal (Including Adjusting Entries)",
              "adjusting": "Adjusting Entries Journal"}
    r = _base(db, titles[mode], ["Date", "Particulars / Account Titles", "Ref. No.", "Debit", "Credit"],
              ["w", "w", "w", "e", "e"], [100, 460, 110, 140, 140])
    accts = db.accounts_by_id()
    groups = {}
    for l in db.posted_lines(mode):
        groups.setdefault((l["kind"], l["eid"]), []).append(l)
    td = tc = D(0)
    for (kind, _), grp in groups.items():
        grp = sorted(grp, key=lambda l: (0 if l["debit"] > 0 else 1, l["lid"]))
        tag = "adj" if kind == "ADJUSTING" else ""
        for i, l in enumerate(grp):
            name = accts[l["account_id"]]["account_name"]
            r["rows"].append([l["d"] if i == 0 else "", name if l["debit"] > 0 else "      " + name,
                              l["ref"] if i == 0 else "", fmt(l["debit"]), fmt(l["credit"])])
            r["tags"].append(tag)
            td += l["debit"]
            tc += l["credit"]
        r["rows"].append(["", "      (" + grp[0]["descr"] + ")", "", "", ""])
        r["tags"].append("sub")
    if not groups:
        r["rows"].append(["", "No posted entries yet.", "", "", ""])
        r["tags"].append("sub")
    else:
        r["rows"].append(["", "TOTAL", "", fmt0(td), fmt0(tc)])
        r["tags"].append("total")
        r["summary"].append(("Total debits equal total credits." if td == tc else
                             f"Journal is out of balance by {fmt0(abs(td - tc))}.", "ok" if td == tc else "bad"))
    return r


def rep_ledger(db, mode="original", acct_id=None):
    r = _base(db, "General Ledger (Unadjusted)" if mode == "original" else "General Ledger (Adjusted)",
              ["Date", "Description", "Ref. No.", "Type", "Debit", "Credit", "Running Balance"],
              ["w", "w", "w", "w", "e", "e", "e"], [95, 330, 90, 85, 125, 125, 150])
    accts = db.accounts_by_id()
    by = {}
    for l in db.posted_lines(mode):
        by.setdefault(l["account_id"], []).append(l)
    ids = [acct_id] if acct_id else [a["account_id"] for a in db.list_accounts()]
    for aid in ids:
        ls = by.get(aid, [])
        if acct_id is None and not ls:
            continue
        a = accts[aid]
        r["rows"].append([f"{a['account_code']} - {a['account_name']}   (Normal balance: {a['normal_balance']})",
                          "", "", "", "", "", ""])
        r["tags"].append("head")
        bal = td = tc = D(0)
        for l in ls:
            bal += l["debit"] - l["credit"]
            td += l["debit"]
            tc += l["credit"]
            r["rows"].append([l["d"], l["descr"], l["ref"], "Adjusting" if l["kind"] == "ADJUSTING" else "Original",
                              fmt(l["debit"]), fmt(l["credit"]), balstr(bal)])
            r["tags"].append("adj" if l["kind"] == "ADJUSTING" else "")
        if not ls:
            r["rows"].append(["", "No posted transactions for this account.", "", "", "", "", balstr(0)])
            r["tags"].append("sub")
        else:
            r["rows"].append(["", "Ending balance", "", "", fmt0(td), fmt0(tc), balstr(bal)])
            r["tags"].append("total")
    return r


def _tb_status(td, tc, label):
    if td == tc:
        return (f"The {label} is BALANCED: total debits equal total credits. "
                "(A balanced trial balance does not prove that every transaction was recorded correctly.)", "ok")
    return (f"The {label} is NOT BALANCED. Difference: {fmt0(abs(td - tc))}. "
            "The records need further checking.", "bad")


def rep_tb_unadjusted(db, mode=None, extra=None):
    r = _base(db, "Unadjusted Trial Balance", ["Account No.", "Account Name", "Debit", "Credit"],
              ["w", "w", "e", "e"], [110, 400, 160, 160])
    bal = db.balances("original")
    td = tc = D(0)
    for a in db.list_accounts():
        n = db.net(bal, a["account_id"])
        if n == 0:
            continue
        dr, cr = (n, D(0)) if n > 0 else (D(0), -n)
        td += dr
        tc += cr
        r["rows"].append([a["account_code"], a["account_name"], fmt(dr), fmt(cr)])
        r["tags"].append("")
    r["rows"].append(["", "TOTAL", fmt0(td), fmt0(tc)])
    r["tags"].append("total")
    r["summary"] = [(f"Total Debit: {fmt0(td)}     Total Credit: {fmt0(tc)}     Difference: {fmt0(abs(td - tc))}", "info"),
                    _tb_status(td, tc, "trial balance")]
    return r


def rep_tb_adjusted(db, mode=None, extra=None):
    r = _base(db, "Adjusted Trial Balance",
              ["Account No.", "Account Name", "Unadj. Debit", "Unadj. Credit", "Adjust. Debit", "Adjust. Credit",
               "Adjusted Debit", "Adjusted Credit"],
              ["w", "w", "e", "e", "e", "e", "e", "e"], [85, 250, 115, 115, 115, 115, 125, 125])
    b_o, b_a = db.balances("original"), db.balances("adjusting")
    tot = [D(0)] * 6

    def split(n):
        return (n, D(0)) if n > 0 else (D(0), -n)

    for a in db.list_accounts():
        aid = a["account_id"]
        no, na = db.net(b_o, aid), db.net(b_a, aid)
        if no == 0 and na == 0:
            continue
        u, j, f = split(no), split(na), split(no + na)
        vals = [*u, *j, *f]
        tot = [t + v for t, v in zip(tot, vals)]
        r["rows"].append([a["account_code"], a["account_name"]] + [fmt(v) for v in vals])
        r["tags"].append("")
    r["rows"].append(["", "TOTAL"] + [fmt0(t) for t in tot])
    r["tags"].append("total")
    td, tc = tot[4], tot[5]
    r["summary"] = [(f"Adjusted Total Debit: {fmt0(td)}     Adjusted Total Credit: {fmt0(tc)}     "
                     f"Difference: {fmt0(abs(td - tc))}", "info"),
                    _tb_status(td, tc, "adjusted trial balance")]
    return r


def rep_income(db, mode=None, extra=None):
    r = _base(db, "Income Statement", ["Particulars", "Amount"], ["w", "e"], [520, 200])
    bal = db.balances("adjusted")
    accts = db.list_accounts()
    r["rows"].append(["REVENUE", ""])
    r["tags"].append("head")
    rev = D(0)
    for a in accts:
        if a["account_type"] == "Revenue":
            v = -db.net(bal, a["account_id"])
            if v != 0:
                rev += v
                r["rows"].append(["      " + a["account_name"], fmt0(v)])
                r["tags"].append("")
    r["rows"].append(["Total Revenue", fmt0(rev)])
    r["tags"].append("total")
    r["rows"].append(["EXPENSES", ""])
    r["tags"].append("head")
    exp = D(0)
    for a in accts:
        if a["account_type"] == "Expenses":
            v = db.net(bal, a["account_id"])
            if v != 0:
                exp += v
                r["rows"].append(["      " + a["account_name"], fmt0(v)])
                r["tags"].append("")
    r["rows"].append(["Total Expenses", fmt0(exp)])
    r["tags"].append("total")
    ni = rev - exp
    label = "NET INCOME" if ni >= 0 else "NET LOSS"
    r["rows"].append([label, fmt0(abs(ni))])
    r["tags"].append("total")
    r["summary"] = [(f"Net Income = Total Revenue - Total Expenses = {fmt0(rev)} - {fmt0(exp)} = {fmt0(ni)}.  "
                     f"Result: {label.title()} of {fmt0(abs(ni))}.", "ok" if ni >= 0 else "bad"),
                    ("Prepared from adjusted balances of revenue and expense accounts only.", "info")]
    return r


def rep_records(db, mode=None, extra=None):
    r = _base(db, "Audit Trail - Original vs. Adjusting Records",
              ["Record Type", "Ref. No.", "Date", "Description", "Amount", "Status", "Created"],
              ["w", "w", "w", "w", "e", "w", "w"], [100, 90, 95, 380, 130, 80, 150])
    r["period"] = ""
    rows = []
    for e in db.list_entries():
        rows.append((e["entry_date"], 0, e["entry_id"],
                     ["ORIGINAL", e["reference_no"], e["entry_date"], e["description"], fmt0(uncents(e["total"])),
                      e["status"], e["created_at"] or ""], ""))
    for a in db.list_adjustments():
        rows.append((a["adjustment_date"], 1, a["adjustment_id"],
                     ["ADJUSTING", a["reference_no"], a["adjustment_date"], a["description"],
                      fmt0(uncents(a["amt"] or 0)), a["status"], a["created_at"] or ""], "adj"))
    for _, _, _, v, t in sorted(rows, key=lambda x: x[:3]):
        r["rows"].append(v)
        r["tags"].append(t if v[5] != "VOID" else "void")
    return r


def rep_log(db, mode=None, extra=None):
    r = _base(db, "System Activity Log", ["Date / Time", "Action", "Ref. No.", "Details"],
              ["w", "w", "w", "w"], [150, 170, 110, 520])
    r["period"] = ""
    for x in db.conn.execute("SELECT * FROM audit_log ORDER BY id DESC LIMIT 500"):
        r["rows"].append([x["ts"], x["action"], x["ref"] or "", x["details"] or ""])
        r["tags"].append("")
    return r


# ----------------------------------------------------------------------------------------
# Exporters
# ----------------------------------------------------------------------------------------
def export_csv(rep, path):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        for line in (rep["business"], rep["title"], rep["period"]):
            if line:
                w.writerow([line])
        w.writerow([])
        w.writerow(rep["headers"])
        for row in rep["rows"]:
            w.writerow(row)
        w.writerow([])
        for text, _ in rep["summary"]:
            w.writerow([text])


def export_xlsx(rep, path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = rep["title"][:30].replace("/", "-")
    r = 1
    for i, line in enumerate((rep["business"], rep["title"], rep["period"])):
        if line:
            ws.cell(r, 1, line).font = Font(bold=True, size=14 if i == 0 else 12)
            r += 1
    r += 1
    for c, h in enumerate(rep["headers"], 1):
        cell = ws.cell(r, c, h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="173A31")
        cell.alignment = Alignment(horizontal="right" if rep["aligns"][c - 1] == "e" else "left")
    for row, tag in zip(rep["rows"], rep["tags"]):
        r += 1
        for c, v in enumerate(row, 1):
            val, numfmt = v, None
            if isinstance(v, str) and v.startswith(PESO):
                t = v[1:].replace(",", "")
                if t.replace(".", "", 1).isdigit():
                    val, numfmt = float(t), '"\u20b1"#,##0.00'
            cell = ws.cell(r, c, val)
            if numfmt:
                cell.number_format = numfmt
            if rep["aligns"][c - 1] == "e":
                cell.alignment = Alignment(horizontal="right")
            if tag in ("total", "head"):
                cell.font = Font(bold=True)
    r += 2
    for text, _ in rep["summary"]:
        ws.cell(r, 1, text)
        r += 1
    for c, wpx in enumerate(rep["widths"], 1):
        ws.column_dimensions[ws.cell(1, c).column_letter].width = max(10, wpx / 7)
    wb.save(path)


_PDF_FONTS = None


def _pdf_fonts():
    global _PDF_FONTS
    if _PDF_FONTS:
        return _PDF_FONTS
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    win = os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts")
    cands = [(os.path.join(win, "arial.ttf"), os.path.join(win, "arialbd.ttf")),
             (os.path.join(win, "segoeui.ttf"), os.path.join(win, "segoeuib.ttf")),
             ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")]
    for reg, bold in cands:
        try:
            f = TTFont("AcctReg", reg)
            if 0x20B1 in f.face.charToGlyph:
                pdfmetrics.registerFont(f)
                pdfmetrics.registerFont(TTFont("AcctBold", bold))
                _PDF_FONTS = ("AcctReg", "AcctBold", True)
                return _PDF_FONTS
        except Exception:
            continue
    _PDF_FONTS = ("Helvetica", "Helvetica-Bold", False)
    return _PDF_FONTS


def export_pdf(rep, path):
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer
    reg, bold, peso_ok = _pdf_fonts()

    def tx(t):
        t = str(t)
        if not peso_ok:
            t = t.replace(PESO, "PHP ")
        lead = len(t) - len(t.lstrip(" "))
        return "&nbsp;" * lead + escape(t.lstrip(" "))

    size = landscape(A4) if len(rep["headers"]) > 4 else A4
    avail = size[0] - 60
    ws = rep["widths"]
    cw = [avail * w / sum(ws) for w in ws]
    doc = SimpleDocTemplate(path, pagesize=size, leftMargin=30, rightMargin=30, topMargin=30, bottomMargin=40,
                            title=rep["title"])
    cache = {}

    def st(align, is_bold=False, color="#000000", white=False):
        key = (align, is_bold, color, white)
        if key not in cache:
            cache[key] = ParagraphStyle(str(key), fontName=bold if is_bold else reg, fontSize=8, leading=10,
                                        alignment=2 if align == "e" else 0,
                                        textColor=colors.white if white else colors.HexColor(color))
        return cache[key]

    def title_style(sz):
        return ParagraphStyle("t%s" % sz, fontName=bold, fontSize=sz, leading=sz + 3, alignment=1)

    story = []
    if rep["business"]:
        story.append(Paragraph(tx(rep["business"]), title_style(14)))
    story.append(Paragraph(tx(rep["title"]), title_style(11)))
    if rep["period"]:
        story.append(Paragraph(tx(rep["period"]), ParagraphStyle("p", fontName=reg, fontSize=9, alignment=1)))
    story.append(Spacer(1, 10))
    data = [[Paragraph(tx(h), st(a, True, white=True)) for h, a in zip(rep["headers"], rep["aligns"])]]
    style = [("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#173A31")),
             ("VALIGN", (0, 0), (-1, -1), "TOP"),
             ("LINEBELOW", (0, 1), (-1, -1), 0.25, colors.HexColor("#CCCCCC"))]
    for i, (row, tag) in enumerate(zip(rep["rows"], rep["tags"]), 1):
        is_b = tag in ("total", "head")
        color = {"adj": "#2F6B5A", "sub": "#666666", "void": "#999999"}.get(tag, "#000000")
        data.append([Paragraph(tx(v), st(a, is_b, color)) for v, a in zip(row, rep["aligns"])])
        if tag == "head":
            style.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor("#EFEBDF")))
        if tag == "total":
            style.append(("LINEABOVE", (0, i), (-1, i), 0.8, colors.black))
    tbl = Table(data, colWidths=cw, repeatRows=1)
    tbl.setStyle(TableStyle(style))
    story.append(tbl)
    story.append(Spacer(1, 10))
    for text, kind in rep["summary"]:
        col = {"ok": "#1B6E2E", "bad": "#B00020"}.get(kind, "#000000")
        story.append(Paragraph(tx(text), ParagraphStyle("s", fontName=bold if kind != "info" else reg, fontSize=9,
                                                        leading=12, textColor=colors.HexColor(col))))

    def footer(canvas, d):
        canvas.setFont("Helvetica", 7)
        canvas.drawString(30, 22, f"Generated {dt.datetime.now():%Y-%m-%d %H:%M} - {APP_NAME}")
        canvas.drawRightString(size[0] - 30, 22, f"Page {d.page}")

    doc.build(story, onFirstPage=footer, onLaterPages=footer)


# ----------------------------------------------------------------------------------------
# GUI components
# ----------------------------------------------------------------------------------------
class ReviewDialog(tk.Toplevel):
    """Generic modal dialog: header fields, a table, a footer message and buttons."""

    def __init__(self, parent, title, header, columns, rows, footer="", footer_color="#1B6E2E",
                 buttons=(("close", "Close"),), widths=None, aligns=None):
        super().__init__(parent)
        self.title(title)
        self.configure(bg=BG)
        self.result = None
        self.transient(parent.winfo_toplevel())
        body = ttk.Frame(self, padding=12)
        body.pack(fill="both", expand=True)
        for i, (k, v) in enumerate(header):
            ttk.Label(body, text=k + ":", font=(FONT, 9, "bold")).grid(row=i, column=0, sticky="nw", padx=(0, 8))
            ttk.Label(body, text=v, wraplength=560, justify="left").grid(row=i, column=1, sticky="w")
        tree = ttk.Treeview(body, columns=list(range(len(columns))), show="headings",
                            height=min(max(len(rows), 3), 10))
        for i, c in enumerate(columns):
            tree.heading(i, text=c)
            w = (widths or [260] + [120] * len(columns))[i]
            tree.column(i, width=w, anchor=(aligns[i] if aligns else "w"))
        for r in rows:
            tree.insert("", "end", values=r)
        tree.grid(row=len(header), column=0, columnspan=2, sticky="nsew", pady=8)
        body.rowconfigure(len(header), weight=1)
        body.columnconfigure(1, weight=1)
        if footer:
            tk.Label(body, text=footer, fg=footer_color, bg=BG, font=(FONT, 9, "bold"), wraplength=560,
                     justify="left").grid(row=len(header) + 1, column=0, columnspan=2, sticky="w")
        bf = ttk.Frame(body)
        bf.grid(row=len(header) + 2, column=0, columnspan=2, sticky="e", pady=(10, 0))
        for key, label in buttons:
            ttk.Button(bf, text=label, command=lambda k=key: self._done(k)).pack(side="left", padx=4)
        self.protocol("WM_DELETE_WINDOW", lambda: self._done(None))
        self.update_idletasks()
        p = parent.winfo_toplevel()
        x = p.winfo_rootx() + (p.winfo_width() - self.winfo_width()) // 2
        y = p.winfo_rooty() + (p.winfo_height() - self.winfo_height()) // 3
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.grab_set()
        self.wait_window(self)

    def _done(self, key):
        self.result = key
        self.destroy()


class ReportView(ttk.Frame):
    """A report table with view-mode selector, optional account picker and export buttons."""

    def __init__(self, parent, app, builder, modes=None, with_account=False, show_head=True, show_export=True):
        super().__init__(parent)
        self.app, self.builder, self.modes, self.with_account = app, builder, modes, with_account
        self.report = None
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=8, pady=(8, 2))
        self.mode_cb = self.acct_cb = None
        if modes:
            ttk.Label(bar, text="View:").pack(side="left")
            self.mode_cb = ttk.Combobox(bar, state="readonly", width=38, values=[m[0] for m in modes])
            self.mode_cb.current(0)
            self.mode_cb.pack(side="left", padx=(4, 12))
            self.mode_cb.bind("<<ComboboxSelected>>", lambda e: self.refresh())
        if with_account:
            ttk.Label(bar, text="Account:").pack(side="left")
            self.acct_cb = ttk.Combobox(bar, state="readonly", width=38)
            self.acct_cb.pack(side="left", padx=(4, 12))
            self.acct_cb.bind("<<ComboboxSelected>>", lambda e: self.refresh())
            self.refresh_accounts()
        ttk.Button(bar, text="Refresh", command=self.refresh).pack(side="left")
        if show_export:
            for label, kind in (("Print / Preview", "print"), ("PDF", "pdf"), ("Excel", "xlsx"), ("CSV", "csv")):
                ttk.Button(bar, text=label, command=lambda k=kind: app.export(self.report, k)).pack(side="right",
                                                                                                 padx=2)
            ttk.Label(bar, text="Export:").pack(side="right", padx=4)
        self.head = tk.Label(self, font=("Georgia", 12, "bold"), justify="center", fg=NAVY, bg=BG)
        if show_head:
            self.head.pack(fill="x", pady=(4, 2))
        box = ttk.Frame(self)
        box.pack(fill="both", expand=True, padx=8, pady=4)
        self.tree = ttk.Treeview(box, show="headings", selectmode="browse")
        vs = ttk.Scrollbar(box, orient="vertical", command=self.tree.yview)
        hs = ttk.Scrollbar(box, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        box.rowconfigure(0, weight=1)
        box.columnconfigure(0, weight=1)
        bf = tkfont.Font(family=FONT, size=9, weight="bold")
        self.tree.tag_configure("total", font=bf, background="#F3F0E8")
        self.tree.tag_configure("head", font=bf, background="#E8E2D0")
        self.tree.tag_configure("adj", foreground="#2F6B5A")
        self.tree.tag_configure("sub", foreground="#666666")
        self.tree.tag_configure("void", foreground="#999999")
        self.summary = ttk.Frame(self)
        self.summary.pack(fill="x", padx=10, pady=(0, 8))

    def _sel(self):
        mode = self.modes[self.mode_cb.current()][1] if self.mode_cb else None
        aid = None
        if self.acct_cb and self.acct_cb.current() > 0:
            aid = self.accts[self.acct_cb.current() - 1]["account_id"]
        return mode, aid

    def refresh_accounts(self):
        if not self.acct_cb:
            return
        cur = self.acct_cb.current()
        self.accts = self.app.db.list_accounts()
        self.acct_cb["values"] = ["(All accounts)"] + [f"{a['account_code']} - {a['account_name']}"
                                                      for a in self.accts]
        self.acct_cb.current(cur if 0 <= cur <= len(self.accts) else 0)

    def refresh(self):
        mode, aid = self._sel()
        rep = self.report = self.builder(self.app.db, mode, aid)
        self.head.config(text="\n".join(x for x in (rep["business"], rep["title"], rep["period"]) if x))
        t = self.tree
        t.delete(*t.get_children())
        t["columns"] = list(range(len(rep["headers"])))
        widest = max(rep["widths"])
        for i, (h, a, w) in enumerate(zip(rep["headers"], rep["aligns"], rep["widths"])):
            t.heading(i, text=h, anchor=a)
            t.column(i, width=w, anchor=a, stretch=(w == widest))
        for row, tag in zip(rep["rows"], rep["tags"]):
            t.insert("", "end", values=row, tags=(tag,) if tag else ())
        for w in self.summary.winfo_children():
            w.destroy()
        colors_ = {"ok": "#1B6E2E", "bad": "#B00020", "info": "#222222"}
        for text, kind in rep["summary"]:
            tk.Label(self.summary, text=text, fg=colors_[kind], bg=BG, anchor="w", justify="left", wraplength=1100,
                     font=(FONT, 9, "bold" if kind != "info" else "normal")).pack(fill="x")


class COATab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app, self.db = app, app.db
        self.rv = ReportView(self, app, rep_coa)
        self.rv.pack(fill="both", expand=True)
        f = ttk.LabelFrame(self, text=" Add / Edit Account ", padding=8)
        f.pack(fill="x", padx=8, pady=(0, 8))
        self.v_code, self.v_name = tk.StringVar(), tk.StringVar()
        ttk.Label(f, text="Account No.").grid(row=0, column=0, sticky="w")
        ttk.Entry(f, textvariable=self.v_code, width=12).grid(row=0, column=1, padx=6)
        ttk.Label(f, text="Account Name").grid(row=0, column=2, sticky="w")
        ttk.Entry(f, textvariable=self.v_name, width=36).grid(row=0, column=3, padx=6)
        ttk.Label(f, text="Classification").grid(row=0, column=4, sticky="w")
        self.cb_type = ttk.Combobox(f, values=CLASSES, state="readonly", width=16)
        self.cb_type.grid(row=0, column=5, padx=6)
        self.cb_type.bind("<<ComboboxSelected>>", lambda e: self.cb_norm.set(DEFAULT_NORMAL[self.cb_type.get()]))
        ttk.Label(f, text="Normal Balance").grid(row=0, column=6, sticky="w")
        self.cb_norm = ttk.Combobox(f, values=["Debit", "Credit"], state="readonly", width=8)
        self.cb_norm.grid(row=0, column=7, padx=6)
        bf = ttk.Frame(f)
        bf.grid(row=1, column=0, columnspan=8, sticky="w", pady=(8, 0))
        for text, cmd in (("Add Account", self.add), ("Update Selected", self.update), ("Delete Selected", self.delete),
                          ("Clear", self.clear)):
            ttk.Button(bf, text=text, command=cmd).pack(side="left", padx=4)
        ttk.Label(f, text="Tip: select a row above to edit it. Accounts that already have postings cannot be deleted.",
                  foreground="#555").grid(row=2, column=0, columnspan=8, sticky="w", pady=(6, 0))
        self.rv.tree.bind("<<TreeviewSelect>>", self.on_select)
        self.sel_id = None

    def on_select(self, _=None):
        s = self.rv.tree.selection()
        if not s:
            return
        a = self.db.account_by_code(self.rv.tree.item(s[0], "values")[0])
        if a:
            self.sel_id = a["account_id"]
            self.v_code.set(a["account_code"])
            self.v_name.set(a["account_name"])
            self.cb_type.set(a["account_type"])
            self.cb_norm.set(a["normal_balance"])

    def clear(self):
        self.sel_id = None
        self.v_code.set("")
        self.v_name.set("")
        self.cb_type.set("")
        self.cb_norm.set("")

    def _do(self, fn, *args):
        try:
            fn(*args)
        except ValueError as e:
            messagebox.showerror("Chart of Accounts", str(e))
            return False
        self.app.refresh_all()
        return True

    def add(self):
        if self._do(self.db.add_account, self.v_code.get(), self.v_name.get(), self.cb_type.get(), self.cb_norm.get()):
            self.clear()

    def update(self):
        if self.sel_id is None:
            return messagebox.showinfo("Chart of Accounts", "Select an account in the list first.")
        self._do(self.db.update_account, self.sel_id, self.v_code.get(), self.v_name.get(), self.cb_type.get(),
                 self.cb_norm.get())

    def delete(self):
        if self.sel_id is None:
            return messagebox.showinfo("Chart of Accounts", "Select an account in the list first.")
        if messagebox.askyesno("Delete account", "Delete the selected account?"):
            if self._do(self.db.delete_account, self.sel_id):
                self.clear()

    def refresh(self):
        self.rv.refresh()

    def refresh_accounts(self):
        pass


class TransactionTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app, self.db = app, app.db
        self.lines, self.edit_id, self.acct_map = [], None, {}
        form = ttk.LabelFrame(self, text=" Journal Entry Input ", padding=8)
        form.pack(fill="x", padx=6, pady=(6, 3))
        lst = ttk.LabelFrame(self, text=" Recorded Transactions ", padding=8)
        lst.pack(fill="both", expand=True, padx=6, pady=(3, 6))

        self.mode_lbl = ttk.Label(form, text="New entry", foreground="#173A31", font=(FONT, 9, "bold"))
        self.mode_lbl.grid(row=0, column=0, columnspan=8, sticky="w")
        self.v_date = tk.StringVar(value=dt.date.today().isoformat())
        self.v_ref, self.v_desc = tk.StringVar(), tk.StringVar()
        ttk.Label(form, text="Transaction Date").grid(row=1, column=0, sticky="w")
        DateEntry(form, self.v_date).grid(row=1, column=1, padx=6, sticky="w")
        ttk.Label(form, text="(YYYY-MM-DD)", foreground="#777").grid(row=1, column=2, sticky="w")
        ttk.Label(form, text="Reference No.").grid(row=1, column=3, sticky="e")
        ttk.Entry(form, textvariable=self.v_ref, width=14).grid(row=1, column=4, padx=6, sticky="w")
        ttk.Label(form, text="Description").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Entry(form, textvariable=self.v_desc).grid(row=2, column=1, columnspan=7, sticky="ew", padx=6, pady=4)

        self.v_acct, self.v_dr, self.v_cr = tk.StringVar(), tk.StringVar(), tk.StringVar()
        ttk.Label(form, text="Account").grid(row=3, column=0, sticky="w")
        self.cb_acct = ttk.Combobox(form, textvariable=self.v_acct, width=44, state="readonly")
        self.cb_acct.grid(row=3, column=1, columnspan=2, padx=6, sticky="w")
        ttk.Label(form, text="Debit").grid(row=3, column=3, sticky="e")
        ttk.Entry(form, textvariable=self.v_dr, width=14, justify="right").grid(row=3, column=4, padx=6)
        ttk.Label(form, text="Credit").grid(row=3, column=5, sticky="e")
        e_cr = ttk.Entry(form, textvariable=self.v_cr, width=14, justify="right")
        e_cr.grid(row=3, column=6, padx=6)
        e_cr.bind("<Return>", lambda e: self.add_line())
        bf = ttk.Frame(form)
        bf.grid(row=4, column=0, columnspan=8, sticky="w", pady=4)
        for text, cmd in (("Add Line", self.add_line), ("Edit Selected Line", self.edit_line),
                          ("Remove Selected Line", self.remove_line)):
            ttk.Button(bf, text=text, command=cmd).pack(side="left", padx=3)

        self.ltree = ttk.Treeview(form, columns=("a", "d", "c"), show="headings", height=3)
        for c, t, w, a in (("a", "Account", 380, "w"), ("d", "Debit", 130, "e"), ("c", "Credit", 130, "e")):
            self.ltree.heading(c, text=t)
            self.ltree.column(c, width=w, anchor=a)
        self.ltree.grid(row=5, column=0, columnspan=8, sticky="ew", pady=4)
        self.tot_lbl = tk.Label(form, text="", anchor="w", font=(FONT, 9, "bold"), bg=BG)
        self.tot_lbl.grid(row=6, column=0, columnspan=5, sticky="w")
        bf2 = ttk.Frame(form)
        bf2.grid(row=6, column=5, columnspan=3, sticky="e")
        ttk.Button(bf2, text="Review & Save...", command=self.review).pack(side="left", padx=3)
        ttk.Button(bf2, text="Clear / Cancel", command=self.reset).pack(side="left", padx=3)
        form.columnconfigure(7, weight=1)

        sb = ttk.Frame(lst)
        sb.pack(fill="x")
        ttk.Label(sb, text="Search by:").pack(side="left")
        self.cb_field = ttk.Combobox(sb, values=["All", "Date", "Reference No.", "Account"], state="readonly", width=14)
        self.cb_field.current(0)
        self.cb_field.pack(side="left", padx=4)
        self.v_search = tk.StringVar()
        e = ttk.Entry(sb, textvariable=self.v_search, width=30)
        e.pack(side="left", padx=4)
        e.bind("<Return>", lambda ev: self.refresh())
        ttk.Button(sb, text="Search", command=self.refresh).pack(side="left", padx=2)
        ttk.Button(sb, text="Show All", command=lambda: (self.v_search.set(""), self.refresh())).pack(side="left", padx=2)
        ab = ttk.Frame(lst)
        ab.pack(fill="x", pady=4)
        for text, cmd in (("View Details", self.view), ("Edit Draft", self.edit), ("Post Draft", self.post),
                          ("Delete Draft", self.delete), ("Void Posted (PIN)", self.void)):
            ttk.Button(ab, text=text, command=cmd).pack(side="left", padx=3)
        box = ttk.Frame(lst)
        box.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(box, columns=("id", "date", "ref", "desc", "amt", "status"), show="headings")
        for c, t, w, a in (("id", "ID", 45, "e"), ("date", "Date", 95, "w"), ("ref", "Ref. No.", 100, "w"),
                           ("desc", "Description", 480, "w"), ("amt", "Amount", 130, "e"), ("status", "Status", 80, "w")):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a, stretch=(c == "desc"))
        vs = ttk.Scrollbar(box, command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vs.pack(side="left", fill="y")
        self.tree.tag_configure("DRAFT", foreground="#B26A00")
        self.tree.tag_configure("VOID", foreground="#999999")
        self.tree.bind("<Double-1>", lambda e: self.view())
        self.reset()

    # ---- form logic ----
    def refresh_accounts(self):
        accts = self.db.list_accounts()
        self.acct_map = {f"{a['account_code']} - {a['account_name']}": a["account_id"] for a in accts}
        self.cb_acct["values"] = list(self.acct_map)

    def _acct_name(self, aid):
        a = self.db.accounts_by_id().get(aid)
        return f"{a['account_code']} - {a['account_name']}" if a else "?"

    def add_line(self):
        name = self.v_acct.get()
        if name not in self.acct_map:
            return messagebox.showwarning("Transaction", "Select an account from the chart of accounts.")
        dr, e1 = parse_amount(self.v_dr.get())
        cr, e2 = parse_amount(self.v_cr.get())
        if e1 or e2:
            return messagebox.showwarning("Transaction", e1 or e2)
        if dr < 0 or cr < 0:
            return messagebox.showwarning("Transaction", "Negative amounts are not accepted.")
        if (dr > 0) == (cr > 0):
            return messagebox.showwarning("Transaction", "Enter an amount in either Debit or Credit (not both, "
                                                         "not neither).")
        self.lines.append({"account_id": self.acct_map[name], "debit": dr, "credit": cr})
        self.v_acct.set("")
        self.v_dr.set("")
        self.v_cr.set("")
        self.redraw_lines()
        self.cb_acct.focus_set()

    def _sel_line(self):
        s = self.ltree.selection()
        return self.ltree.index(s[0]) if s else None

    def edit_line(self):
        i = self._sel_line()
        if i is None:
            return messagebox.showinfo("Transaction", "Select a line first.")
        l = self.lines.pop(i)
        self.v_acct.set(self._acct_name(l["account_id"]))
        self.v_dr.set(f"{l['debit']:.2f}" if l["debit"] else "")
        self.v_cr.set(f"{l['credit']:.2f}" if l["credit"] else "")
        self.redraw_lines()

    def remove_line(self):
        i = self._sel_line()
        if i is not None:
            self.lines.pop(i)
            self.redraw_lines()

    def redraw_lines(self):
        self.ltree.delete(*self.ltree.get_children())
        td = tc = D(0)
        for l in self.lines:
            self.ltree.insert("", "end", values=(self._acct_name(l["account_id"]), fmt(l["debit"]), fmt(l["credit"])))
            td += l["debit"]
            tc += l["credit"]
        ok = len(self.lines) >= 2 and td == tc and td > 0
        self.tot_lbl.config(text=f"Total Debit: {fmt0(td)}    Total Credit: {fmt0(tc)}    "
                                 f"Difference: {fmt0(abs(td - tc))}    "
                                 f"{'BALANCED' if ok else 'NOT BALANCED'}",
                            fg="#1B6E2E" if ok else "#B00020")

    def reset(self):
        self.lines, self.edit_id = [], None
        self.v_date.set(dt.date.today().isoformat())
        self.v_ref.set(self.db.next_reference("JE"))
        self.v_desc.set("")
        for v in (self.v_acct, self.v_dr, self.v_cr):
            v.set("")
        self.mode_lbl.config(text="New entry")
        self.redraw_lines()

    def review(self):
        errs, _ = self.db.validate_entry(self.v_date.get(), self.v_ref.get(), self.v_desc.get(), self.lines,
                                         self.edit_id)
        if errs:
            return messagebox.showerror("Cannot save - please fix the following",
                                        "\n".join("\u2022 " + e for e in errs))
        d = parse_date(self.v_date.get())
        td = sum((l["debit"] for l in self.lines), D(0))
        rows = [(self._acct_name(l["account_id"]), fmt(l["debit"]), fmt(l["credit"])) for l in self.lines]
        dlg = ReviewDialog(self, "Review Journal Entry",
                           [("Date", long_date(d)), ("Reference No.", self.v_ref.get().strip()),
                            ("Description", self.v_desc.get().strip())],
                           ["Account", "Debit", "Credit"], rows,
                           footer=f"Balanced: total debit = total credit = {fmt0(td)}",
                           buttons=(("post", "Save & Post"), ("draft", "Save as Draft"), ("back", "Back to Edit")),
                           widths=[360, 130, 130], aligns=["w", "e", "e"])
        if dlg.result in ("post", "draft"):
            try:
                self.db.save_entry(self.edit_id, self.v_date.get(), self.v_ref.get(), self.v_desc.get(), self.lines,
                                   "POSTED" if dlg.result == "post" else "DRAFT")
            except ValueError as e:
                return messagebox.showerror("Cannot save", str(e))
            self.reset()
            self.app.refresh_all()

    # ---- list logic ----
    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for e in self.db.list_entries(self.cb_field.get(), self.v_search.get()):
            self.tree.insert("", "end", iid=str(e["entry_id"]), tags=(e["status"],),
                             values=(e["entry_id"], e["entry_date"], e["reference_no"], e["description"],
                                     fmt0(uncents(e["total"])), e["status"]))

    def _selected(self):
        s = self.tree.selection()
        if not s:
            messagebox.showinfo("Transactions", "Select a transaction first.")
            return None
        return int(s[0])

    def view(self):
        eid = self._selected()
        if eid is None:
            return
        h, ls = self.db.get_entry(eid)
        rows = [(f"{l['account_code']} - {l['account_name']}", fmt(uncents(l["debit"])), fmt(uncents(l["credit"])))
                for l in ls]
        hdr = [("Date", h["entry_date"]), ("Reference No.", h["reference_no"]), ("Description", h["description"]),
               ("Type / Status", f"{h['entry_type']} / {h['status']}")]
        if h["void_reason"]:
            hdr.append(("Void reason", h["void_reason"]))
        ReviewDialog(self, "Transaction Details", hdr, ["Account", "Debit", "Credit"], rows,
                     widths=[360, 130, 130], aligns=["w", "e", "e"])

    def edit(self):
        eid = self._selected()
        if eid is None:
            return
        h, ls = self.db.get_entry(eid)
        if h["status"] != "DRAFT":
            return messagebox.showwarning("Edit", "Posted transactions cannot be edited. Only drafts can be edited.\n"
                                                  "A posted entry can be voided with supervisor authorization.")
        self.edit_id = eid
        self.v_date.set(h["entry_date"])
        self.v_ref.set(h["reference_no"])
        self.v_desc.set(h["description"])
        self.lines = [{"account_id": l["account_id"], "debit": uncents(l["debit"]), "credit": uncents(l["credit"])}
                      for l in ls]
        self.mode_lbl.config(text=f"Editing draft {h['reference_no']}")
        self.redraw_lines()

    def post(self):
        eid = self._selected()
        if eid is None:
            return
        try:
            self.db.post_entry(eid)
        except ValueError as e:
            return messagebox.showerror("Post", str(e))
        self.app.refresh_all()

    def delete(self):
        eid = self._selected()
        if eid is None:
            return
        if messagebox.askyesno("Delete", "Delete this draft transaction?"):
            try:
                self.db.delete_entry(eid)
            except ValueError as e:
                return messagebox.showerror("Delete", str(e))
            self.app.refresh_all()

    def void(self):
        eid = self._selected()
        if eid is None:
            return
        self.app.void_dialog("ORIGINAL", eid)


class AdjustTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app, self.db, self.acct_map = app, app.db, {}
        f = ttk.LabelFrame(self, text=" Record Adjusting Entry (stored separately - original transactions are never "
                                      "changed) ", padding=8)
        f.pack(fill="x", padx=8, pady=8)
        self.v_type = tk.StringVar()
        self.v_date, self.v_ref, self.v_amt = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self.v_dr, self.v_cr = tk.StringVar(), tk.StringVar()
        ttk.Label(f, text="Adjustment Type").grid(row=0, column=0, sticky="w")
        cb = ttk.Combobox(f, textvariable=self.v_type, values=list(ADJ_TYPES), state="readonly", width=36)
        cb.grid(row=0, column=1, padx=6, pady=3, sticky="w")
        cb.bind("<<ComboboxSelected>>", self.on_type)
        ttk.Label(f, text="Adjustment Date").grid(row=0, column=2, sticky="e")
        DateEntry(f, self.v_date).grid(row=0, column=3, padx=6, sticky="w")
        ttk.Label(f, text="Reference No.").grid(row=0, column=4, sticky="e")
        ttk.Entry(f, textvariable=self.v_ref, width=14).grid(row=0, column=5, padx=6, sticky="w")
        ttk.Label(f, text="Account to Debit").grid(row=1, column=0, sticky="w")
        self.cb_dr = ttk.Combobox(f, textvariable=self.v_dr, state="readonly", width=44)
        self.cb_dr.grid(row=1, column=1, padx=6, pady=3, sticky="w")
        ttk.Label(f, text="Account to Credit").grid(row=2, column=0, sticky="w")
        self.cb_cr = ttk.Combobox(f, textvariable=self.v_cr, state="readonly", width=44)
        self.cb_cr.grid(row=2, column=1, padx=6, pady=3, sticky="w")
        ttk.Label(f, text="Amount").grid(row=1, column=2, sticky="e")
        ttk.Entry(f, textvariable=self.v_amt, width=16, justify="right").grid(row=1, column=3, padx=6, sticky="w")
        ttk.Label(f, text="Explanation / Reason").grid(row=3, column=0, sticky="nw")
        self.txt_reason = tk.Text(f, height=2, width=70, wrap="word", font=(FONT, 9), relief="flat", highlightthickness=1, highlightbackground=BORDER, highlightcolor=NAVY)
        self.txt_reason.grid(row=3, column=1, columnspan=5, padx=6, pady=3, sticky="w")
        bf = ttk.Frame(f)
        bf.grid(row=4, column=0, columnspan=6, sticky="w", pady=(6, 0))
        ttk.Button(bf, text="Review & Post Adjustment...", command=self.review).pack(side="left", padx=3)
        ttk.Button(bf, text="Clear", command=self.reset).pack(side="left", padx=3)
        ttk.Label(f, text="Choosing a type pre-selects the usual accounts; you can change them.",
                  foreground="#555").grid(row=5, column=0, columnspan=6, sticky="w", pady=(6, 0))

        lf = ttk.LabelFrame(self, text=" Adjusting Entries (viewed separately from original transactions) ", padding=6)
        lf.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        ab = ttk.Frame(lf)
        ab.pack(fill="x")
        ttk.Button(ab, text="View Details", command=self.view).pack(side="left", padx=3)
        ttk.Button(ab, text="Void Selected (PIN)", command=self.void).pack(side="left", padx=3)
        box = ttk.Frame(lf)
        box.pack(fill="both", expand=True, pady=4)
        cols = [("ref", "Adj. Ref.", 85, "w"), ("date", "Date", 90, "w"), ("type", "Type", 190, "w"),
                ("dr", "Debit Account", 200, "w"), ("cr", "Credit Account", 200, "w"), ("amt", "Amount", 110, "e"),
                ("why", "Reason", 330, "w"), ("st", "Status", 70, "w")]
        self.tree = ttk.Treeview(box, columns=[c[0] for c in cols], show="headings")
        for c, t, w, a in cols:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a, stretch=(c == "why"))
        vs = ttk.Scrollbar(box, command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vs.pack(side="left", fill="y")
        self.tree.tag_configure("VOID", foreground="#999999")
        self.tree.tag_configure("POSTED", foreground="#2F6B5A")
        self.reset()

    def refresh_accounts(self):
        accts = self.db.list_accounts()
        self.acct_map = {f"{a['account_code']} - {a['account_name']}": a["account_id"] for a in accts}
        vals = list(self.acct_map)
        self.cb_dr["values"] = vals
        self.cb_cr["values"] = vals

    def _label_for(self, name):
        a = self.db.account_by_name(name) if name else None
        return f"{a['account_code']} - {a['account_name']}" if a else ""

    def on_type(self, _=None):
        d, c = ADJ_TYPES.get(self.v_type.get(), (None, None))
        if d or c:
            self.v_dr.set(self._label_for(d))
            self.v_cr.set(self._label_for(c))

    def reset(self):
        self.v_type.set("")
        self.v_date.set(parse_date(self.db.get_setting("period_end")).isoformat()
                        if parse_date(self.db.get_setting("period_end")) else dt.date.today().isoformat())
        self.v_ref.set(self.db.next_reference("ADJ"))
        for v in (self.v_dr, self.v_cr, self.v_amt):
            v.set("")
        self.txt_reason.delete("1.0", "end")

    def review(self):
        amt, err = parse_amount(self.v_amt.get())
        reason = self.txt_reason.get("1.0", "end").strip()
        did, cid = self.acct_map.get(self.v_dr.get()), self.acct_map.get(self.v_cr.get())
        errs, _ = self.db.validate_adjustment(self.v_date.get(), self.v_ref.get(), did, cid,
                                              None if err else amt, reason)
        if err:
            errs.insert(0, err)
        if errs:
            return messagebox.showerror("Cannot save - please fix the following",
                                        "\n".join("\u2022 " + e for e in errs))
        d = parse_date(self.v_date.get())
        dlg = ReviewDialog(self, "Review Adjusting Entry",
                           [("Adjustment Date", long_date(d)), ("Reference No.", self.v_ref.get().strip()),
                            ("Type", self.v_type.get() or "Other Adjustment"), ("Reason", reason)],
                           ["Account", "Debit", "Credit"],
                           [(self.v_dr.get(), fmt0(amt), ""), ("      " + self.v_cr.get(), "", fmt0(amt))],
                           footer="This adjustment will be stored separately. Original transactions stay unchanged.",
                           buttons=(("post", "Post Adjustment"), ("back", "Back to Edit")),
                           widths=[360, 130, 130], aligns=["w", "e", "e"])
        if dlg.result == "post":
            try:
                self.db.save_adjustment(self.v_date.get(), self.v_ref.get(), self.v_type.get() or "Other Adjustment",
                                        did, cid, amt, reason)
            except ValueError as e:
                return messagebox.showerror("Cannot save", str(e))
            self.reset()
            self.app.refresh_all()

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for a in self.db.list_adjustments():
            self.tree.insert("", "end", iid=str(a["adjustment_id"]), tags=(a["status"],),
                             values=(a["reference_no"], a["adjustment_date"], a["adj_type"] or "", a["dname"],
                                     a["cname"], fmt0(uncents(a["amt"] or 0)), a["reason"], a["status"]))

    def view(self):
        s = self.tree.selection()
        if not s:
            return messagebox.showinfo("Adjusting Entries", "Select an adjusting entry first.")
        v = self.tree.item(s[0], "values")
        amt = v[5]
        ReviewDialog(self, "Adjusting Entry Details",
                     [("Reference No.", v[0]), ("Date", v[1]), ("Type", v[2]), ("Reason", v[6]), ("Status", v[7])],
                     ["Account", "Debit", "Credit"], [(v[3], amt, ""), ("      " + v[4], "", amt)],
                     widths=[360, 130, 130], aligns=["w", "e", "e"])

    def void(self):
        s = self.tree.selection()
        if not s:
            return messagebox.showinfo("Adjusting Entries", "Select an adjusting entry first.")
        self.app.void_dialog("ADJUSTING", int(s[0]))


class AuditTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        pw = ttk.PanedWindow(self, orient="vertical")
        pw.pack(fill="both", expand=True)
        self.a = ReportView(pw, app, rep_records, show_head=False)
        self.b = ReportView(pw, app, rep_log, show_head=False, show_export=False)
        pw.add(self.a, weight=3)
        pw.add(self.b, weight=2)

    def refresh(self):
        self.a.refresh()
        self.b.refresh()


# ----------------------------------------------------------------------------------------
# Modern flat widgets
# ----------------------------------------------------------------------------------------
def flat_button(parent, text, cmd, bg=TEAL, fg="white", hover=TEAL_D, outline=None, size=10, padx=14, pady=6):
    b = tk.Button(parent, text=text, command=cmd, bg=bg, fg=fg, activebackground=hover, activeforeground=fg,
                  relief="flat", bd=0, font=(FONT, size, "bold"), cursor="hand2", padx=padx, pady=pady,
                  highlightthickness=1 if outline else 0, highlightbackground=outline or bg,
                  highlightcolor=outline or bg)
    b.bind("<Enter>", lambda e: b.config(bg=hover))
    b.bind("<Leave>", lambda e: b.config(bg=bg))
    return b


def flat_entry(parent, var, width=30):
    return tk.Entry(parent, textvariable=var, width=width, relief="flat", bg="white", fg=NAVY, font=(FONT, 11),
                    insertbackground=NAVY, highlightthickness=1, highlightbackground="#94A3B8", highlightcolor=TEAL)


class DateEntry(ttk.Frame):
    """Date text box with a calendar pop-up. `fmt` is the format typed/shown (parse_date accepts several)."""

    def __init__(self, parent, var, fmt="%Y-%m-%d", placeholder="", flat=False, width=14):
        super().__init__(parent)
        self.var, self.fmt, self.ph = var, fmt, None
        if flat:
            self.entry = flat_entry(self, var, width)
            self.entry.pack(side="left", fill="x", expand=True, ipady=7)
            btn = tk.Button(self.entry, text="\U0001F4C5", command=self.open, relief="flat", bd=0, bg="white",
                            fg=NAVY, cursor="hand2", font=(FONT, 11), activebackground="white")
            btn.place(relx=1.0, x=-6, rely=0.5, anchor="e")
            if placeholder:
                self.ph = tk.Label(self.entry, text=placeholder, fg="#94A3B8", bg="white", font=(FONT, 11))
                self.ph.bind("<Button-1>", lambda e: self.entry.focus_set())
                self.entry.bind("<FocusIn>", lambda e: self._sync(True), add="+")
                self.entry.bind("<FocusOut>", lambda e: self._sync(False), add="+")
                var.trace_add("write", lambda *a: self._sync(self.focus_get() is self.entry))
                self._sync(False)
        else:
            ttk.Entry(self, textvariable=var, width=width).pack(side="left")
            ttk.Button(self, text="\U0001F4C5", width=3, command=self.open).pack(side="left", padx=(2, 0))

    def _sync(self, focused):
        if not self.ph:
            return
        if self.var.get() or focused:
            self.ph.place_forget()
        else:
            self.ph.place(x=10, rely=0.5, anchor="w")

    def open(self):
        cur = parse_date(self.var.get()) or dt.date.today()
        st = {"y": cur.year, "m": cur.month}
        top = tk.Toplevel(self)
        top.title("Select date")
        top.transient(self.winfo_toplevel())
        top.resizable(False, False)
        top.configure(bg="white")
        head = tk.Frame(top, bg="white")
        head.pack(fill="x", pady=(6, 0))
        lbl = tk.Label(head, font=(FONT, 10, "bold"), bg="white", fg=NAVY, width=18)
        grid = tk.Frame(top, bg="white")

        def shift(n):
            m, y = st["m"] + n, st["y"]
            if m < 1:
                m, y = 12, y - 1
            elif m > 12:
                m, y = 1, y + 1
            st["m"], st["y"] = m, y
            draw()

        def pick(d):
            self.var.set(d.strftime(self.fmt))
            top.destroy()

        def draw():
            for w in grid.winfo_children():
                w.destroy()
            lbl.config(text=f"{calendar.month_name[st['m']]} {st['y']}")
            for i, n in enumerate(("Su", "Mo", "Tu", "We", "Th", "Fr", "Sa")):
                tk.Label(grid, text=n, fg=MUTED, bg="white", width=4).grid(row=0, column=i)
            for r, week in enumerate(calendar.Calendar(firstweekday=6).monthdayscalendar(st["y"], st["m"]), 1):
                for c, day in enumerate(week):
                    if day:
                        d = dt.date(st["y"], st["m"], day)
                        sel = d == cur
                        tk.Button(grid, text=str(day), width=4, relief="flat", bd=0,
                                  bg=TEAL if sel else "white", fg="white" if sel else NAVY,
                                  activebackground=BORDER, cursor="hand2",
                                  command=lambda d=d: pick(d)).grid(row=r, column=c, padx=1, pady=1)

        tk.Button(head, text="\u25C0", relief="flat", bd=0, bg="white", command=lambda: shift(-1)).pack(side="left", padx=8)
        lbl.pack(side="left", expand=True)
        tk.Button(head, text="\u25B6", relief="flat", bd=0, bg="white", command=lambda: shift(1)).pack(side="right", padx=8)
        grid.pack(padx=8, pady=4)
        draw()
        tk.Button(top, text="Today", relief="flat", bd=0, bg="white", fg=TEAL, font=(FONT, 9, "bold"),
                  cursor="hand2", command=lambda: pick(dt.date.today())).pack(pady=(0, 8))
        top.geometry(f"+{self.winfo_rootx()}+{self.winfo_rooty() + self.winfo_height() + 2}")
        top.wait_visibility()
        top.grab_set()


# ----------------------------------------------------------------------------------------
# User accounts (sign up / sign in)
# ----------------------------------------------------------------------------------------
class UserStore:
    """Local user accounts (users.json). Passwords are salted and hashed (PBKDF2), never stored as plain text."""
    ITER = 120_000

    def __init__(self, base=None):
        self.file = os.path.join(base or data_dir(), "users.json")
        self.users = self._load()

    def _load(self):
        try:
            with open(self.file, encoding="utf-8") as f:
                return json.load(f).get("users", [])
        except (OSError, ValueError):
            return []

    def _save(self):
        with open(self.file, "w", encoding="utf-8") as f:
            json.dump({"users": self.users}, f, indent=2)

    @classmethod
    def _hash(cls, pwd, salt):
        return hashlib.pbkdf2_hmac("sha256", pwd.encode("utf-8"), bytes.fromhex(salt), cls.ITER).hex()

    def find(self, email):
        e = (email or "").strip().lower()
        return next((u for u in self.users if u["email"] == e), None)

    @staticmethod
    def _check_password(pwd):
        if len(pwd) < 6:
            raise ValueError("Password must be at least 6 characters.")

    def register(self, username, email, pwd):
        username, email = (username or "").strip(), (email or "").strip().lower()
        if not username:
            raise ValueError("Please enter a username.")
        if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
            raise ValueError("Please enter a valid email address.")
        self._check_password(pwd)
        if self.find(email):
            raise ValueError("An account with this email already exists. Please sign in instead.")
        salt = secrets.token_hex(16)
        self.users.append({"username": username, "email": email, "salt": salt, "hash": self._hash(pwd, salt)})
        self._save()

    def authenticate(self, email, pwd):
        u = self.find(email)
        if u and secrets.compare_digest(self._hash(pwd or "", u["salt"]), u["hash"]):
            return u
        return None

    def reset_password(self, email, pwd):
        u = self.find(email)
        if not u:
            raise ValueError("No account was found for that email address.")
        self._check_password(pwd)
        u["salt"] = secrets.token_hex(16)
        u["hash"] = self._hash(pwd, u["salt"])
        self._save()


# ----------------------------------------------------------------------------------------
# Plutus Finance front page (Sign In / Create Account)
# ----------------------------------------------------------------------------------------
class PlaceholderEntry(tk.Entry):
    """Flat entry that shows grey placeholder text until it is focused."""
    PH_COLOR = "#8E8A7D"

    def __init__(self, parent, placeholder, secret=False, fg="#173A31", **kw):
        super().__init__(parent, relief="flat", bd=0, highlightthickness=0, fg=fg, **kw)
        self.placeholder, self.secret, self.real_fg, self.showing = placeholder, secret, fg, False
        self.bind("<FocusIn>", self._focus_in)
        self.bind("<FocusOut>", self._focus_out)
        self._focus_out()

    def _focus_in(self, _=None):
        if self.showing:
            self.delete(0, "end")
            self.showing = False
            self.config(fg=self.real_fg, show="•" if self.secret else "")

    def _focus_out(self, _=None):
        if not self.get():
            self.showing = True
            self.config(show="", fg=self.PH_COLOR)
            self.insert(0, self.placeholder)

    def value(self):
        return "" if self.showing else self.get()

    def set(self, text):
        self.delete(0, "end")
        self.showing = False
        self.config(fg=self.real_fg, show="•" if self.secret else "")
        self.insert(0, text)
        self._focus_out()

    def clear(self):
        self.delete(0, "end")
        self.showing = False
        self._focus_out()


class LoginScreen(tk.Frame):
    """Two-mode front page: 'signin' (green panel left, 'New to Plutus?' right) and
    'signup' (gold panel left, 'Create Account' form right). Everything is drawn on one canvas
    so it scales with the window. Optional image files placed next to this script:
      statue.png / statue.jpg   (also plutus_statue.* or plutus_bg.*)  -> the statue photo
      plutus_logo.png / logo.png                                       -> the logo
    """
    REF_W, REF_H = 973, 617
    GOLD, CREAM = "#E8C98F", "#E5DBCB"
    DARK, DARK_H = "#173A31", "#0F2A23"
    STOPS = {
        "signin": [(0.0, (11, 41, 34)), (0.46, (118, 116, 84)), (1.0, (226, 202, 142))],
        "signup": [(0.0, (233, 201, 143)), (0.50, (124, 120, 84)), (1.0, (16, 50, 41))],
    }

    def __init__(self, parent, app):
        super().__init__(parent, bg=self.DARK)
        self.app = app
        self.mode = "signin"
        self.users = UserStore(app.registry.base)
        self._job = None
        self._bg = self._bg_key = self._logo = None
        self._statue = self._statue_loaded = None
        self.s = 1.0
        fams = set(tkfont.families(self))
        self.f_serif = next((f for f in ("DM Serif Display", "Georgia", "Times New Roman") if f in fams), "serif")
        self.f_bold_serif = "bold" if self.f_serif != "DM Serif Display" else "normal"
        self.f_sans = next((f for f in ("Poppins", "Segoe UI", "Arial") if f in fams), "Helvetica")

        self.c = tk.Canvas(self, highlightthickness=0, bd=0, bg=self.DARK)
        self.c.pack(fill="both", expand=True)
        self.c.bind("<Configure>", self._on_configure)

        spec = (("in_email", "Enter Email", False), ("in_pass", "Enter Password", True),
                ("up_user", "Username", False), ("up_email", "Enter Email", False),
                ("up_pass", "Enter Password", True))
        self.fields = {}
        for key, ph, secret in spec:
            e = PlaceholderEntry(self.c, ph, secret, bg=self.CREAM, insertbackground=self.DARK)
            e.bind("<Return>", lambda ev: self._submit())
            self.fields[key] = e

    # ---------------- helpers ----------------
    def F(self, n):
        return max(7, int(round(n * self.s)))

    def destroy(self):
        if self._job:
            try:
                self.after_cancel(self._job)
            except tk.TclError:
                pass
        super().destroy()

    def _on_configure(self, _=None):
        if self._job:
            self.after_cancel(self._job)
        self._job = self.after(40, self._render)

    @staticmethod
    def _lerp(stops, t):
        for (t0, c0), (t1, c1) in zip(stops, stops[1:]):
            if t <= t1:
                k = 0 if t1 == t0 else max(0.0, min(1.0, (t - t0) / (t1 - t0)))
                return tuple(int(a + (b - a) * k) for a, b in zip(c0, c1))
        return stops[-1][1]

    @staticmethod
    def _asset(*names):
        base = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
        for d in (getattr(sys, "_MEIPASS", None), base, os.getcwd()):
            if not d:
                continue
            for n in names:
                for ext in (".png", ".jpg", ".jpeg", ".webp"):
                    p = os.path.join(d, n + ext)
                    if os.path.exists(p):
                        return p
        return None

    def _load_statue(self):
        if not self._statue_loaded:
            self._statue_loaded = True
            p = self._asset("statue", "plutus_statue", "plutus_bg")
            if p:
                try:
                    from PIL import Image
                    self._statue = Image.open(p).convert("RGBA")
                except Exception as e:
                    print("Statue image error:", e)
        return self._statue

    # ---------------- background ----------------
    def _make_bg(self, w, h):
        try:
            from PIL import Image, ImageTk, ImageOps
        except ImportError:
            return None
        stops = self.STOPS[self.mode]
        strip = Image.new("RGB", (w, 1))
        strip.putdata([self._lerp(stops, x / max(w - 1, 1)) for x in range(w)])
        base = strip.resize((w, h))
        src = self._load_statue()
        if src is not None:
            rw = int(w * 0.50)
            if src.mode == "RGBA" and src.getchannel("A").getbbox():
                src = src.crop(src.getchannel("A").getbbox())      # drop the empty transparent margin
            sa_ = src.getchannel("A") if src.mode == "RGBA" else None
            rgb = src.convert("RGB")
            sc = max(rw / rgb.width, h / rgb.height)
            size = (max(1, int(rgb.width * sc)), max(1, int(rgb.height * sc)))
            rgb = rgb.resize(size, Image.Resampling.BILINEAR)
            lft, top = 0, int((size[1] - h) * 0.35)
            rgb = rgb.crop((lft, top, lft + rw, top + h))
            gray = ImageOps.autocontrast(ImageOps.grayscale(rgb), cutoff=1)
            if self.mode == "signin":
                tinted = ImageOps.colorize(gray, "#B09C66", "#FFF6D8")
                peak = 0.82
            else:
                tinted = ImageOps.colorize(gray, "#0A241D", "#B4C9BC")
                peak = 0.80
            fade_start, fade_end = 0, rw * 0.72
            ramp = Image.new("L", (rw, 1))
            ramp.putdata([
                int(255 * peak * max(0.0, min(1.0, (x - fade_start) / (fade_end - fade_start))))
                for x in range(rw)
            ])
            mask = ramp.resize((rw, h))
            if sa_ is not None:
                sa_ = sa_.resize(size, Image.Resampling.BILINEAR).crop((lft, top, lft + rw, top + h))
                from PIL import ImageChops, ImageFilter
                sa_ = sa_.filter(ImageFilter.GaussianBlur(max(2, int(10 * self.s))))   # soften the cut-out edge
                mask = ImageChops.multiply(mask, sa_)
            base.paste(tinted, (w - rw, 0), mask)
        return ImageTk.PhotoImage(base)

    def _draw_background(self, w, h):
        key = (self.mode, w, h)
        if self._bg_key != key:
            self._bg, self._bg_key = self._make_bg(w, h), key
        if self._bg:
            self.c.create_image(0, 0, image=self._bg, anchor="nw")
        else:  # no Pillow installed: plain gradient
            stops = self.STOPS[self.mode]
            for x in range(0, w, 3):
                col = "#%02x%02x%02x" % self._lerp(stops, x / max(w - 1, 1))
                self.c.create_rectangle(x, 0, x + 3, h, fill=col, outline="")

    def _draw_logo(self, w, h, color):
        c, s = self.c, self.s
        x, y = int(0.078 * w), int(0.105 * h)
        p = self._asset("plutus_logo", "logo")
        if p:
            try:
                from PIL import Image, ImageTk
                im = Image.open(p).convert("RGBA")
                alpha = im.getchannel("A")
                if alpha.getextrema()[0] == 255:      # opaque logo (gold artwork on a dark tile)
                    alpha = im.getchannel("R").point(lambda v: max(0, min(255, int((v - 70) * 255 / 110))))
                mark = Image.new("RGBA", im.size, color)
                mark.putalpha(alpha)
                box = alpha.getbbox()
                if box:
                    mark = mark.crop(box)
                th = int(66 * s)
                mark = mark.resize((max(1, int(mark.width * th / mark.height)), th), Image.Resampling.LANCZOS)
                self._logo = ImageTk.PhotoImage(mark)
                c.create_image(x, y, image=self._logo)
                return
            except Exception as e:
                print("Logo error:", e)
        c.create_text(x, y - 6 * s, text="P", fill=color, font=(self.f_serif, self.F(40), "italic"))
        c.create_text(x, y + 30 * s, text="Plutus Finance", fill=color, font=(self.f_sans, self.F(7), "bold"))

    # ---------------- drawing widgets ----------------
    def _pill_shape(self, x1, y1, x2, y2, fill, tags, **kw):
        c, bh = self.c, y2 - y1
        c.create_oval(x1, y1, x1 + bh, y2, fill=fill, outline="", tags=tags, **kw)
        c.create_oval(x2 - bh, y1, x2, y2, fill=fill, outline="", tags=tags, **kw)
        c.create_rectangle(x1 + bh / 2, y1, x2 - bh / 2, y2 + 0.5, fill=fill, outline="", tags=tags, **kw)

    def _pill(self, x, y, bw, bh, fill, shadow=True, tags=()):
        x1, y1, x2, y2 = x - bw / 2, y - bh / 2, x + bw / 2, y + bh / 2
        self._pill_shape(x1, y1, x2, y2, fill, tags)

    def _button(self, name, x, y, label, command):
        s, c = self.s, self.c
        bw, bh = 148 * s, 36 * s
        self._pill(x, y, bw, bh, self.DARK, tags=(name, name + "_f"))
        c.create_text(x, y, text=label, fill=self.CREAM, font=(self.f_sans, self.F(9), "bold"), tags=(name,))
        c.tag_bind(name, "<Enter>", lambda e: (c.itemconfigure(name + "_f", fill=self.DARK_H),
                                              c.config(cursor="hand2")))
        c.tag_bind(name, "<Leave>", lambda e: (c.itemconfigure(name + "_f", fill=self.DARK),
                                              c.config(cursor="")))
        c.tag_bind(name, "<Button-1>", lambda e: command())

    def _field(self, key, x, y):
        s, c = self.s, self.c
        bw, bh = 280 * s, 34 * s
        self._pill(x, y, bw, bh, self.CREAM)
        e = self.fields[key]
        e.config(font=(self.f_sans, self.F(10)))
        c.create_window(x, y, window=e, width=int(bw - bh), height=int(bh * 0.7))

    def _text(self, x, y, text, color, serif=False, size=11):
        font = ((self.f_serif, self.F(size), self.f_bold_serif) if serif else (self.f_sans, self.F(size)))
        return self.c.create_text(x, y, text=text, fill=color, font=font, justify="center")

    # ---------------- layout ----------------
    def _render(self):
        self._job = None
        c = self.c
        w, h = c.winfo_width(), c.winfo_height()
        if w < 100 or h < 100:
            return
        self.s = max(0.7, min(w / self.REF_W, h / self.REF_H, 1.8))
        c.delete("all")
        self._draw_background(w, h)
        cl, cr = 0.285 * w, 0.765 * w
        if self.mode == "signin":
            self._draw_logo(w, h, self.GOLD)
            self._text(cl, 0.27 * h, "Welcome to", self.GOLD, serif=True, size=27)
            self._text(cl, 0.366 * h, "Plutus Finance", self.GOLD, serif=True, size=27)
            self._text(cl, 0.46 * h, "Sign in With Email & Password", self.GOLD)
            self._field("in_email", cl, 0.52 * h)
            self._field("in_pass", cl, 0.60 * h)
            fg = self._text(cl, 0.68 * h, "Forgot Password?", self.GOLD)
            c.tag_bind(fg, "<Button-1>", lambda e: self.forgot_password())
            c.tag_bind(fg, "<Enter>", lambda e: c.config(cursor="hand2"))
            c.tag_bind(fg, "<Leave>", lambda e: c.config(cursor=""))
            self._button("btn_signin", cl, 0.745 * h, "SIGN IN", self.sign_in)
            self._text(cr, 0.47 * h, "New to Plutus?", self.DARK, serif=True, size=27)
            self._text(cr, 0.546 * h, "Sign up and join Plutus Finance now!", self.DARK)
            self._button("btn_goup", cr, 0.617 * h, "SIGN UP", lambda: self.set_mode("signup"))
        else:
            self._draw_logo(w, h, self.DARK)
            self._text(cl, 0.42 * h, "Welcome Back!", self.DARK, serif=True, size=27)
            self._text(cl, 0.50 * h, "Sign in With Email & Password", self.DARK)
            self._button("btn_goin", cl, 0.573 * h, "SIGN IN", lambda: self.set_mode("signin"))
            self._text(cr, 0.30 * h, "Create Account", self.GOLD, serif=True, size=27)
            self._text(cr, 0.40 * h, "Register with Email", self.GOLD)
            self._field("up_user", cr, 0.47 * h)
            self._field("up_email", cr, 0.55 * h)
            self._field("up_pass", cr, 0.625 * h)
            self._button("btn_signup", cr, 0.72 * h, "SIGN UP", self.sign_up)

    # ---------------- behaviour ----------------
    def set_mode(self, mode):
        self.focus_set()
        for e in self.fields.values():
            e.clear()
        self.mode = mode
        self._render()

    def _submit(self):
        self.sign_in() if self.mode == "signin" else self.sign_up()

    def sign_in(self):
        email, pwd = self.fields["in_email"].value().strip(), self.fields["in_pass"].value()
        if not email or not pwd:
            return messagebox.showwarning("Sign In", "Please enter both your email and password.")
        user = self.users.authenticate(email, pwd)
        if not user:
            return messagebox.showerror("Sign In", "Incorrect email or password.\n\n"
                                                   "New to Plutus? Click SIGN UP to create an account.")
        self.app.current_user = user["username"]
        self.app.show_selector()

    def sign_up(self):
        f = self.fields
        u, e, p = f["up_user"].value().strip(), f["up_email"].value().strip(), f["up_pass"].value()
        if not u or not e or not p:
            return messagebox.showwarning("Create Account", "Please fill in your username, email and password.")
        try:
            self.users.register(u, e, p)
        except ValueError as ex:
            return messagebox.showerror("Create Account", str(ex))
        messagebox.showinfo("Create Account", f"Account created. Welcome, {u}! You can now sign in.")
        self.set_mode("signin")
        self.fields["in_email"].set(e)

    def forgot_password(self):
        email = simpledialog.askstring("Forgot Password", "Enter your registered email address:", parent=self)
        if not email:
            return
        if not self.users.find(email):
            return messagebox.showerror("Forgot Password", "No account was found for that email address.")
        new = simpledialog.askstring("Reset Password", "Enter a new password (at least 6 characters):",
                                     show="*", parent=self)
        if new is None:
            return
        try:
            self.users.reset_password(email, new)
        except ValueError as ex:
            return messagebox.showerror("Reset Password", str(ex))
        messagebox.showinfo("Reset Password", "Password updated. You can now sign in.")


# ----------------------------------------------------------------------------------------
# Business selection screen
# ----------------------------------------------------------------------------------------
class BusinessSelector(tk.Frame):
    def __init__(self, parent, app, can_go_back):
        super().__init__(parent, bg=BG)
        self.app = app

        wrap = tk.Frame(self, bg=BG)
        wrap.place(relx=0.5, rely=0.48, anchor="center")

        top_bar = tk.Frame(wrap, bg=BG)
        top_bar.pack(fill="x", pady=(0, 16))

        if can_go_back:
            back = tk.Label(top_bar, text="\u2190 Back to workspace", bg=BG, fg=TEAL,
                            font=(FONT, 10, "bold"), cursor="hand2")
            back.pack(anchor="w", pady=(0, 6))
            back.bind("<Button-1>", lambda e: app.back_to_business())
        else:
            sign_out = tk.Label(top_bar, text="\u2190 Sign out", bg=BG, fg=MUTED,
                                font=(FONT, 10, "bold"), cursor="hand2")
            sign_out.pack(anchor="w", pady=(0, 6))
            sign_out.bind("<Button-1>", lambda e: app.show_login())

        tk.Label(top_bar, text="Select a business", bg=BG, fg=NAVY,
                 font=("Georgia", 24, "bold")).pack(anchor="w")
        tk.Label(top_bar, text="Open an existing company file or set up a new accounting period.",
                 bg=BG, fg=MUTED, font=(FONT, 11)).pack(anchor="w", pady=(2, 0))

        cols = tk.Frame(wrap, bg=BG)
        cols.pack(anchor="w")
        self._list_card(cols).grid(row=0, column=0, sticky="nsew", padx=(0, 28))
        self._form_card(cols).grid(row=0, column=1, sticky="nsew")

    @staticmethod
    def _card(parent, width, accent=PLUTUS_DARK):
        c = tk.Frame(parent, bg="white", highlightthickness=1, highlightbackground=BORDER)
        tk.Frame(c, width=width, height=1, bg="white").pack()
        return c

    def _list_card(self, parent):
        card = self._card(parent, width=500, accent="#173A31")
        tk.Label(card, text="Your businesses", bg="white", fg=NAVY,
                 font=("Georgia", 15, "bold")).pack(anchor="w", padx=22, pady=(18, 12))
        tk.Frame(card, height=1, bg=BORDER).pack(fill="x")

        items = self.app.registry.items
        if not items:
            tk.Label(card, text="No business yet. Create one using the form on the right.",
                     bg="white", fg=MUTED, font=(FONT, 10), wraplength=420,
                     justify="left").pack(anchor="w", padx=22, pady=24)
            return card

        for i, b in enumerate(items):
            row = tk.Frame(card, bg="white", padx=22, pady=14)
            row.pack(fill="x")

            info = tk.Frame(row, bg="white")
            info.pack(side="left", fill="x", expand=True)

            lbl_name = tk.Label(info, text=b["name"], bg="white", fg=NAVY,
                                font=(FONT, 12, "bold"), wraplength=260, justify="left")
            lbl_name.pack(anchor="w")

            sub = f"Period: {b['start']} to {b['end']}" + (f"  \u2022  Owner: {b['owner']}" if b.get("owner") else "")
            lbl_sub = tk.Label(info, text=sub, bg="white", fg=MUTED,
                               font=(FONT, 9), wraplength=260, justify="left")
            lbl_sub.pack(anchor="w", pady=(2, 0))

            def on_enter(e, r=row, inf=info, n=lbl_name, s=lbl_sub):
                for w in (r, inf, n, s):
                    w.config(bg="#FAF8F3")

            def on_leave(e, r=row, inf=info, n=lbl_name, s=lbl_sub):
                for w in (r, inf, n, s):
                    w.config(bg="white")

            for w in (row, info, lbl_name, lbl_sub):
                w.bind("<Enter>", on_enter)
                w.bind("<Leave>", on_leave)

            flat_button(row, "Delete", lambda r=b["id"], n=b["name"]: self.delete(r, n),
                        bg="white", fg=RED, hover="#FBEDEA", outline=RED, size=9, padx=12, pady=5).pack(
                            side="right", padx=(6, 0))
            flat_button(row, "Open", lambda r=b["id"]: self.app.open_business(r),
                        bg=PLUTUS_DARK, fg="white", hover=PLUTUS_HOVER, size=9, padx=14, pady=5).pack(side="right")

            if i < len(items) - 1:
                tk.Frame(card, height=1, bg=BORDER).pack(fill="x", padx=22)
        return card

    def _form_card(self, parent):
        card = self._card(parent, width=480, accent=PLUTUS_DARK)
        inner = tk.Frame(card, bg="white")
        inner.pack(fill="x", padx=28, pady=(18, 24))

        tk.Label(inner, text="Create new business", bg="white", fg=NAVY,
                 font=("Georgia", 15, "bold")).pack(anchor="w", pady=(0, 12))

        self.v_name, self.v_owner, self.v_s, self.v_e = (tk.StringVar() for _ in range(4))

        def label(t):
            tk.Label(inner, text=t, bg="white", fg=NAVY, font=(FONT, 10, "bold")).pack(anchor="w", pady=(10, 4))

        label("Business name")
        flat_entry(inner, self.v_name).pack(fill="x", ipady=8)

        label("Owner")
        flat_entry(inner, self.v_owner).pack(fill="x", ipady=8)

        dates = tk.Frame(inner, bg="white")
        dates.pack(fill="x", pady=(10, 0))
        dates.columnconfigure((0, 1), weight=1, uniform="d")
        for col, (t, var) in enumerate((("Period Start", self.v_s), ("Period End", self.v_e))):
            f = tk.Frame(dates, bg="white")
            f.grid(row=0, column=col, sticky="ew", padx=(0, 8) if col == 0 else 0)
            tk.Label(f, text=t, bg="white", fg=NAVY, font=(FONT, 10, "bold")).pack(anchor="w", pady=(0, 4))
            DateEntry(f, var, fmt="%m/%d/%Y", placeholder="mm/dd/yyyy", flat=True, width=10).pack(fill="x")

        self.v_sample = tk.BooleanVar(value=False)
        tk.Checkbutton(inner, text="Fill with sample transactions (for practice / demo)",
                       variable=self.v_sample, bg="white", fg=MUTED, activebackground="white",
                       font=(FONT, 10), selectcolor="white", highlightthickness=0, bd=0).pack(anchor="w", pady=(14, 0))

        flat_button(inner, "Create business", self.create, bg=PLUTUS_DARK, hover=PLUTUS_HOVER,
                    size=11, pady=11).pack(fill="x", pady=(16, 0))
        return card

    def create(self):
        name, owner = self.v_name.get().strip(), self.v_owner.get().strip()
        s, e = parse_date(self.v_s.get()), parse_date(self.v_e.get())
        if not name:
            return messagebox.showerror("Create business", "Business name is required.")
        if not s or not e:
            return messagebox.showerror("Create business", "Enter valid period start and end dates (mm/dd/yyyy).")
        if e < s:
            return messagebox.showerror("Create business", "Period end must be on or after the period start.")
        rid = self.app.create_business(name, owner, s.isoformat(), e.isoformat(), sample=self.v_sample.get())
        self.app.open_business(rid)

    def delete(self, rid, name):
        if messagebox.askyesno("Delete business",
                               f"Delete '{name}'?\n\nAll of its transactions, adjusting entries and reports data "
                               "will be permanently removed. This cannot be undone.", icon="warning"):
            self.app.delete_business(rid)
            self.app.show_selector()


class SettingsTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app, self.db = app, app.db
        f = ttk.LabelFrame(self, text=" Business & Accounting Period ", padding=12)
        f.pack(fill="x", padx=12, pady=12)
        self.v_name, self.v_owner, self.v_s, self.v_e, self.v_pin = (tk.StringVar() for _ in range(5))
        rows = (("Business Name", self.v_name, 50), ("Owner", self.v_owner, 50),
                ("Period Start", self.v_s, None), ("Period End", self.v_e, None),
                ("Supervisor PIN (for voiding)", self.v_pin, 16))
        for i, (lbl, var, w) in enumerate(rows):
            ttk.Label(f, text=lbl).grid(row=i, column=0, sticky="w", pady=4)
            if w is None:
                DateEntry(f, var).grid(row=i, column=1, sticky="w", padx=8)
            else:
                ttk.Entry(f, textvariable=var, width=w, show="*" if "PIN" in lbl else "").grid(
                    row=i, column=1, sticky="w", padx=8)
        ttk.Button(f, text="Save Settings", command=self.save).grid(row=5, column=1, sticky="w", padx=8, pady=8)
        g = ttk.LabelFrame(self, text=" Demo ", padding=12)
        g.pack(fill="x", padx=12)
        ttk.Label(g, text="Load a complete sample set (10 transactions + 6 adjusting entries) into this business. "
                          "Only works while it has no transactions.", wraplength=800).pack(anchor="w")
        ttk.Button(g, text="Load Sample Data", command=self.sample).pack(anchor="w", pady=6)
        ttk.Label(self, foreground="#555", wraplength=900, justify="left",
                  text=f"Data folder: {app.registry.base}\nDefault supervisor PIN: 1234 (change it above)."
                  ).pack(anchor="w", padx=14, pady=10)

    def refresh(self):
        self.v_name.set(self.db.get_setting("business_name"))
        self.v_owner.set(self.db.get_setting("owner"))
        self.v_s.set(self.db.get_setting("period_start"))
        self.v_e.set(self.db.get_setting("period_end"))
        self.v_pin.set(self.db.get_setting("supervisor_pin"))

    def save(self):
        s, e = parse_date(self.v_s.get()), parse_date(self.v_e.get())
        if not self.v_name.get().strip():
            return messagebox.showerror("Settings", "Business name is required.")
        if not s or not e or e < s:
            return messagebox.showerror("Settings", "Enter a valid period (start date on or before end date).")
        if not self.v_pin.get().strip():
            return messagebox.showerror("Settings", "Supervisor PIN cannot be empty.")
        self.db.set_setting("business_name", self.v_name.get().strip())
        self.db.set_setting("owner", self.v_owner.get().strip())
        self.db.set_setting("period_start", s.isoformat())
        self.db.set_setting("period_end", e.isoformat())
        self.db.set_setting("supervisor_pin", self.v_pin.get().strip())
        self.app.sync_registry()
        self.app.refresh_all()
        messagebox.showinfo("Settings", "Settings saved.")

    def sample(self):
        if not self.db.load_sample():
            return messagebox.showinfo("Sample data", "This business already has transactions, so sample data "
                                                      "was not loaded.")
        self.app.sync_registry()
        self.app.refresh_all()
        messagebox.showinfo("Sample data", "Sample data loaded. Open the report tabs to see the results.")


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_NAME)
        self.geometry("1280x780")
        self.minsize(1100, 680)
        self.configure(bg=BG)
        self.registry = Registry()
        self.db = self.current_id = self.main = self.selector = self.login = None
        self.tabs = {}
        self.current_user = None
        self._style()
        self._menu()
        if not self.registry.items:
            self.create_business("Plutus Finance Sample Business", "Juan Dela Cruz", "2026-12-01", "2026-12-31",
                                 sample=True)
        self.show_login()

    def _style(self):
        st = ttk.Style(self)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        st.configure(".", background=BG, foreground=NAVY, font=(FONT, 9), bordercolor=BORDER,
                     lightcolor=BG, darkcolor=BG, troughcolor=BG, focuscolor=BG)
        st.configure("TFrame", background=BG)
        st.configure("TLabel", background=BG, foreground=NAVY)
        st.configure("TLabelframe", background=BG, bordercolor=BORDER)
        st.configure("TLabelframe.Label", background=BG, foreground=MUTED, font=(FONT, 9, "bold"))
        st.configure("TEntry", fieldbackground="white", bordercolor=BORDER, padding=4)
        st.configure("TCombobox", fieldbackground="white", background="white", bordercolor=BORDER,
                     arrowcolor=NAVY, padding=3)
        st.map("TCombobox", fieldbackground=[("readonly", "white")], foreground=[("readonly", NAVY)],
               selectbackground=[("readonly", "white")], selectforeground=[("readonly", NAVY)])
        st.configure("TButton", padding=(10, 4), background="white", foreground=NAVY, bordercolor=BORDER,
                     relief="flat")
        st.map("TButton", background=[("active", SOFT), ("pressed", SOFT_D)])
        st.configure("Treeview", rowheight=26, font=(FONT, 9), background="white", fieldbackground="white",
                     foreground=NAVY, bordercolor=BORDER, borderwidth=0)
        st.map("Treeview", background=[("selected", "#DDE7E1")], foreground=[("selected", NAVY)])
        st.configure("Treeview.Heading", font=(FONT, 9, "bold"), background=SOFT, foreground=NAVY,
                     relief="flat", bordercolor=BORDER)
        st.map("Treeview.Heading", background=[("active", SOFT_D)])
        st.configure("TNotebook", background=BG, borderwidth=0, tabmargins=(0, 4, 0, 0))
        st.configure("TNotebook.Tab", padding=(10, 6), font=(FONT, 9, "bold"), background=SOFT,
                     foreground=MUTED, borderwidth=0)
        st.map("TNotebook.Tab", background=[("selected", "white")], foreground=[("selected", NAVY)])
        st.configure("TScrollbar", background="#D9D4C5", troughcolor=BG, bordercolor=BG, arrowcolor=NAVY)
        st.configure("TPanedwindow", background=BG)

    def _menu(self):
        m = tk.Menu(self)
        f = tk.Menu(m, tearoff=0)
        f.add_command(label="Switch Business...", command=self.show_selector)
        f.add_command(label="Sign Out", command=self.show_login)
        f.add_separator()
        f.add_command(label="Exit", command=self.destroy)
        m.add_cascade(label="File", menu=f)
        h = tk.Menu(m, tearoff=0)
        h.add_command(label="About", command=lambda: messagebox.showinfo(
            "About", f"{APP_NAME}\nAutomated Accounting Information System\nIT215 - Accounting Principles"))
        m.add_cascade(label="Help", menu=h)
        self.config(menu=m)

    # ---- business management ----
    def create_business(self, name, owner, start, end, sample=False):
        rid = self.registry.add(name, owner, start, end)
        init = {"business_name": name, "owner": owner, "period_start": start, "period_end": end}
        db = Accounting(self.registry.db_path(rid), init)
        if sample:
            db.load_sample()
            for k, v in init.items():
                db.set_setting(k, v)
        db.close()
        return rid

    def delete_business(self, rid):
        if rid == self.current_id:
            self.close_business()
        try:
            self.registry.delete(rid)
        except OSError as e:
            messagebox.showerror("Delete business", str(e))

    def sync_registry(self):
        if self.current_id and self.db:
            g = self.db.get_setting
            self.registry.update(self.current_id, name=g("business_name"), owner=g("owner"),
                                 start=g("period_start"), end=g("period_end"))

    def show_login(self):
        if self.main:
            self.main.pack_forget()
        if self.selector:
            self.selector.destroy()
            self.selector = None
        if self.login:
            self.login.destroy()
        self.login = LoginScreen(self, self)
        self.login.pack(fill="both", expand=True)
        self.title(f"{APP_NAME} - Sign In")

    def show_selector(self):
        if self.login:
            self.login.destroy()
            self.login = None
        if self.main:
            self.main.pack_forget()
        if self.selector:
            self.selector.destroy()
        self.selector = BusinessSelector(self, self, can_go_back=self.main is not None)
        self.selector.pack(fill="both", expand=True)
        self.title(APP_NAME)

    def back_to_business(self):
        if self.selector:
            self.selector.destroy()
            self.selector = None
        if self.main:
            self.main.pack(fill="both", expand=True)
            self.title(f"{APP_NAME} - {self.db.get_setting('business_name')}")

    def close_business(self):
        if self.main:
            self.main.destroy()
        if self.db:
            self.db.close()
        self.main = self.db = self.current_id = None
        self.tabs = {}

    def open_business(self, rid):
        if rid == self.current_id and self.main:
            return self.back_to_business()
        self.close_business()
        if self.selector:
            self.selector.destroy()
            self.selector = None
        self.db = Accounting(self.registry.db_path(rid))
        self.current_id = rid
        self._build_main()
        self.title(f"{APP_NAME} - {self.db.get_setting('business_name')}")

    # ---- main workspace for the open business ----
    def _build_main(self):
        self.main = tk.Frame(self, bg=BG)
        self.main.pack(fill="both", expand=True)
        hdr = tk.Frame(self.main, bg="white")
        hdr.pack(fill="x")
        tk.Frame(self.main, height=1, bg=BORDER).pack(fill="x")
        tk.Label(hdr, text=f"  {APP_NAME}", bg="white", fg=NAVY, font=("Georgia", 16, "bold")).pack(
            side="left", pady=10)
        flat_button(hdr, "Switch Business", self.show_selector, bg="white", fg=NAVY, hover=SOFT,
                    outline=BORDER, size=9).pack(side="right", padx=12)
        self.biz = tk.Label(hdr, bg="white", fg=MUTED, font=(FONT, 10))
        self.biz.pack(side="right", padx=8)
        self.nb = ttk.Notebook(self.main)
        self.nb.pack(fill="both", expand=True, padx=6, pady=6)
        j_modes = [("Original / Unadjusted records", "original"),
                   ("Adjusted records (with adjusting entries)", "adjusted"), ("Adjusting entries only", "adjusting")]
        l_modes = [("Original / Unadjusted records", "original"), ("Adjusted records", "adjusted")]
        spec = [("1. Chart of Accounts", COATab(self.nb, self)),
                ("2. Transactions", TransactionTab(self.nb, self)),
                ("3. General Journal", ReportView(self.nb, self, rep_journal, modes=j_modes)),
                ("4. General Ledger", ReportView(self.nb, self, rep_ledger, modes=l_modes, with_account=True)),
                ("5. Unadjusted TB", ReportView(self.nb, self, rep_tb_unadjusted)),
                ("6. Adjusting Entries", AdjustTab(self.nb, self)),
                ("7. Adjusted TB", ReportView(self.nb, self, rep_tb_adjusted)),
                ("8. Income Statement", ReportView(self.nb, self, rep_income)),
                ("Audit Trail", AuditTab(self.nb, self)),
                ("Settings", SettingsTab(self.nb, self))]
        for title, w in spec:
            self.nb.add(w, text=title)
            self.tabs[title] = w
        self.nb.bind("<<NotebookTabChanged>>", lambda e: self._refresh_current())
        self.refresh_all()

    def _refresh_current(self):
        w = self.nametowidget(self.nb.select())
        if hasattr(w, "refresh"):
            w.refresh()

    def refresh_all(self):
        if not self.db:
            return
        g = self.db.get_setting
        owner = f"   |   Owner: {g('owner')}" if g("owner") else ""
        self.biz.config(text=f"{g('business_name')}{owner}   |   {self.db.period_text()}")
        for w in self.tabs.values():
            if hasattr(w, "refresh_accounts"):
                w.refresh_accounts()
        for w in self.tabs.values():
            if hasattr(w, "refresh"):
                w.refresh()

    def void_dialog(self, kind, rec_id):
        if not messagebox.askyesno("Void posted record",
                                   "Voiding keeps the record in the audit trail but removes it from all reports.\n"
                                   "Supervisor authorization is required. Continue?"):
            return
        pin = simpledialog.askstring("Authorization", "Enter supervisor PIN:", show="*", parent=self)
        if pin is None:
            return
        if not self.db.check_pin(pin):
            return messagebox.showerror("Authorization", "Incorrect PIN.")
        reason = simpledialog.askstring("Void reason", "Reason for voiding:", parent=self)
        if reason is None:
            return
        try:
            self.db.void(kind, rec_id, reason)
        except ValueError as e:
            return messagebox.showerror("Void", str(e))
        self.refresh_all()

    def export(self, rep, kind):
        if not rep:
            return
        base = rep["title"].split("(")[0].strip().replace(" ", "_")
        try:
            if kind == "print":
                path = os.path.join(tempfile.gettempdir(), f"{base}_{dt.datetime.now():%H%M%S}.pdf")
                export_pdf(rep, path)
                if sys.platform.startswith("win"):
                    os.startfile(path)
                else:
                    import subprocess
                    subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", path])
                return
            ext, label = {"pdf": (".pdf", "PDF"), "xlsx": (".xlsx", "Excel"), "csv": (".csv", "CSV")}[kind]
            path = filedialog.asksaveasfilename(defaultextension=ext, initialfile=base + ext,
                                                filetypes=[(label + " file", "*" + ext)])
            if not path:
                return
            {"pdf": export_pdf, "xlsx": export_xlsx, "csv": export_csv}[kind](rep, path)
            messagebox.showinfo("Export", f"Saved:\n{path}")
        except ImportError as e:
            messagebox.showerror("Missing library", f"{e}\n\nInstall it with:\n  pip install reportlab openpyxl")
        except OSError as e:
            messagebox.showerror("Export failed", str(e))


def main():
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    App().mainloop()


if __name__ == "__main__":
    main()
