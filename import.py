#!/usr/bin/env python3
"""
Import an XTB history export (zip of xlsx files, one per XTB account) into
Ghostfolio.

Export format (XTB, since 2026-09-21)
-------------------------------------
The zip contains one sub-folder per XTB login, with one xlsx per account:

  11111111/PLN_11111111_<from>_<to>.xlsx    main account (PLN)
  11111111/IKE_22222222_<from>_<to>.xlsx    IKE  (PLN)
  11111111/IKZE_33333333_<from>_<to>.xlsx   IKZE (PLN)
  44444444/USD_44444444_<from>_<to>.xlsx    USD account

The file name prefix decides the Ghostfolio account and its currency:

  PLN  -> "XTB"       (PLN)     IKE -> "XTB IKE"  (PLN)
  USD  -> "XTB USD"   (USD)     IKZE -> "XTB IKZE" (PLN)
  EUR / GBP -> "XTB EUR" / "XTB GBP"

Accounts (and the "XTB" platform) are created on first use.

Each xlsx has 3 sheets, headers in column A, a small report header block
on top ("Account number", "Date from (UTC)", "Date to (UTC)", ...):

  - "Closed Positions": one row per closed (part of a) lot -> BUY + SELL.
    Rows of the same position closed at the same second and price (XTB
    splits them, e.g. 22 + 25 of one 47-share lot) are merged.
  - "Open Positions":  a summary row per instrument (Type == '') followed
    by one row per open lot (Type == 'BUY', position ID in the
    "Instrument/Position" column) -> BUY per lot. Always a snapshot of
    ALL open lots at report time, independent of the date range.
  - "Cash Operations": transaction log. Only "Dividend" rows are imported
    (as DIVIDEND, in the ACCOUNT currency - XTB credits dividends already
    converted, e.g. a US dividend on the PLN account is paid in PLN).
    The trailing "Total" row is the sum of all cash operations in the
    date range; for a full-history export that is the account's free cash,
    which is pushed as a Ghostfolio account balance snapshot.

Prices in the position sheets are in the instrument's currency, so trades
use the currency derived from the ticker suffix (see SUFFIX_MAP).

Full replace, with safety guards
--------------------------------
Ghostfolio's import endpoint has no deduplication, so every import fully
REPLACES the activities of each account present in the zip (delete all,
then import). That is only correct for a FULL-HISTORY export (XTB: date
range starting 2006-01-01). Before anything is deleted, all files are
parsed and checked; the whole zip is refused (nothing changed) if:

  - a file name / sheet layout isn't recognised (XTB changed the format),
  - an account that has activities in Ghostfolio would end up with none,
  - the export's "Date from" is later than the oldest activity already in
    Ghostfolio for that account (partial date-range export - importing it
    would delete the older history).

Usage:
  python3 import.py <path-to-zip>             import (full replace)
  python3 import.py --dry-run <path-to-zip>   parse + checks only, no writes
  python3 import.py --diagnose                report activity counts/dupes

A dry run is also forced when the file /data/input/DRY_RUN exists.

Output is also written to /data/last_import.log.

Required environment variables:
  GHOSTFOLIO_URL             e.g. http://ghostfolio:3333
  GHOSTFOLIO_SECURITY_TOKEN  the user's Security Token

On a successful (non-dry) import the zip is moved to /data/archive.
"""
import glob
import os
import re
import shutil
import sys
import tempfile
import zipfile
from datetime import datetime, timezone

import openpyxl
import requests

GHOSTFOLIO_URL = os.environ["GHOSTFOLIO_URL"].rstrip("/")
GHOSTFOLIO_SECURITY_TOKEN = os.environ["GHOSTFOLIO_SECURITY_TOKEN"]

DATA_DIR = "/data"
ARCHIVE_DIR = os.path.join(DATA_DIR, "archive")
DRY_RUN_MARKER = os.path.join(DATA_DIR, "input", "DRY_RUN")
LOG_FILE = os.path.join(DATA_DIR, "last_import.log")

PLATFORM_NAME = "XTB"

# XTB ticker suffix -> (Yahoo Finance suffix, instrument currency)
SUFFIX_MAP = {
    "PL": ("WA", "PLN"),
    "US": ("", "USD"),
    "DE": ("DE", "EUR"),
    "UK": ("L", "GBP"),
}

# xlsx file name prefix -> (Ghostfolio account name, account currency)
ACCOUNTS_BY_PREFIX = {
    "PLN": ("XTB", "PLN"),
    "IKE": ("XTB IKE", "PLN"),
    "IKZE": ("XTB IKZE", "PLN"),
    "USD": ("XTB USD", "USD"),
    "EUR": ("XTB EUR", "EUR"),
    "GBP": ("XTB GBP", "GBP"),
}

FILE_RE = re.compile(r"^(?P<prefix>[A-Z]+)_(?P<number>\d+)_.*\.xlsx$", re.IGNORECASE)

unmapped_suffixes = set()


class ImportRefused(Exception):
    """Raised (before any write) when the export must not be imported."""


# ---------------------------------------------------------------- logging

class _Tee:
    def __init__(self, *streams):
        self.streams = streams

    def write(self, s):
        for st in self.streams:
            st.write(s)
            st.flush()

    def flush(self):
        for st in self.streams:
            st.flush()


def setup_log():
    if os.path.isdir(DATA_DIR):
        # append: several zips may be imported one after another
        log = open(LOG_FILE, "a")
        log.write(f"\n# {datetime.now(timezone.utc).isoformat()}\n")
        sys.stdout = _Tee(sys.__stdout__, log)


# ---------------------------------------------------------------- helpers

def map_ticker(xtb_ticker):
    if not xtb_ticker:
        return None, None
    base, _, suf = str(xtb_ticker).partition(".")
    if suf in SUFFIX_MAP:
        yahoo_suf, currency = SUFFIX_MAP[suf]
    else:
        unmapped_suffixes.add(suf)
        yahoo_suf, currency = suf, "PLN"
    yahoo_ticker = f"{base}.{yahoo_suf}" if yahoo_suf else base
    return yahoo_ticker, currency


def num(v):
    if v in (None, ""):
        return 0.0
    return float(v)


def utc(dt):
    if dt is None:
        return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt


def to_iso(dt):
    dt = utc(dt)
    return dt.isoformat() if dt else None


def pos_id(v):
    if v in (None, ""):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def find_sheet(wb, name):
    for n in wb.sheetnames:
        if n.strip().lower() == name.lower():
            return wb[n]
    return None


def find_header(ws, expected, max_row=30):
    """Return (row_index, header list) of the first row whose leading cells
    equal `expected`, or (None, None)."""
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=max_row, values_only=True), start=1):
        if row and len(row) >= len(expected) and list(row[:len(expected)]) == expected:
            return i, list(row)
    return None, None


def rows_after(ws, hdr_idx, header):
    for row in ws.iter_rows(min_row=hdr_idx + 1, values_only=True):
        if not row or all(c in (None, "") for c in row):
            continue
        yield dict(zip(header, row))


def report_value(ws, label, max_row=10):
    for row in ws.iter_rows(min_row=1, max_row=max_row, values_only=True):
        if row and row[0] == label:
            return row[1]
    return None


# ---------------------------------------------------------------- parsing

def parse_closed(ws):
    hdr, header = find_header(ws, ["Instrument", "Ticker", "Category", "Type", "Volume"])
    if hdr is None:
        raise ImportRefused(f"'{ws.title}': header row not found - XTB format changed?")
    merged = {}
    for d in rows_after(ws, hdr, header):
        ticker, currency = map_ticker(d.get("Ticker"))
        if not ticker:
            continue  # "Profit/loss" total row
        open_t, close_t = utc(d.get("Open Time (UTC)")), utc(d.get("Close Time (UTC)"))
        key = (
            pos_id(d.get("Position ID")), ticker,
            open_t.replace(microsecond=0), num(d.get("Open Price")),
            close_t.replace(microsecond=0), num(d.get("Close Price")),
        )
        m = merged.setdefault(key, {"ticker": ticker, "currency": currency, "open": open_t,
                                    "close": close_t, "qty": 0.0, "fee": 0.0})
        m["qty"] += num(d.get("Volume"))
        m["fee"] += abs(num(d.get("Commission")))

    activities = []
    for (pid, _, _, open_price, _, close_price), m in merged.items():
        qty = round(m["qty"], 6)
        common = {"symbol": m["ticker"], "currency": m["currency"], "dataSource": "YAHOO", "quantity": qty}
        activities.append({**common, "type": "BUY", "date": to_iso(m["open"]), "unitPrice": open_price,
                           "fee": 0, "comment": f"XTB position {pid} (closed, opened)"})
        activities.append({**common, "type": "SELL", "date": to_iso(m["close"]), "unitPrice": close_price,
                           "fee": round(m["fee"], 2), "comment": f"XTB position {pid} (closed)"})
    return activities


def parse_open(ws):
    hdr, header = find_header(ws, ["Product", "Instrument/Position", "Ticker"])
    if hdr is None:
        raise ImportRefused(f"'{ws.title}': header row not found - XTB format changed?")
    activities = []
    for d in rows_after(ws, hdr, header):
        if d.get("Type") != "BUY":
            continue  # per-instrument summary rows have an empty Type
        ticker, currency = map_ticker(d.get("Ticker"))
        if not ticker:
            continue
        activities.append({
            "type": "BUY", "symbol": ticker, "currency": currency, "dataSource": "YAHOO",
            "date": to_iso(d.get("Open time (UTC)")),
            "quantity": num(d.get("Volume")),
            "unitPrice": num(d.get("Open price")),
            "fee": abs(num(d.get("Open Commission"))),
            "comment": f"XTB position {pos_id(d.get('Instrument/Position'))} (still open)",
        })
    return activities


def open_positions_currency(ws):
    """Currency from the summary block ('My Trades' | 'Open position value' |
    amount | currency). Empty for IKE/IKZE."""
    hdr, header = find_header(ws, ["Product", "Metric", "Amount", "Currency"])
    if hdr is None:
        return None
    for row in ws.iter_rows(min_row=hdr + 1, max_row=hdr + 6, values_only=True):
        if row and row[1] == "Open position value" and row[3]:
            return row[3]
    return None


def parse_cash(ws, account_currency):
    """-> (dividend activities, total, last operation time)"""
    hdr, header = find_header(ws, ["Type", "Instrument", "Ticker", "Category", "Time", "Amount"])
    if hdr is None:
        raise ImportRefused(f"'{ws.title}': header row not found - XTB format changed?")
    activities, total, last_time = [], None, None
    for d in rows_after(ws, hdr, header):
        typ = d.get("Type")
        if typ == "Total":
            total = round(num(d.get("Amount")), 2)
            continue
        t = d.get("Time")
        if t is not None and (last_time is None or t > last_time):
            last_time = t
        if typ not in ("Dividend", "DIVIDENT"):
            continue
        ticker, _ = map_ticker(d.get("Ticker"))
        if not ticker:
            continue
        activities.append({
            "type": "DIVIDEND", "symbol": ticker,
            # dividends are credited in the account currency, already converted
            "currency": account_currency, "dataSource": "YAHOO",
            "date": to_iso(t), "quantity": 1, "unitPrice": num(d.get("Amount")), "fee": 0,
            "comment": d.get("Comment") or "XTB dividend",
        })
    return activities, total, last_time


def parse_file(path):
    fname = os.path.basename(path)
    m = FILE_RE.match(fname)
    if not m or m.group("prefix").upper() not in ACCOUNTS_BY_PREFIX:
        raise ImportRefused(f"unrecognised file name {fname!r} (expected e.g. PLN_<nr>_..., IKE_, IKZE_, USD_)")
    prefix = m.group("prefix").upper()
    account_name, currency = ACCOUNTS_BY_PREFIX[prefix]

    wb = openpyxl.load_workbook(path, data_only=True)
    closed_ws = find_sheet(wb, "Closed Positions")
    open_ws = find_sheet(wb, "Open Positions")
    cash_ws = find_sheet(wb, "Cash Operations")
    if not (closed_ws or open_ws or cash_ws):
        raise ImportRefused(f"{fname}: none of the expected sheets found ({wb.sheetnames}) - XTB format changed?")

    if open_ws is not None:
        sheet_cur = open_positions_currency(open_ws)
        if sheet_cur and sheet_cur != currency:
            raise ImportRefused(f"{fname}: file name says {currency} but the sheet says {sheet_cur}")

    date_from = None
    for ws in (cash_ws, closed_ws):
        if ws is not None and date_from is None:
            date_from = utc(report_value(ws, "Date from (UTC)"))

    activities, balance, balance_date = [], None, None
    if closed_ws is not None:
        activities += parse_closed(closed_ws)
    if open_ws is not None:
        activities += parse_open(open_ws)
    if cash_ws is not None:
        divs, balance, last_time = parse_cash(cash_ws, currency)
        activities += divs
        date_to = utc(report_value(cash_ws, "Date to (UTC)"))
        balance_date = (date_to or utc(last_time) or datetime.now(timezone.utc)).strftime("%Y-%m-%d")

    return {
        "file": fname, "xtb_number": m.group("number"), "account_name": account_name,
        "currency": currency, "date_from": date_from, "activities": activities,
        "balance": balance, "balance_date": balance_date,
    }


# ---------------------------------------------------------------- Ghostfolio API

class Ghostfolio:
    def __init__(self):
        r = requests.post(f"{GHOSTFOLIO_URL}/api/v1/auth/anonymous",
                          json={"accessToken": GHOSTFOLIO_SECURITY_TOKEN}, timeout=30)
        r.raise_for_status()
        self.headers = {"Authorization": f"Bearer {r.json()['authToken']}"}

    def get(self, path, **params):
        r = requests.get(f"{GHOSTFOLIO_URL}{path}", headers=self.headers, params=params, timeout=60)
        r.raise_for_status()
        return r.json()

    def post(self, path, body, timeout=60):
        return requests.post(f"{GHOSTFOLIO_URL}{path}", headers=self.headers, json=body, timeout=timeout)

    def accounts(self):
        return self.get("/api/v1/account").get("accounts", [])

    def activities(self, account_id):
        return self.get("/api/v1/activities", accounts=account_id).get("activities", [])

    def platform_id(self):
        for p in self.get("/api/v1/platform"):
            if p["name"] == PLATFORM_NAME:
                return p["id"]
        r = self.post("/api/v1/platform", {"name": PLATFORM_NAME, "url": "https://xtb.com"})
        r.raise_for_status()
        return r.json()["id"]

    def create_account(self, name, currency, platform_id):
        r = self.post("/api/v1/account", {"name": name, "currency": currency, "platformId": platform_id})
        r.raise_for_status()
        return r.json()["id"]

    def delete_activities(self, account_id):
        r = requests.delete(f"{GHOSTFOLIO_URL}/api/v1/activities", headers=self.headers,
                            params={"accounts": account_id}, timeout=60)
        r.raise_for_status()
        return r.json()

    def set_balance(self, account_id, balance, date_str):
        r = self.post("/api/v1/account-balance", {"accountId": account_id, "balance": balance, "date": date_str})
        r.raise_for_status()

    def import_activities(self, account_id, activities):
        for a in activities:
            a["accountId"] = account_id
        chunk_size, total_ok = 50, 0
        for i in range(0, len(activities), chunk_size):
            chunk = activities[i:i + chunk_size]
            r = self.post("/api/v1/import", {"activities": chunk})
            if r.status_code < 400:
                total_ok += len(chunk)
                continue
            # One bad activity (e.g. a symbol Yahoo has no data for) fails the
            # whole chunk - retry one by one so only the bad rows are skipped.
            print(f"  chunk of {len(chunk)} failed ({r.status_code}), retrying one by one: {r.text[:300]}")
            for a in chunk:
                r2 = self.post("/api/v1/import", {"activities": [a]})
                if r2.status_code < 400:
                    total_ok += 1
                else:
                    print(f"    SKIPPED {a['type']} {a['symbol']} on {a['date']}: {r2.text[:200]}")
        print(f"  imported {total_ok}/{len(activities)} activities")


# ---------------------------------------------------------------- main flow

def parse_activity_date(s):
    return datetime.fromisoformat(s.replace("Z", "+00:00"))


def run_import(zip_path, dry_run):
    print(f"Processing {zip_path}{'  [DRY RUN - nothing will be changed]' if dry_run else ''}")

    with tempfile.TemporaryDirectory() as tmp:
        with zipfile.ZipFile(zip_path) as zf:
            zf.extractall(tmp)
        files = sorted(glob.glob(os.path.join(tmp, "**", "*.xlsx"), recursive=True))
        if not files:
            raise ImportRefused("no .xlsx files in the zip")
        parsed = [parse_file(f) for f in files]

    names = [p["account_name"] for p in parsed]
    dupes = {n for n in names if names.count(n) > 1}
    if dupes:
        raise ImportRefused(f"more than one file maps to account(s) {sorted(dupes)}")

    gf = Ghostfolio()
    existing = {a["name"]: a for a in gf.accounts()}

    # ---- checks, before ANY write
    problems = []
    for p in parsed:
        acc = existing.get(p["account_name"])
        p["account_id"] = acc["id"] if acc else None
        old = gf.activities(acc["id"]) if acc else []
        p["existing_count"] = len(old)
        oldest = min((parse_activity_date(a["date"]) for a in old), default=None)

        print(f"--- {p['file']} -> '{p['account_name']}' ({p['currency']}, XTB #{p['xtb_number']}) ---")
        print(f"  export from: {p['date_from']}, parsed activities: {len(p['activities'])}, "
              f"cash balance: {p['balance']} ({p['balance_date']})")
        print(f"  in Ghostfolio now: {'(new account)' if not acc else f'{len(old)} activities, oldest {oldest}'}"
              + (f", account currency {acc.get('currency')}" if acc else ""))

        if acc and acc.get("currency") != p["currency"]:
            problems.append(f"{p['account_name']}: Ghostfolio account currency is {acc.get('currency')}, "
                            f"export is {p['currency']}")
        if old and not p["activities"]:
            problems.append(f"{p['account_name']}: export has 0 activities but Ghostfolio has {len(old)} "
                            f"- would wipe the account")
        if oldest and p["date_from"] and p["date_from"] > oldest:
            problems.append(f"{p['account_name']}: export starts {p['date_from']:%Y-%m-%d} but Ghostfolio has "
                            f"activities from {oldest:%Y-%m-%d} - partial export would delete older history. "
                            f"Export FULL history from XTB (date from 2006-01-01).")

    if unmapped_suffixes:
        print(f"WARNING: unmapped ticker suffixes {unmapped_suffixes} (assumed PLN, no Yahoo suffix change)")

    if problems:
        raise ImportRefused("\n  - " + "\n  - ".join(problems))

    if dry_run:
        print("DRY RUN OK - all checks passed, nothing changed. Remove input/DRY_RUN to import for real.")
        return False

    # ---- writes
    platform_id = gf.platform_id()
    for p in parsed:
        print(f"=== {p['account_name']} ===")
        if p["account_id"] is None:
            p["account_id"] = gf.create_account(p["account_name"], p["currency"], platform_id)
            print(f"  created account ({p['currency']})")
        elif p["existing_count"]:
            print(f"  reset: deleted {gf.delete_activities(p['account_id'])} existing activities")
        gf.import_activities(p["account_id"], p["activities"])
        if p["balance"] is not None:
            gf.set_balance(p["account_id"], p["balance"], p["balance_date"])
            print(f"  set cash balance: {p['balance']} {p['currency']} ({p['balance_date']})")
    return True


def diagnose():
    """Activity counts + exact duplicates per XTB account (read-only).
    Written to /data/diagnose_report.txt as well."""
    lines = []

    def emit(s=""):
        print(s)
        lines.append(s)

    gf = Ghostfolio()
    for acc in gf.accounts():
        if acc["name"] not in {n for n, _ in ACCOUNTS_BY_PREFIX.values()}:
            continue
        activities = gf.activities(acc["id"])
        emit(f"=== {acc['name']} (id={acc['id']}, currency={acc.get('currency')}) ===")
        emit(f"  balance: {acc.get('balance')}")
        emit(f"  total activities: {len(activities)}")
        seen = {}
        for a in activities:
            symbol = (a.get("SymbolProfile") or {}).get("symbol") or a.get("symbol")
            key = (a.get("type"), symbol, a.get("date"), a.get("quantity"), a.get("unitPrice"))
            seen[key] = seen.get(key, 0) + 1
        dupes = {k: v for k, v in seen.items() if v > 1}
        if dupes:
            emit(f"  DUPLICATE activities found ({len(dupes)} distinct combos duplicated):")
            for (type_, symbol, date, qty, price), count in sorted(dupes.items(), key=lambda kv: -kv[1])[:30]:
                emit(f"    x{count}  {type_} {symbol} qty={qty} price={price} date={date}")
        else:
            emit("  no exact-duplicate activities found")
        emit()

    if os.path.isdir(DATA_DIR):
        with open(os.path.join(DATA_DIR, "diagnose_report.txt"), "w") as f:
            f.write("\n".join(lines) + "\n")
        print("Wrote /data/diagnose_report.txt")


def main():
    args = sys.argv[1:]
    if args == ["--diagnose"]:
        diagnose()
        return

    dry_run = "--dry-run" in args
    args = [a for a in args if a != "--dry-run"]
    if len(args) != 1:
        print("Usage: import.py [--dry-run] <path-to-zip>\n       import.py --diagnose")
        sys.exit(1)
    if os.path.exists(DRY_RUN_MARKER):
        dry_run = True

    setup_log()
    zip_path = args[0]
    try:
        imported = run_import(zip_path, dry_run)
    except ImportRefused as e:
        print(f"IMPORT REFUSED - nothing was changed in Ghostfolio:{e}")
        sys.exit(2)

    if imported:
        os.makedirs(ARCHIVE_DIR, exist_ok=True)
        dest = os.path.join(ARCHIVE_DIR, os.path.basename(zip_path))
        shutil.move(zip_path, dest)
        print(f"Archived to {dest}")
    print("Done.")


if __name__ == "__main__":
    main()
