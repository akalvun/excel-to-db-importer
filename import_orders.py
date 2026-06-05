"""
Excel -> SQLite importer with validation and an HTML report.

Reads an Excel workbook of orders, validates every row, loads the valid
rows into a SQLite database, and writes a small HTML summary report.

Why this exists
---------------
Moving spreadsheet data into a real database by hand is slow and error
prone. This script does it in one pass: it checks each row, skips the bad
ones (and explains why), and reports exactly what happened -- fast and
without silent mistakes.

Usage
-----
    python import_orders.py --excel orders.xlsx --db orders.db

Configuration lives in config.ini (created automatically on first run),
so file paths and the sheet name are never hard-coded in the program.
"""

from __future__ import annotations

import argparse
import configparser
import sqlite3
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook


# --------------------------------------------------------------------------
# Configuration
# --------------------------------------------------------------------------
CONFIG_FILE = "config.ini"

DEFAULT_CONFIG = """\
# Settings for the Excel -> SQLite importer.
# Editing this file changes behaviour without touching the code.
[paths]
excel_file = orders.xlsx
database   = orders.db
report     = import_report.html

[excel]
sheet = Orders
"""


def load_config() -> configparser.ConfigParser:
    """Load config.ini, creating it with defaults on first run."""
    cfg = configparser.ConfigParser()
    if not Path(CONFIG_FILE).exists():
        Path(CONFIG_FILE).write_text(DEFAULT_CONFIG, encoding="utf-8")
    cfg.read(CONFIG_FILE, encoding="utf-8")
    return cfg


# --------------------------------------------------------------------------
# Validation
# --------------------------------------------------------------------------
@dataclass
class Result:
    """Outcome of one import run."""
    inserted: int = 0
    rejected: list[tuple[int, str]] = field(default_factory=list)  # (row_no, reason)
    started: float = field(default_factory=time.perf_counter)
    elapsed: float = 0.0


def parse_date(value) -> str | None:
    """Return an ISO date string (YYYY-MM-DD) or None if unparseable."""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if value is None:
        return None
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(str(value).strip(), fmt).date().isoformat()
        except ValueError:
            continue
    return None


def validate(row: dict, seen_ids: set[str]) -> tuple[bool, str]:
    """Check one row. Return (is_valid, reason_if_invalid)."""
    oid = str(row["OrderID"]).strip() if row["OrderID"] else ""
    if not oid:
        return False, "missing OrderID"
    if oid in seen_ids:
        return False, f"duplicate OrderID '{oid}'"

    product = row["Product"]
    if product is None or not str(product).strip():
        return False, "missing Product"

    try:
        qty = int(row["Quantity"])
    except (TypeError, ValueError):
        return False, f"Quantity is not a whole number ({row['Quantity']!r})"
    if qty <= 0:
        return False, f"Quantity must be positive ({qty})"

    try:
        price = float(row["UnitPrice"])
    except (TypeError, ValueError):
        return False, f"UnitPrice is not a number ({row['UnitPrice']!r})"
    if price < 0:
        return False, f"UnitPrice cannot be negative ({price})"

    if parse_date(row["OrderDate"]) is None:
        return False, f"OrderDate is invalid ({row['OrderDate']!r})"

    return True, ""


# --------------------------------------------------------------------------
# Database
# --------------------------------------------------------------------------
def ensure_schema(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS orders (
            order_id   TEXT PRIMARY KEY,
            product    TEXT    NOT NULL,
            quantity   INTEGER NOT NULL,
            unit_price REAL    NOT NULL,
            total      REAL    NOT NULL,
            order_date TEXT    NOT NULL
        )
        """
    )
    conn.commit()


# --------------------------------------------------------------------------
# Import
# --------------------------------------------------------------------------
def import_orders(excel_file: str, sheet: str, db_file: str) -> Result:
    result = Result()
    wb = load_workbook(excel_file, read_only=True, data_only=True)
    ws = wb[sheet]

    rows = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h else "" for h in next(rows)]

    conn = sqlite3.connect(db_file)
    ensure_schema(conn)
    seen_ids: set[str] = set()

    for excel_row_no, raw in enumerate(rows, start=2):  # row 1 is the header
        if raw is None or all(c is None for c in raw):
            continue
        row = dict(zip(header, raw))

        ok, reason = validate(row, seen_ids)
        if not ok:
            result.rejected.append((excel_row_no, reason))
            print(f"  row {excel_row_no:>3}:  SKIPPED  - {reason}")
            continue

        oid = str(row["OrderID"]).strip()
        qty = int(row["Quantity"])
        price = float(row["UnitPrice"])
        conn.execute(
            "INSERT INTO orders "
            "(order_id, product, quantity, unit_price, total, order_date) "
            "VALUES (?, ?, ?, ?, ?, ?)",
            (oid, str(row["Product"]).strip(), qty, price,
             round(qty * price, 2), parse_date(row["OrderDate"])),
        )
        seen_ids.add(oid)
        result.inserted += 1
        print(f"  row {excel_row_no:>3}:  OK       - {oid} ({row['Product']})")

    conn.commit()
    conn.close()
    wb.close()
    result.elapsed = time.perf_counter() - result.started
    return result


# --------------------------------------------------------------------------
# HTML report
# --------------------------------------------------------------------------
def write_report(result: Result, report_file: str, excel_file: str,
                 db_file: str) -> None:
    total = result.inserted + len(result.rejected)
    rate = (result.inserted / total * 100) if total else 0.0
    when = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    rejected_rows = "".join(
        f"<tr><td>{n}</td><td>{reason}</td></tr>"
        for n, reason in result.rejected
    ) or "<tr><td colspan='2'>None - every row was valid.</td></tr>"

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Import Report</title>
<style>
  body {{ font-family: Segoe UI, Arial, sans-serif; margin: 2rem; color: #222; }}
  h1 {{ margin-bottom: .2rem; }}
  .sub {{ color: #666; margin-top: 0; }}
  .cards {{ display: flex; gap: 1rem; margin: 1.5rem 0; flex-wrap: wrap; }}
  .card {{ flex: 1; min-width: 140px; padding: 1rem 1.2rem; border-radius: 10px;
          background: #f4f6f9; }}
  .card .n {{ font-size: 2rem; font-weight: 700; }}
  .ok    {{ color: #1c7c38; }}
  .bad   {{ color: #b5341f; }}
  table {{ border-collapse: collapse; width: 100%; margin-top: .5rem; }}
  th, td {{ text-align: left; padding: .5rem .7rem; border-bottom: 1px solid #e3e3e3; }}
  th {{ background: #305a8c; color: #fff; }}
  .foot {{ color: #888; font-size: .85rem; margin-top: 2rem; }}
</style>
</head>
<body>
  <h1>Import Report</h1>
  <p class="sub">{excel_file} &rarr; {db_file} &middot; {when}</p>

  <div class="cards">
    <div class="card"><div class="n">{total}</div>Rows read</div>
    <div class="card"><div class="n ok">{result.inserted}</div>Imported</div>
    <div class="card"><div class="n bad">{len(result.rejected)}</div>Rejected</div>
    <div class="card"><div class="n">{rate:.0f}%</div>Success rate</div>
    <div class="card"><div class="n">{result.elapsed*1000:.0f} ms</div>Time</div>
  </div>

  <h2>Rejected rows</h2>
  <table>
    <tr><th>Excel row</th><th>Reason</th></tr>
    {rejected_rows}
  </table>

  <p class="foot">Generated by import_orders.py</p>
</body>
</html>
"""
    Path(report_file).write_text(html, encoding="utf-8")


# --------------------------------------------------------------------------
# Entry point
# --------------------------------------------------------------------------
def main() -> None:
    cfg = load_config()
    ap = argparse.ArgumentParser(description="Import Excel orders into SQLite.")
    ap.add_argument("--excel", default=cfg["paths"]["excel_file"])
    ap.add_argument("--db", default=cfg["paths"]["database"])
    ap.add_argument("--report", default=cfg["paths"]["report"])
    ap.add_argument("--sheet", default=cfg["excel"]["sheet"])
    args = ap.parse_args()

    print(f"Reading {args.excel} (sheet '{args.sheet}') ...")
    result = import_orders(args.excel, args.sheet, args.db)
    write_report(result, args.report, args.excel, args.db)

    total = result.inserted + len(result.rejected)
    print("-" * 48)
    print(f"Done in {result.elapsed*1000:.0f} ms.")
    print(f"  {result.inserted} imported, {len(result.rejected)} rejected, "
          f"{total} read.")
    print(f"  Database: {args.db}")
    print(f"  Report:   {args.report}")


if __name__ == "__main__":
    main()
