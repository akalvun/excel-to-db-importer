# Excel to Database Importer

A Python tool that imports order data from an Excel workbook into a
**SQLite** database, validating every row along the way and producing a
clean **HTML report** of what was imported and what was rejected.

It was built to solve a real, everyday problem: moving spreadsheet data
into a proper database by hand is slow and easy to get wrong. This script
does it in one pass — fast, and without silent mistakes.

![Import report](docs/report.png)

## What it does

1. Reads an Excel file (`.xlsx`) sheet of orders
2. **Validates** each row:
   - missing `OrderID` or `Product`
   - `Quantity` not a positive whole number
   - `UnitPrice` not a number, or negative
   - invalid or unparseable `OrderDate`
   - duplicate `OrderID`
3. Inserts the valid rows into a SQLite database (computing `total = quantity × unit_price`)
4. Prints per-row progress to the console
5. Writes an **HTML report** with totals, success rate, timing, and the exact reason each bad row was skipped

## Why it's useful

- **No silent errors** — every rejected row is reported with a reason
- **Configurable** — file paths and sheet name live in `config.ini`, not in the code
- **Safe by design** — parameterised SQL (no string-built queries), credentials never hard-coded
- **Fast** — a typical sheet imports in milliseconds

## Tech stack

- Python 3
- `openpyxl` (read Excel)
- `sqlite3` (standard library — no database server needed)
- `configparser` (settings in `config.ini`)

## Project structure

```
import_orders.py   Main script: read, validate, import, report
make_sample.py     Generates a sample orders.xlsx (incl. some bad rows)
config.ini         Settings (created automatically on first run)
docs/report.png    Screenshot of the HTML report
```

## How to run

```bash
pip install openpyxl

# 1) create a sample workbook (optional — to try it out)
python make_sample.py

# 2) import it
python import_orders.py --excel orders.xlsx --db orders.db
```

Then open `import_report.html` in a browser.

All options can also be set in `config.ini`:

```ini
[paths]
excel_file = orders.xlsx
database   = orders.db
report     = import_report.html

[excel]
sheet = Orders
```

## Sample output

```
Reading orders.xlsx (sheet 'Orders') ...
  row   2:  OK       - ORD-1001 (Cotton T-Shirt)
  ...
  row  11:  SKIPPED  - Quantity is not a whole number ('ten')
  row  12:  SKIPPED  - duplicate OrderID 'ORD-1002'
------------------------------------------------
Done in 22 ms.
  10 imported, 5 rejected, 15 read.
```

## License

MIT — see [LICENSE](LICENSE).
