"""Generate a sample orders.xlsx with a few intentionally bad rows,
so the importer's validation has something to catch."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

wb = Workbook()
ws = wb.active
ws.title = "Orders"

headers = ["OrderID", "Product", "Quantity", "UnitPrice", "OrderDate"]
ws.append(headers)
for c in range(1, len(headers) + 1):
    cell = ws.cell(row=1, column=c)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", start_color="305A8C")
    cell.alignment = Alignment(horizontal="center")

rows = [
    ["ORD-1001", "Cotton T-Shirt",   120, 12.50, "2026-03-01"],
    ["ORD-1002", "Denim Jeans",        45, 39.90, "2026-03-02"],
    ["ORD-1003", "Wool Sweater",       30, 54.00, "2026-03-02"],
    ["ORD-1004", "Leather Belt",       80, 19.95, "2026-03-03"],
    ["ORD-1005", "Silk Scarf",         60, 24.50, "2026-03-04"],
    ["ORD-1006", "Running Shoes",     150, 79.00, "2026-03-05"],
    ["ORD-1007", "Baseball Cap",      200,  9.99, "2026-03-05"],
    ["ORD-1008", "Winter Coat",        25, 129.0, "2026-03-06"],
    # --- intentionally problematic rows below ---
    ["ORD-1009", "",                   40, 15.00, "2026-03-07"],  # missing product
    ["ORD-1010", "Linen Shirt",      "ten", 29.0, "2026-03-08"],  # bad quantity
    ["ORD-1002", "Denim Jeans",        45, 39.90, "2026-03-02"],  # duplicate OrderID
    ["ORD-1011", "Cashmere Gloves",    35, -5.00, "2026-03-09"],  # negative price
    ["ORD-1012", "Suede Jacket",       18, 145.0, "not-a-date"],  # bad date
    ["ORD-1013", "Canvas Tote",       110, 14.25, "2026-03-10"],
    ["ORD-1014", "Flannel Shirt",      55, 34.50, "2026-03-11"],
]
for r in rows:
    ws.append(r)

for col, w in zip("ABCDE", (12, 18, 10, 11, 13)):
    ws.column_dimensions[col].width = w

wb.save("orders.xlsx")
print("orders.xlsx created with", len(rows), "rows")
