#!/usr/bin/env python3
"""Build sample/broken_book.xlsx used to demo excel_audit.py.

The workbook deliberately contains the mistakes the audit catches:
  * a #DIV/0! and a #REF! value
  * a formula pointing at a sheet that no longer exists
  * whole-column SUM ranges
  * a merged title cell and a hidden column
  * an empty header cell and a blank row in the middle of the data
  * a formula column where two rows were overwritten with typed numbers
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

out = Path(__file__).parent / "sample" / "broken_book.xlsx"
out.parent.mkdir(exist_ok=True)
wb = Workbook()
ws = wb.active
ws.title = "Orders"
ws.merge_cells("A1:E1")
ws["A1"] = "Q4 Order Report"

ws.append([])
ws.append(["order id", "qty", "price", "line total", None])
rows = [
    ("A-1", 2, 10, 20),
    ("A-2", 3, 15, 45),
    ("A-3", 0, 15, None),
    ("A-4", 1, 15, None),
    ("A-5", 4, 9, 36),
    ("A-6", 2, 7, 14),
    ("A-7", 5, 8, 55),
    ("A-8", 1, 12, 12),
]
for i, (oid, qty, price, total) in enumerate(rows, start=4):
    ws.cell(row=i, column=1, value=oid)
    ws.cell(row=i, column=2, value=qty)
    ws.cell(row=i, column=3, value=price)
    if total is not None:
        ws.cell(row=i, column=4, value=total)          # hard-coded
    else:
        ws.cell(row=i, column=4, value=f"=B{i}*C{i}")   # formula
# blank row inside the data
ws.cell(row=12, column=1, value=None)
ws.cell(row=13, column=1, value="A-9")
ws.cell(row=13, column=2, value=1)
ws.cell(row=13, column=3, value="#DIV/0!")
ws.cell(row=13, column=4, value=1)

ws["G2"] = "=SUM(D:D)"
ws["G3"] = "=VLOOKUP(A4,TaxRates!A:B,2,FALSE)"
ws["G4"] = "=#REF!+1"
ws.column_dimensions["E"].hidden = True
ws["E2"] = "internal note"

wb.save(out)
print("wrote", out)
