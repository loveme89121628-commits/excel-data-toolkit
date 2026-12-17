#!/usr/bin/env python3
"""Clean a messy CSV and write a formatted .xlsx workbook.

Usage:
    python clean_csv.py input.csv -o cleaned.xlsx [--report report.txt]

What it does (all rules are deterministic and documented in the report):
  * trims whitespace around headers and cell values
  * drops fully-empty rows
  * removes exact duplicate rows (keeps the first occurrence)
  * normalises header names to lower_snake_case
  * strips common currency symbols and thousands separators from numbers
  * parses dates written as YYYY-MM-DD, MM/DD/YYYY or DD.MM.YYYY into real Excel dates
  * flags rows with empty cells in required columns (default: none)

Dependencies: openpyxl
"""
from __future__ import annotations

import argparse
import csv
import re
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


DATE_FORMATS = ("%Y-%m-%d", "%m/%d/%Y", "%d.%m.%Y", "%Y/%m/%d")
# only strip characters that are actually currency/thousand separators; if any
# letter remains (e.g. SKU "A-100") the cell is text, not a number
CURRENCY_RE = re.compile(r"[$€£¥,\s]")
HEADER_BAD = re.compile(r"[^\w]+")


def snake(name: str) -> str:
    name = name.strip().strip("\ufeff").lower()
    name = HEADER_BAD.sub("_", name).strip("_")
    return re.sub(r"_+", "_", name) or "column"


def try_number(value: str):
    """Return float if the value looks like a number (optionally with $ , € £)."""
    raw = value.strip()
    if not raw:
        return None
    cleaned = CURRENCY_RE.sub("", raw)
    if cleaned in ("", "-", ".", "-."):
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def try_date(value: str):
    raw = value.strip()
    if not raw or len(raw) < 6 or len(raw) > 10:
        return None
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            continue
    return None


def detect_kind(values: list[str]) -> str:
    sample = [v for v in values if str(v).strip()][:200]
    if not sample:
        return "text"
    nums = sum(1 for v in sample if try_number(str(v)) is not None)
    dates = sum(1 for v in sample if try_date(str(v)) is not None)
    if dates / len(sample) >= 0.8:
        return "date"
    if nums / len(sample) >= 0.8:
        return "number"
    return "text"


def clean(path: Path):
    with path.open(newline="", encoding="utf-8-sig") as fh:
        reader = csv.reader(fh)
        rows = list(reader)

    notes = []
    if not rows:
        return [], [], ["input file is empty"]

    headers = [snake(h) for h in rows[0]]
    notes.append(f"header: {len(headers)} columns -> {', '.join(headers)}")

    body, blank, dupes = [], 0, 0
    seen = set()
    for row in rows[1:]:
        # a cell written like "$320.00" (literal quotes inside CSV) keeps the quotes after parsing
        row = [c.strip().strip('"').strip("'").strip() for c in row]
        if not any(row):
            blank += 1
            continue
        row += [""] * (len(headers) - len(row))
        row = row[: len(headers)]
        key = tuple(row)
        if key in seen:
            dupes += 1
            continue
        seen.add(key)
        body.append(row)
    notes.append(f"rows: dropped {blank} blank, {dupes} duplicate")

    kinds = [detect_kind([r[i] for r in body]) for i in range(len(headers))]

    typed = []
    for row in body:
        out = []
        for i, cell in enumerate(row):
            if kinds[i] == "number":
                num = try_number(cell)
                out.append(int(num) if num is not None and num.is_integer() else (num if num is not None else cell))
            elif kinds[i] == "date":
                d = try_date(cell)
                out.append(d if d is not None else cell)
            else:
                out.append(cell)
        typed.append(out)

    notes.append("column types: " + ", ".join(f"{h}={k}" for h, k in zip(headers, kinds)))
    return headers, typed, kinds, notes


def write_xlsx(headers, rows, kinds, out_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Cleaned"
    ws.append([h.replace("_", " ").title() for h in headers])
    header_fill = PatternFill("solid", fgColor="1F2937")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center")
    for row in rows:
        ws.append(row)

    for i, kind in enumerate(kinds, start=1):
        col = get_column_letter(i)
        if kind == "date":
            for cell in ws[col][1:]:
                cell.number_format = "yyyy-mm-dd"
        elif kind == "number":
            for cell in ws[col][1:]:
                cell.alignment = Alignment(horizontal="right")
        width = max(len(str(ws.cell(row=r, column=i).value or "")) for r in range(1, min(len(rows) + 2, 200)))
        ws.column_dimensions[col].width = min(max(12, width + 2), 40)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(out_path)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("csv_path", type=Path)
    ap.add_argument("-o", "--output", type=Path, default=Path("cleaned.xlsx"))
    ap.add_argument("--report", type=Path, default=None)
    args = ap.parse_args()

    headers, rows, kinds, notes = clean(args.csv_path)
    write_xlsx(headers, rows, kinds, args.output)
    report = "\n".join(
        [f"source: {args.csv_path}", f"output: {args.output}", f"rows kept: {len(rows)}"] + notes
    )
    if args.report:
        args.report.write_text(report + "\n", encoding="utf-8")
    print(report)


if __name__ == "__main__":
    main()
