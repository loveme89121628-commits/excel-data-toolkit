#!/usr/bin/env python3
"""Audit an .xlsx workbook for the problems that show up in most "please fix my
spreadsheet" tickets, and produce a short markdown report.

Usage:
    python excel_audit.py book.xlsx [-o report.md]

Checks
  1. formula errors cached in cells: #REF! #DIV/0! #VALUE! #N/A #NAME? #NUM! #NULL!
  2. formulas that reference sheets / named ranges that do not exist
  3. whole-column references (A:A) that make the file slow
  4. hard-coded numbers inside a column that is otherwise all formulas
  5. merged cells (breaks sorting/filtering) and hidden rows/columns
  6. empty header cells in the first row
  7. blank rows inside the used range

Dependencies: openpyxl
"""
from __future__ import annotations

import argparse
import re
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#N/A", "#NAME?", "#NUM!", "#NULL!")
SHEET_REF = re.compile(r"'([^']+)'!|([A-Za-z_][\w.]*)!")
WHOLE_COL = re.compile(r"\b[A-Z]{1,3}:[A-Z]{1,3}\b")


def audit(path: Path):
    wb = load_workbook(path, data_only=False)
    wb_val = load_workbook(path, data_only=True)
    findings = []

    for ws in wb.worksheets:
        ws_val = wb_val[ws.title]
        err_cells = []
        whole_col = []
        ghosts = Counter()
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    text = v
                    if WHOLE_COL.search(text):
                        whole_col.append(cell.coordinate)
                    for m in SHEET_REF.finditer(text):
                        name = m.group(1) or m.group(2)
                        if m.start() and text[m.start() - 1] == "#":
                            continue
                        if name and name not in wb.sheetnames and name not in ("SUM", "IF", "IFERROR",
                            "VLOOKUP", "XLOOKUP", "INDEX", "MATCH", "COUNTIF", "COUNTIFS", "SUMIF",
                            "SUMIFS", "AVERAGE", "IFS", "TEXT", "LEFT", "RIGHT", "MID", "TRIM",
                            "ROUND", "MAX", "MIN", "AND", "OR", "NOT", "CONCAT", "CONCATENATE",
                            "TODAY", "NOW", "DATE", "YEAR", "MONTH", "DAY", "LEN", "SUBSTITUTE"):
                            ghosts[name] += 1
                cached = ws_val[cell.coordinate].value
                if isinstance(cached, str) and cached.strip() in ERRORS:
                    err_cells.append((cell.coordinate, cached))

        if err_cells:
            findings.append(("公式错误值", ws.title, f"{len(err_cells)} 个单元格: "
                            + ", ".join(f"{c}={e}" for c, e in err_cells[:10])))
        if ghosts:
            findings.append(("引用了不存在的表/名称", ws.title,
                             ", ".join(f"{k}×{v}" for k, v in ghosts.items())))
        if whole_col:
            findings.append(("整列引用（拖慢计算）", ws.title,
                             f"{len(whole_col)} 处，例如 {', '.join(whole_col[:5])}"))
        if ws.merged_cells.ranges:
            findings.append(("合并单元格（影响筛选/排序）", ws.title,
                             ", ".join(str(r) for r in list(ws.merged_cells.ranges)[:5])))
        hidden_rows = [r for r, dim in ws.row_dimensions.items() if dim.hidden]
        hidden_cols = [c for c, dim in ws.column_dimensions.items() if dim.hidden]
        if hidden_rows or hidden_cols:
            findings.append(("隐藏行/列", ws.title,
                             f"行 {hidden_rows[:5]} 列 {hidden_cols[:5]}"))

        # header gaps + blank rows inside the used range
        max_col = ws.max_column
        if ws.max_row > 1:
            empty_headers = [get_column_letter(i) for i in range(1, max_col + 1)
                             if ws.cell(row=1, column=i).value in (None, "")]
            if empty_headers:
                findings.append(("首行表头空缺", ws.title, ", ".join(empty_headers)))
        blanks = [r for r in range(2, ws.max_row + 1)
                  if all(ws.cell(row=r, column=c).value in (None, "") for c in range(1, max_col + 1))]
        if blanks:
            findings.append(("数据区中间有空行", ws.title, f"{len(blanks)} 行，例如 {blanks[:6]}"))

        # column that is mostly formulas but has hard-coded numbers mixed in
        for c in range(1, max_col + 1):
            vals = [ws.cell(row=r, column=c).value for r in range(2, ws.max_row + 1)]
            vals = [v for v in vals if v not in (None, "")]
            formulas = sum(1 for v in vals if isinstance(v, str) and v.startswith("="))
            numbers = sum(1 for v in vals if isinstance(v, (int, float)))
            if formulas >= 1 and numbers >= 1:
                findings.append(("公式列里混入手填数字", ws.title,
                                 f"第 {get_column_letter(c)} 列: {formulas} 个公式 + {numbers} 个硬编码值"))

    return findings


def render(findings, path: Path) -> str:
    lines = [f"# 表格体检报告 — `{path.name}`", ""]
    if not findings:
        lines.append("未发现上述常见问题。")
        return "\n".join(lines)
    lines.append(f"共 {len(findings)} 项发现：")
    lines.append("")
    lines.append("| 问题 | 工作表 | 位置 / 详情 |")
    lines.append("| --- | --- | --- |")
    for kind, sheet, detail in findings:
        lines.append(f"| {kind} | {sheet} | {detail} |")
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("xlsx_path", type=Path)
    ap.add_argument("-o", "--output", type=Path, default=None)
    args = ap.parse_args()
    findings = audit(args.xlsx_path)
    text = render(findings, args.xlsx_path)
    if args.output:
        args.output.write_text(text + "\n", encoding="utf-8")
    print(text)


if __name__ == "__main__":
    main()
