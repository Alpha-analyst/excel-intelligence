"""Writes a reviewed copy of the workbook: every flagged cell coloured and commented, plus an 'Audit' sheet listing all issues.

The original file is never changed.
"""
from __future__ import annotations

import re
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import range_boundaries

from .audit import Issue

FILL = {"error": PatternFill("solid", fgColor="FEE4E2"), "warning": PatternFill("solid", fgColor="FEF0C7"), "info": PatternFill("solid", fgColor="F2F4F7")}


def cells_of(ref: str) -> tuple[str, list[str]]:
    sheet, _, rng = ref.partition("!")
    if ":" not in rng:
        return sheet, [rng]
    c1, r1, c2, r2 = range_boundaries(rng)
    from openpyxl.utils import get_column_letter
    return sheet, [f"{get_column_letter(c)}{r}" for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def write(src: Path, issues: list[Issue], dst: Path) -> Path:
    wb = openpyxl.load_workbook(src)
    for i in issues:
        sheet, cells = cells_of(i.cell)
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        for a in cells:
            c = ws[a]
            c.fill = FILL[i.severity]
            text = f"[{i.severity.upper()}] {i.title}\n{i.detail}\nFix: {i.fix}" + (f"\nSuggested: {i.suggested}" if i.suggested else "")
            old = c.comment.text + "\n\n" if c.comment else ""
            c.comment = Comment(old + text, "Excel Intelligence", width=360, height=160)
    if "Audit" in wb.sheetnames:
        del wb["Audit"]
    ws = wb.create_sheet("Audit", 0)
    ws.append(["Excel Intelligence review", f"{len(issues)} issues"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([])
    ws.append(["Severity", "Issue", "Cell", "Row label", "What is wrong", "Fix", "Suggested formula"])
    for c in ws[3]:
        c.font = Font(bold=True)
    for i in issues:
        ws.append([i.severity, i.title, i.cell, i.label, i.detail, i.fix, i.suggested])
        ws.cell(ws.max_row, 1).fill = FILL[i.severity]
        sheet, cells = cells_of(i.cell)
        if sheet in wb.sheetnames and re.match(r"^[A-Z]+\d+$", cells[0]):
            ws.cell(ws.max_row, 3).hyperlink = f"#'{sheet}'!{cells[0]}"
            ws.cell(ws.max_row, 3).font = Font(color="1570EF", underline="single")
    for col, w in zip("ABCDEFG", (10, 30, 16, 28, 70, 60, 34), strict=True):
        ws.column_dimensions[col].width = w
    dst.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dst)
    return dst
