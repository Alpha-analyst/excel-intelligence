"""Audits a financial model workbook and proposes a fix for every problem.

Rules (severity):
    typed_over_formula   error    a typed number sits in a row of copied formulas
    pattern_break        error    one formula differs from the rest of its row
    sum_gap              error    a SUM stops one cell short of a block of numbers
    circular             error    cells that depend on themselves
    empty_reference      error    a formula points at a blank cell
    excel_error          error    a cell shows #DIV/0!, #REF!, #VALUE! ...
    stale_value          error    the saved value differs from what the formulas give
    unit_input           error    a rate typed as 12 instead of 12% (shows as 1200%)
    magic_number         warning  a constant typed inside a formula instead of an input cell
    unused_input         warning  an input nothing uses
    long_formula         info     a formula too long to review
"""
from __future__ import annotations

import re
from collections import Counter, defaultdict
from dataclasses import dataclass
from decimal import Decimal

from finengine.formulas import Evaluator, ExcelError, Unsupported, parse_ref, refs_in, relative_pattern
from finengine.readers.excel import Cell, Workbook
from openpyxl.formula import Tokenizer
from openpyxl.utils import get_column_letter

ERROR, WARNING, INFO = "error", "warning", "info"
SEVERITY = {"typed_over_formula": ERROR, "pattern_break": ERROR, "sum_gap": ERROR, "circular": ERROR, "empty_reference": ERROR,
            "excel_error": ERROR, "stale_value": ERROR, "unit_input": ERROR, "magic_number": WARNING, "unused_input": WARNING,
            "long_formula": INFO}
TITLES = {"typed_over_formula": "Typed number in a formula row", "pattern_break": "Formula breaks its row's pattern",
          "sum_gap": "SUM misses a cell", "circular": "Circular reference", "empty_reference": "Points at a blank cell",
          "excel_error": "Excel error value", "stale_value": "Saved value is out of date", "unit_input": "Rate typed as a whole number",
          "magic_number": "Constant typed inside a formula", "unused_input": "Input not used anywhere", "long_formula": "Formula hard to review"}
HARMLESS_CONSTANTS = {"0", "1", "2", "100", "12", "365", "1000", "10", "4"}   # sign flips, halves, %, months, days, quarters, scale
RATE_WORDS = re.compile(r"growth|rate|margin|wacc|yield|return|inflation|premium|cost of|tax|%", re.I)


@dataclass
class Issue:
    rule: str
    cell: str                    # Sheet!A1
    label: str                   # row label
    detail: str
    fix: str
    suggested: str = ""          # a formula to paste, when there is one

    @property
    def severity(self) -> str:
        return SEVERITY[self.rule]

    @property
    def title(self) -> str:
        return TITLES[self.rule]

    def to_dict(self) -> dict:
        return {"rule": self.rule, "severity": self.severity, "title": self.title, **self.__dict__}


def _show(v: object) -> str:
    if isinstance(v, Decimal):
        return f"{v.quantize(Decimal('0.01')):,}" if abs(v) >= 1 else f"{v.normalize():f}"
    return str(v)


def addr(sheet: str, row: int, col: int) -> str:
    return f"{sheet}!{get_column_letter(col)}{row}"


def apply_pattern(pattern: str, row: int, col: int) -> str:
    """Inverse of finengine.relative_pattern: turn R[0]C[-1] offsets back into A1 references for a cell."""
    def sub(m: re.Match) -> str:
        r, c = m.group(1), m.group(2)
        rr = f"${r}" if not r.startswith("[") else str(row + int(r[1:-1]))
        cc_n = int(c) if not c.startswith("[") else col + int(c[1:-1])
        cc = f"${get_column_letter(cc_n)}" if not c.startswith("[") else get_column_letter(cc_n)
        return f"{cc}{rr}"
    return re.sub(r"R(\[-?\d+\]|\d+)C(\[-?\d+\]|\d+)", sub, pattern)


class Auditor:
    def __init__(self, wb: Workbook):
        self.wb = wb
        self.issues: list[Issue] = []
        self.ev = Evaluator(wb)
        self.precedents: dict[tuple, set[tuple]] = defaultdict(set)
        self.dependents: dict[tuple, set[tuple]] = defaultdict(set)
        self._graph()

    # ----------------------------------------------------------------- helpers
    def label(self, c: Cell) -> str:
        return self.wb.label(c.sheet, c.row, c.col) or ""

    def add(self, rule: str, c: Cell | tuple, detail: str, fix: str, suggested: str = "") -> None:
        if isinstance(c, tuple):
            sheet, row, col = c
            lab = self.wb.label(sheet, row, col)
            a = addr(sheet, row, col)
        else:
            lab, a = self.label(c), c.addr
        self.issues.append(Issue(rule, a, lab, detail, fix, suggested))

    def _graph(self) -> None:
        for key, c in self.wb.cells.items():
            if not c.formula:
                continue
            for s, r1, c1, r2, c2 in refs_in(c.formula, c.sheet):
                if (r2 - r1 + 1) * (c2 - c1 + 1) > 5000:
                    continue
                for r in range(r1, r2 + 1):
                    for k in range(c1, c2 + 1):
                        self.precedents[key].add((s, r, k))
                        self.dependents[(s, r, k)].add(key)

    # ------------------------------------------------------------------- rules
    def run(self) -> list[Issue]:
        for fn in (self.rows, self.sums, self.cycles, self.empty_refs, self.errors_and_stale, self.inputs, self.constants):
            fn()
        order = {ERROR: 0, WARNING: 1, INFO: 2}
        self.issues.sort(key=lambda i: (order[i.severity], i.cell))
        return self.issues

    def rows(self) -> None:
        """Pattern breaks and typed numbers inside blocks of copied formulas, row by row."""
        for sheet in self.wb.sheets:
            rows = defaultdict(list)
            for (s, r, _k), c in self.wb.cells.items():
                if s == sheet:
                    rows[r].append(c)
            for cells in rows.values():
                cells.sort(key=lambda c: c.col)
                formulas = [c for c in cells if c.formula]
                if len(formulas) < 3:
                    continue
                pats = Counter(relative_pattern(c.formula, c.row, c.col) for c in formulas)
                top, n = pats.most_common(1)[0]
                first, last = formulas[0].col, formulas[-1].col
                if n >= 2 and n / len(formulas) >= 0.6:
                    for idx, c in enumerate(formulas):
                        p = relative_pattern(c.formula, c.row, c.col)
                        if idx == 0 and sum(1 for x in formulas[1:] if relative_pattern(x.formula, x.row, x.col) != top) == 0:
                            continue                     # the first cell usually links to actuals or an opening balance
                        if p != top:
                            good = "=" + apply_pattern(top.lstrip("="), c.row, c.col)
                            self.add("pattern_break", c, f"{c.addr} is {c.formula}; the other {n} cells in this row follow {good} when copied here.",
                                     "Copy the row's formula into this cell, or explain the exception in a note next to it.", good)
                for c in cells:
                    if not c.formula and c.is_number and first < c.col < last + 2 and c.col > first:
                        neighbours = [f for f in formulas if abs(f.col - c.col) <= 2]
                        if len(neighbours) >= 2 and n >= 2:
                            good = "=" + apply_pattern(top.lstrip("="), c.row, c.col)
                            self.add("typed_over_formula", c, f"{c.addr} holds the typed number {c.value} where the row calculates {good}.",
                                     "Replace the typed number with the formula, so it updates when inputs change.", good)

    def sums(self) -> None:
        for key, c in self.wb.cells.items():
            if not c.formula:
                continue
            for m in re.finditer(r"SUM\(\s*(\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)\s*\)", c.formula, re.I):
                s, r1, c1, r2, c2 = parse_ref(m.group(1), c.sheet)
                if r1 == r2:                         # horizontal
                    beyond = [(s, r1, c2 + 1), (s, r1, c1 - 1)]
                elif c1 == c2:
                    beyond = [(s, r2 + 1, c1), (s, r1 - 1, c1)]
                else:
                    continue
                for b in beyond:
                    bc = self.wb.cells.get(b)
                    if b == key or bc is None or b[2] < 1 or b[1] < 1:
                        continue
                    is_num = bc.is_number or (bc.formula and isinstance(bc.value, Decimal))
                    if is_num and not (bc.formula and re.search(r"SUM\(", bc.formula, re.I)):
                        if r1 == r2 and not self._same_block_h(s, r1, b[2]):
                            continue
                        if c1 == c2 and not self._same_block_v(s, b[1], c1, r1, r2):
                            continue
                        wider = self._extend(m.group(1), b)
                        self.add("sum_gap", c, f"{c.addr} adds {m.group(1)} but the next cell {addr(*b)} ({bc.value}) belongs to the same block and is left out.".replace(f"({bc.value})", f"({_show(bc.value)})"),
                                 "Extend the range to cover the whole block.", c.formula.replace(m.group(1), wider))

    def _same_block_h(self, s: str, r: int, col: int) -> bool:
        hdr = [self.wb.get(s, rr, col) for rr in range(1, r)]
        return any(h is not None and h.value not in (None, "") for h in hdr)

    def _same_block_v(self, s: str, r: int, col: int, r1: int, r2: int) -> bool:
        label = self.wb.label(s, r, col)
        return bool(label) and not re.search(r"total|sum", label, re.I)

    @staticmethod
    def _extend(rng: str, b: tuple) -> str:
        a, z = rng.split(":")
        bcell = f"{get_column_letter(b[2])}{b[1]}"
        ra = int(re.sub(r"\D", "", a))
        rb = b[1]
        ca = re.sub(r"[\d$]", "", a)
        cb = get_column_letter(b[2])
        if rb < ra or (rb == ra and cb < ca and len(cb) <= len(ca)):
            return f"{bcell}:{z}"
        return f"{a}:{bcell}"

    def cycles(self) -> None:
        index, low, stack, on, out, counter = {}, {}, [], set(), [], [0]
        nodes = [k for k, c in self.wb.cells.items() if c.formula]

        def strong(v):
            work = [(v, iter(sorted(self.precedents.get(v, ()))))]
            index[v] = low[v] = counter[0]
            counter[0] += 1
            stack.append(v)
            on.add(v)
            while work:
                node, it = work[-1]
                pushed = False
                for w in it:
                    if w not in self.wb.cells or not self.wb.cells[w].formula:
                        continue
                    if w not in index:
                        index[w] = low[w] = counter[0]
                        counter[0] += 1
                        stack.append(w)
                        on.add(w)
                        work.append((w, iter(sorted(self.precedents.get(w, ())))))
                        pushed = True
                        break
                    if w in on:
                        low[node] = min(low[node], index[w])
                if pushed:
                    continue
                work.pop()
                if work:
                    low[work[-1][0]] = min(low[work[-1][0]], low[node])
                if low[node] == index[node]:
                    comp = []
                    while True:
                        w = stack.pop()
                        on.discard(w)
                        comp.append(w)
                        if w == node:
                            break
                    if len(comp) > 1 or node in self.precedents.get(node, ()):
                        out.append(sorted(comp))
        for v in nodes:
            if v not in index:
                strong(v)
        for comp in out:
            path = " → ".join(addr(*k) for k in comp)
            self.add("circular", comp[0], f"These cells depend on each other: {path}.",
                     "Break the loop: work out one of these cells from values that do not depend on it. Turn on iterative calculation only if the loop is deliberate, and say so on the sheet.")

    def empty_refs(self) -> None:
        seen = set()
        for key, c in self.wb.cells.items():
            if not c.formula:
                continue
            for t in Tokenizer(c.formula).items:
                if t.type == "OPERAND" and t.subtype == "RANGE" and ":" not in t.value:
                    try:
                        s, r, k, _, _ = parse_ref(t.value, c.sheet)
                    except Unsupported:
                        continue
                    if (s, r, k) not in self.wb.cells and (key, s, r, k) not in seen and s in self.wb.dims:
                        seen.add((key, s, r, k))
                        self.add("empty_reference", c, f"{c.addr} uses {addr(s, r, k)}, which is blank, so Excel counts it as 0.",
                                 "Point the formula at the cell that holds the figure; check whether rows were inserted or deleted.")

    def errors_and_stale(self) -> None:
        circular = {i.cell for i in self.issues if i.rule == "circular"}
        for key, c in sorted(self.wb.cells.items()):
            if isinstance(c.value, str) and re.match(r"#(DIV/0!|REF!|VALUE!|N/A|NAME\?|NUM!|NULL!)", c.value, re.I):
                if not self._error_from_precedent(key):
                    self.add("excel_error", c, f"{c.addr} shows {c.value}.",
                             "Fix the cause (a zero denominator, a deleted reference, text in a sum) before hiding it with IFERROR.")
                continue
            if not c.formula or not isinstance(c.value, Decimal):
                continue
            try:
                got = self.ev.cell(*key)
            except (Unsupported, ExcelError, ZeroDivisionError, ArithmeticError):
                continue
            if not isinstance(got, Decimal):
                continue
            tol = max(abs(got), Decimal(1)) * Decimal("1e-7")
            if abs(got - c.value) > tol and c.addr not in circular:
                self.add("stale_value", c, f"{c.addr} was saved as {_show(c.value)}, but its formula gives {_show(got)}.",
                         "Recalculate (F9) and save again; if values were pasted over formulas, restore the formulas.")

    def _error_from_precedent(self, key: tuple) -> bool:
        """True when the error only passes through from a cell that already shows one (report the source, not every copy)."""
        for p in self.precedents.get(key, ()):
            pc = self.wb.cells.get(p)
            if pc is not None and isinstance(pc.value, str) and pc.value.startswith("#"):
                return True
        return False

    def inputs(self) -> None:
        for key, c in self.wb.cells.items():
            if c.formula or not c.is_number:
                continue
            lab = self.label(c)
            used = bool(self.dependents.get(key))
            row = self.wb.row_cells(c.sheet, c.row)
            single = sum(1 for x in row if x.is_number and not x.formula) == 1 and not any(x.formula for x in row)
            if not used and lab and single and c.sheet.lower().startswith(("input", "assum")):
                self.add("unused_input", c, f"The input '{lab}' ({c.value}) is not used by any formula.",
                         "Link it into the model or delete it, so readers do not assume it drives the result.")
            pct_fmt = "%" in (c.number_format or "")
            if lab and RATE_WORDS.search(lab) and Decimal(1) < c.value <= Decimal(100) and (pct_fmt or "%" in lab):
                self.add("unit_input", c, f"'{lab}' is {c.value}{' formatted as a percentage, so it reads ' + str(c.value * 100) + '%' if pct_fmt else ''}; "
                         "the model will use it as a multiple, not a percentage.",
                         f"Enter it as {c.value / 100} (or type {c.value}% so Excel stores {c.value / 100}).", str(c.value / 100))

    def constants(self) -> None:
        by_row = defaultdict(list)
        for c in self.wb.cells.values():
            if not c.formula:
                continue
            nums = [t.value for t in Tokenizer(c.formula).items if t.type == "OPERAND" and t.subtype == "NUMBER" and t.value not in HARMLESS_CONSTANTS]
            if nums:
                by_row[(c.sheet, c.row, tuple(nums))].append(c)
            if len(c.formula) > 180 or c.formula.upper().count("IF(") > 3:
                self.add("long_formula", c, f"{c.addr} is {len(c.formula)} characters with {c.formula.upper().count('IF(')} IFs.",
                         "Split it into helper rows with labels, so each step can be checked.")
        for (_sheet, row, nums), cells in by_row.items():
            cells.sort(key=lambda c: c.col)
            first = cells[0]
            where = first.addr if len(cells) == 1 else f"{first.addr}:{get_column_letter(cells[-1].col)}{row}"
            self.issues.append(Issue("magic_number", where, self.label(first),
                                     f"{where} {'has' if len(cells) == 1 else 'have'} {', '.join(nums)} typed into the formula ({first.formula}).",
                                     f"Put {', '.join(nums)} in a labelled input cell and refer to it, so a change is made once and is visible."))


def model_map(wb: Workbook, aud: Auditor) -> list[dict]:
    out = []
    for s in wb.sheets:
        cells = [c for c in wb.cells.values() if c.sheet == s]
        f = [c for c in cells if c.formula]
        inputs = [c for c in cells if not c.formula and c.is_number and aud.dependents.get((c.sheet, c.row, c.col))]
        outputs = [c for c in f if not aud.dependents.get((c.sheet, c.row, c.col))]
        out.append({"sheet": s, "cells": len(cells), "formulas": len(f), "inputs": len(inputs), "outputs": len(outputs),
                    "unique_patterns": len({relative_pattern(c.formula, c.row, c.col) for c in f})})
    return out


def audit(wb: Workbook) -> tuple[list[Issue], list[dict]]:
    a = Auditor(wb)
    issues = a.run()
    return issues, model_map(wb, a)
