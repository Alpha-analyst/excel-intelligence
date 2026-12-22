import json
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest
from finengine.formulas import Evaluator
from finengine.readers.excel import read_workbook

from excelintel import annotate
from excelintel.audit import apply_pattern, audit
from excelintel.cli import build_site, main

S = Path(__file__).resolve().parent.parent / "samples"
KEY = [tuple(x) for x in json.loads((S / "answer_key.json").read_text())]


def found(path):
    return sorted((i.rule, i.cell) for i in audit(read_workbook(path))[0])


def test_every_planted_mistake_found_and_nothing_else():
    assert found(S / "kajaria_dcf_with_errors.xlsx") == sorted(KEY)


def test_clean_model_raises_nothing():
    assert found(S / "kajaria_dcf_clean.xlsx") == []


def test_engine_agrees_with_libreoffice():
    wb = read_workbook(S / "kajaria_dcf_clean.xlsx")
    ev = Evaluator(wb)
    for (s, r, c), cell in wb.cells.items():
        if cell.formula and isinstance(cell.value, Decimal):
            assert abs(ev.cell(s, r, c) - cell.value) < Decimal("1e-6"), cell.addr


def test_suggested_fixes():
    issues = {i.cell: i for i in audit(read_workbook(S / "kajaria_dcf_with_errors.xlsx"))[0]}
    assert issues["Model!E4"].suggested == "=D4*(1+Inputs!$B$11)"
    assert issues["Model!G13"].suggested == "=1/(1+Inputs!$B$16)^G12"
    assert issues["Model!B16"].suggested == "=SUM(C14:G14)"
    assert issues["Inputs!B14"].suggested == "0.05"
    assert "Model!B21" in issues["Model!B20"].detail


def test_apply_pattern_roundtrip():
    assert apply_pattern("R[0]C[-1]*(1+Inputs!R11C2)", 4, 5) == "D4*(1+Inputs!$B$11)"


def _wb(tmp_path, build):
    wb = openpyxl.Workbook()
    build(wb.active)
    p = tmp_path / "t.xlsx"
    wb.save(p)
    return read_workbook(p)


def test_vertical_sum_gap(tmp_path):
    def b(ws):
        ws.title = "Calc"
        for r, (lab, v) in enumerate((("A", 1), ("B", 2), ("C", 3)), start=1):
            ws[f"A{r}"], ws[f"B{r}"] = lab, v
        ws["A5"], ws["B5"] = "Total", "=SUM(B1:B2)"
    rules = [(i.rule, i.cell) for i in audit(_wb(tmp_path, b))[0]]
    assert ("sum_gap", "Calc!B5") in rules


def test_self_reference_is_circular(tmp_path):
    def b(ws):
        ws.title = "Calc"
        ws["A1"], ws["B1"] = "Loop", "=B1+1"
    assert any(i.rule == "circular" for i in audit(_wb(tmp_path, b))[0])


def test_annotated_copy(tmp_path):
    bad = S / "kajaria_dcf_with_errors.xlsx"
    issues, _ = audit(read_workbook(bad))
    out = annotate.write(bad, issues, tmp_path / "r.xlsx")
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames[0] == "Audit" and wb["Audit"].max_row == 3 + len(issues)
    assert "Typed number" in wb["Model"]["E4"].comment.text
    assert wb["Model"]["G8"].comment is not None                  # every cell of a flagged range is marked


def test_cli_and_site(tmp_path, capsys, monkeypatch):
    assert main(["audit", str(S / "kajaria_dcf_clean.xlsx")]) == 0
    capsys.readouterr()
    assert main(["audit", str(S / "kajaria_dcf_with_errors.xlsx"), "--json"]) == 1
    assert len(json.loads(capsys.readouterr().out)["issues"]) == len(KEY)
    monkeypatch.setattr("excelintel.cli.DOCS", tmp_path)
    p = build_site(tmp_path)
    assert "raises <b>0</b> issues" in p.read_text(encoding="utf-8")
    assert (tmp_path / "kajaria_dcf_with_errors.reviewed.xlsx").exists()


def test_unreadable_file(tmp_path):
    p = tmp_path / "x.xlsx"
    p.write_text("not a workbook")
    with pytest.raises(SystemExit):
        main(["audit", str(p)])
