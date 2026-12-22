"""Build the sample models and their answer key.

A five-year DCF of Kajaria Ceramics. The historical figures (FY2024-FY2026 sales, EBITDA, depreciation, borrowings,
investments, finance cost) are the company's reported consolidated figures (via Screener.in); the forecast assumptions are
illustrative. `kajaria_dcf_clean.xlsx` should raise no errors or warnings; `kajaria_dcf_with_errors.xlsx` carries the
planted mistakes listed in answer_key.json. LibreOffice calculates and saves the values, as Excel would.

Run: python samples/make_samples.py
"""
from __future__ import annotations

import json
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

OUT = Path(__file__).parent
BANNER = ("SAMPLE MODEL built to test Excel Intelligence. Historical figures are Kajaria Ceramics' reported consolidated figures; "
          "forecast assumptions are illustrative. Not investment advice.")
HEAD = Font(bold=True)
INPUT = PatternFill("solid", fgColor="EAF2FE")


def build(path: Path, errors: bool) -> None:
    wb = openpyxl.Workbook()
    i = wb.active
    i.title = "Inputs"
    i["A1"] = BANNER
    i["A3"], i["B3"], i["C3"], i["D3"] = "Historical (₹ crore)", "FY2024", "FY2025", "FY2026"
    for r, (lab, vals) in enumerate((("Sales", (4474, 4635, 4830)), ("EBITDA", (706, 635, 869)), ("Depreciation", (148, 165, 169))), start=4):
        i[f"A{r}"] = lab
        for col, v in zip("BCD", vals, strict=True):
            i[f"{col}{r}"] = v
    i["A7"] = "EBITDA margin (historical)"
    for col in "BCD":
        i[f"{col}7"] = f"={col}5/{col}4"
        i[f"{col}7"].number_format = "0.0%"
    i["A9"] = "Interest cover FY2026 (x)"
    i["B9"] = "=D5/B24"
    i["A10"] = "Assumptions"
    rows = [("Revenue growth", 0.08, "0.0%"), ("EBITDA margin", 0.18, "0.0%"), ("Tax rate", 0.2517, "0.00%"),
            ("Capex % of sales", 5 if errors else 0.05, "0.0%"), ("Working capital % of extra sales", 0.15, "0.0%"),
            ("WACC", 0.12, "0.0%"), ("Terminal growth", 0.05, "0.0%"), ("Net debt FY2026 (₹ crore)", 190, "0"),
            ("Shares outstanding (crore)", 15.72, "0.00")]
    for r, (lab, v, fmt) in enumerate(rows, start=11):
        i[f"A{r}"], i[f"B{r}"] = lab, v
        i[f"B{r}"].number_format = fmt
        i[f"B{r}"].fill = INPUT
    i["A20"], i["B20"] = "Depreciation % of sales", "=D6/D4"
    i["A24"], i["B24"] = "Finance cost FY2026 (₹ crore)", 0 if errors else 23
    if errors:
        i["A22"], i["B22"] = "Deal fees % of equity value", 0.01
        i["A23"], i["B23"] = "Inflation", 0.045
    i.column_dimensions["A"].width = 34
    for c in ("A3", "A10"):
        i[c].font = HEAD

    m = wb.create_sheet("Model")
    m["A1"] = BANNER
    m["A3"] = "₹ crore"
    years = ["FY2026A", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031"]
    cols = "BCDEFG"
    for col, y in zip(cols, years, strict=True):
        m[f"{col}3"] = y
        m[f"{col}3"].font = HEAD
    labels = {4: "Revenue", 5: "EBITDA", 6: "Depreciation", 7: "EBIT", 8: "Tax", 9: "Capex", 10: "Change in working capital",
              11: "Free cash flow", 12: "Year", 13: "Discount factor", 14: "Present value of FCF"}
    for r, lab in labels.items():
        m[f"A{r}"] = lab
    m["B4"], m["B5"], m["B6"] = "=Inputs!D4", "=Inputs!D5", "=Inputs!D6"
    m["B7"] = "=B5-B6"
    for k, col in enumerate(cols[1:], start=1):
        prev = cols[k - 1]
        m[f"{col}4"] = f"={prev}4*(1+Inputs!$B$11)"
        m[f"{col}5"] = f"={col}4*Inputs!$B$12"
        m[f"{col}6"] = f"={col}4*Inputs!$B$20"
        m[f"{col}7"] = f"={col}5-{col}6"
        m[f"{col}8"] = f"={col}7*0.25" if errors else f"={col}7*Inputs!$B$13"
        m[f"{col}9"] = f"={col}4*Inputs!$B$14"
        m[f"{col}10"] = f"=({col}4-{prev}4)*Inputs!$B$15"
        m[f"{col}11"] = f"={col}7-{col}8+{col}6-{col}9-{col}10"
        m[f"{col}12"] = k
        m[f"{col}13"] = f"=1/(1+Inputs!$B$16)^{col}12"
        m[f"{col}14"] = f"={col}11*{col}13"
    summary = {16: ("Sum of present values", "=SUM(C14:G14)"),
               17: ("Terminal value", "=G11*(1+Inputs!B17)/(Inputs!B16-Inputs!B17)"),
               18: ("Present value of terminal value", "=B17*G13"),
               19: ("Enterprise value", "=B16+B18"),
               20: ("Net debt", "=Inputs!B18"),
               21: ("Equity value", "=B19-B20"),
               22: ("Value per share (₹)", "=B21/Inputs!B19")}
    for r, (lab, f) in summary.items():
        m[f"A{r}"], m[f"B{r}"] = lab, f
    if errors:
        m["E4"] = 5800                                              # typed over a formula
        m["G13"] = "=1/(1+Inputs!$B$16)^F12"                        # wrong period
        m["B16"] = "=SUM(C14:F14)"                                  # misses the last year
        m["B17"] = "=G11*(1+Inputs!B21)/(Inputs!B16-Inputs!B21)"   # blank cell instead of terminal growth
        m["B20"] = "=Inputs!B18+B21*Inputs!B22"                     # circular: net debt depends on equity value
    m.column_dimensions["A"].width = 32

    tmp = Path(tempfile.mkdtemp())
    raw = tmp / path.name
    wb.save(raw)
    outdir = Path(tempfile.mkdtemp())
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(outdir), str(raw)],
                   check=True, capture_output=True, timeout=180)
    shutil.move(outdir / path.name, path)
    shutil.rmtree(tmp, ignore_errors=True)
    shutil.rmtree(outdir, ignore_errors=True)
    if errors:
        set_saved_value(path, "Model", "B19", "6123.45")           # left over from an old version


def set_saved_value(path: Path, sheet: str, cell: str, value: str) -> None:
    idx = openpyxl.load_workbook(path).sheetnames.index(sheet) + 1
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == f"xl/worksheets/sheet{idx}.xml":
                xml, n = re.subn(rf'(<c r="{cell}"[^>]*>\s*<f[^>]*>[^<]*</f>\s*<v>)[^<]*(</v>)', rf"\g<1>{value}\g<2>", data.decode())
                assert n == 1, "saved value not found"
                data = xml.encode()
            zout.writestr(item, data)
    tmp.replace(path)


ANSWER_KEY = [
    ["typed_over_formula", "Model!E4"],
    ["pattern_break", "Model!G13"],
    ["sum_gap", "Model!B16"],
    ["circular", "Model!B20"],
    ["empty_reference", "Model!B17"],
    ["excel_error", "Inputs!B9"],
    ["stale_value", "Model!B19"],
    ["unit_input", "Inputs!B14"],
    ["magic_number", "Model!C8:G8"],
    ["unused_input", "Inputs!B23"],
    # consequences of the planted mistakes, correctly found: once tax is hard-coded and terminal growth points at a blank cell,
    # the real inputs are no longer used
    ["unused_input", "Inputs!B13"],
    ["unused_input", "Inputs!B17"],
]

if __name__ == "__main__":
    build(OUT / "kajaria_dcf_clean.xlsx", errors=False)
    build(OUT / "kajaria_dcf_with_errors.xlsx", errors=True)
    (OUT / "answer_key.json").write_text(json.dumps(ANSWER_KEY, indent=1) + "\n")
    print("wrote samples")
