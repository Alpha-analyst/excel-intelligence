"""excelintel: command line.

    excelintel audit model.xlsx                  findings in the terminal
    excelintel audit model.xlsx --annotate       also writes model.reviewed.xlsx (flagged cells coloured and commented)
    excelintel audit model.xlsx --json
    excelintel site                              rebuild docs/ from the sample models
"""
from __future__ import annotations

import argparse
import json
import shutil
from pathlib import Path

from finengine.readers.documents import ReadError
from finengine.readers.excel import read_workbook

from . import annotate, report
from .audit import audit

ROOT = Path(__file__).resolve().parent.parent
SAMPLES, DOCS = ROOT / "samples", ROOT / "docs"


def build_site(out: Path = DOCS) -> Path:
    out.mkdir(parents=True, exist_ok=True)
    bad, good = SAMPLES / "kajaria_dcf_with_errors.xlsx", SAMPLES / "kajaria_dcf_clean.xlsx"
    issues, mp = audit(read_workbook(bad))
    clean_issues, _ = audit(read_workbook(good))
    for f in (bad, good):
        shutil.copy(f, out / f.name)
    annotate.write(bad, issues, out / "kajaria_dcf_with_errors.reviewed.xlsx")
    html = report.render(bad.name, issues, mp, (good.name, len(clean_issues)),
                         [("Model with planted mistakes (.xlsx)", bad.name), ("Reviewed copy: flagged cells coloured and commented, plus an Audit sheet (.xlsx)",
                           "kajaria_dcf_with_errors.reviewed.xlsx"), ("Clean model (.xlsx)", good.name)])
    p = out / "index.html"
    p.write_text(html, encoding="utf-8")
    (out / ".nojekyll").write_text("", encoding="utf-8")
    return p


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="excelintel", description="Audit a financial model workbook.")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("audit")
    a.add_argument("file", type=Path)
    a.add_argument("--annotate", action="store_true")
    a.add_argument("--json", action="store_true")
    sub.add_parser("site")
    args = ap.parse_args(argv)
    if args.cmd == "site":
        print(f"wrote {build_site()}")
        return 0
    try:
        wb = read_workbook(args.file)
    except ReadError as e:
        raise SystemExit(str(e)) from e
    issues, mp = audit(wb)
    if args.json:
        print(json.dumps({"issues": [i.to_dict() for i in issues], "map": mp}, indent=1))
    else:
        print(f"{args.file.name}: {len(issues)} issues")
        for i in issues:
            print(f"[{i.severity:7}] {i.cell:16} {i.title}: {i.detail}\n{'':27}Fix: {i.fix}" + (f" Paste: {i.suggested}" if i.suggested else ""))
    if args.annotate:
        dst = args.file.with_suffix(".reviewed.xlsx")
        annotate.write(args.file, issues, dst)
        print(f"reviewed copy: {dst}")
    return 1 if any(i.severity == "error" for i in issues) else 0


if __name__ == "__main__":
    raise SystemExit(main())
