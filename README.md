# Excel Intelligence

> This project is **Episode 15: The cell that lied** of [Alpha Analyst](https://alpha-analyst.github.io/#ep-excel-intelligence), my portfolio told as a manga.

**Live report:** https://alpha-analyst.github.io/excel-intelligence/

Audits a financial model in Excel the way a model reviewer would, and proposes a fix for every problem, most of them as a formula
to paste. It also writes a reviewed copy of the workbook with every flagged cell coloured and commented, plus an Audit sheet.

![Audit report](docs/screenshot.png)

## Checks

| Check | Severity | Example from the sample model |
|---|---|---|
| Typed number in a formula row | error | `Model!E4` holds 5800 where the row calculates `=D4*(1+Inputs!$B$11)` |
| Formula breaks its row's pattern | error | `Model!G13` discounts year 5 with year 4's period |
| SUM misses a cell | error | `=SUM(C14:F14)` leaves out the last forecast year |
| Circular reference | error | Net debt depends on equity value, which depends on net debt |
| Points at a blank cell | error | Terminal value uses a blank cell (counted as 0) instead of terminal growth |
| Excel error value | error | `#DIV/0!` from a finance cost typed as 0 (reported once at its source, not in every cell it spreads to) |
| Saved value out of date | error | Enterprise value saved as 6,123.45 while the formulas give something else |
| Rate typed as a whole number | error | Capex typed as 5 in a % cell, so the model uses 500% |
| Constant inside a formula | warning | Tax row uses `*0.25` instead of the Tax rate input |
| Input not used | warning | An "Inflation" input that drives nothing |
| Formula hard to review | info | Over 180 characters or more than three IFs |

The first formula in a row is allowed to differ (it usually links to actuals or an opening balance). Saved values are recalculated
in exact `Decimal` maths by [finengine](https://github.com/Alpha-analyst/finengine)'s formula engine, which the tests check against LibreOffice.

## The sample model

`samples/` holds a five-year DCF of Kajaria Ceramics. Its historical figures (FY2024–FY2026 sales, EBITDA, depreciation, net debt,
finance cost) are the company's reported consolidated figures; the forecast assumptions are illustrative. `samples/make_samples.py`
builds two versions and lets LibreOffice calculate and save them, as Excel would:

* `kajaria_dcf_clean.xlsx` raises **0** issues.
* `kajaria_dcf_with_errors.xlsx` has 10 planted mistakes. The audit finds all 10, plus 2 correct knock-on findings (the real
  Tax rate and Terminal growth inputs become unused once the mistakes bypass them), and nothing else. See `samples/answer_key.json`.

## Run it

```bash
pip install -e ".[dev]"
excelintel audit samples/kajaria_dcf_with_errors.xlsx
excelintel audit your_model.xlsx --annotate      # writes your_model.reviewed.xlsx; the original is not touched
excelintel audit your_model.xlsx --json
excelintel site                                  # rebuild docs/
pytest -q                                        # 10 tests
```

The command exits with code 1 when it finds errors, so it can run in CI on models kept in a repository.

## Limits

* Reads .xlsx; formulas outside the engine's set (lookups, dates, text functions) are not recalculated, so the stale-value check skips them rather than guessing.
* It finds mechanical mistakes, not bad assumptions: a 30% growth rate typed correctly is not flagged.
* Pattern checks work row by row; models laid out with years down the rows need the transposed check, which is not built yet.

MIT licence.
