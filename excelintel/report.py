"""HTML report of one audit."""
from __future__ import annotations

from collections import Counter

from .audit import TITLES, Issue
from .web import chip, e, page, table

FOOT = ('Excel Intelligence · <a href="https://github.com/Alpha-analyst/excel-intelligence">github.com/Alpha-analyst/excel-intelligence</a> · '
        "The sample model's historical figures are Kajaria Ceramics' reported numbers; its assumptions are illustrative and its mistakes are planted.")
KIND = {"error": "bad", "warning": "warn", "info": "info"}


def render(name: str, issues: list[Issue], mp: list[dict], clean: tuple[str, int] | None = None, downloads: list[tuple[str, str]] | None = None) -> str:
    cnt = Counter(i.severity for i in issues)
    rules = Counter(i.rule for i in issues)
    rows = "".join(f"""<tr><td>{chip(i.severity.capitalize(), KIND[i.severity])}</td><td><b>{e(i.title)}</b><br><span class="muted">{e(i.cell)}</span>
      {f'<br><span class="calc">{e(i.label)}</span>' if i.label else ''}</td><td>{e(i.detail)}</td>
      <td>{e(i.fix)}{f'<div class="calc">Paste: <code>{e(i.suggested)}</code></div>' if i.suggested else ''}</td></tr>""" for i in issues)
    map_rows = [[m["sheet"], m["cells"], m["formulas"], m["unique_patterns"], m["inputs"], m["outputs"]] for m in mp]
    rule_rows = [[TITLES[k], str(rules.get(k, 0))] for k in TITLES]
    dl = "".join(f'<li><a href="{e(h)}">{e(t)}</a></li>' for t, h in (downloads or []))
    clean_note = (f'<section class="panel"><div class="pad note">The same model without the planted mistakes (<b>{e(clean[0])}</b>) raises '
                  f'<b>{clean[1]}</b> issues, so every finding above comes from a planted mistake or its knock-on effect.</div></section>') if clean else ""
    body = f"""<h1>Excel Intelligence</h1>
<p class="lede">Audits a financial model in Excel the way a model reviewer would: typed numbers in formula rows, formulas that break their row's
pattern, SUMs that stop short, circular references, blank references, error values, out-of-date saved values, rates typed as whole
numbers, hidden constants and unused inputs. Every finding comes with a fix, and most with a formula to paste.</p>
<section class="panel"><div class="kpis">
 <div class="kpi"><b>{len(issues)}</b><span>issues in {e(name)}</span></div>
 <div class="kpi"><b>{cnt['error']}</b><span>errors (likely wrong numbers)</span></div>
 <div class="kpi"><b>{cnt['warning']}</b><span>warnings (fragile modelling)</span></div>
 <div class="kpi"><b>{sum(m['formulas'] for m in mp)}</b><span>formulas reviewed</span></div>
</div></section>
<section class="panel"><div class="panel-head"><h2>Findings</h2><p>Most serious first</p></div>
<div class="scroll"><table><thead><tr><th>Severity</th><th>Issue and cell</th><th>What is wrong</th><th>Fix</th></tr></thead><tbody>{rows}</tbody></table></div></section>
{clean_note}
<section class="panel"><div class="grid2"><div><div class="panel-head"><h2>Model map</h2><p>Per sheet</p></div>
{table(['Sheet', 'Cells', 'Formulas', 'Distinct formula patterns', 'Inputs used', 'Outputs'], map_rows)}</div>
<div><div class="panel-head"><h2>Checks run</h2><p>Issues found per check</p></div>{table(['Check', 'Issues'], rule_rows)}</div></div></section>
<section class="panel"><div class="panel-head"><h2>Files</h2><p>Download and open in Excel</p></div><div class="pad"><ul style="margin:0;padding-left:18px">{dl}</ul></div></section>"""
    return page("Excel Intelligence: financial model audit", body, "Audits Excel financial models and proposes a fix for every problem.", FOOT)
