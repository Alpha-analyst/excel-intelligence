"""Shared page shell for the Alpha portfolio sites (design tokens from FinAudit AI's DESIGN.md)."""
from __future__ import annotations

import html

CSS = """
:root{--ink:#15181D;--ink-2:#475467;--muted:#667085;--line:#E4E7EC;--canvas:#F6F7F9;--panel:#fff;--primary:#1570EF;--primary-soft:#EAF2FE;--error:#B42318;--error-bg:#FEF3F2;--warn:#B54708;--warn-bg:#FFFAEB;--ok:#067647;--ok-bg:#ECFDF3}
*{box-sizing:border-box}
body{margin:0;background:var(--canvas);color:var(--ink);font:14px/1.5 "Instrument Sans",system-ui,-apple-system,"Segoe UI",sans-serif;font-variant-numeric:tabular-nums}
a{color:var(--primary)}
.wrap{max-width:1240px;margin:0 auto;padding:32px 24px 64px}
h1{font-size:28px;line-height:1.2;font-weight:600;margin:0 0 8px}
h2{font-size:20px;line-height:1.2;font-weight:600;margin:0}
h3{font-size:16px;font-weight:600;margin:0 0 6px}
.lede{font-size:16px;color:var(--ink-2);max-width:780px;margin:0}
.crumb{font-size:13px;color:var(--muted);margin-bottom:12px}
.panel{background:var(--panel);border:1px solid var(--line);border-radius:10px;margin-top:24px;overflow:hidden}
.panel-head{display:flex;justify-content:space-between;align-items:baseline;gap:16px;padding:16px 20px;border-bottom:1px solid var(--line);flex-wrap:wrap}
.panel-head p{margin:0;color:var(--muted);font-size:13px}
.pad{padding:16px 20px}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr))}
.kpi{padding:16px 20px;border-right:1px solid var(--line);border-bottom:1px solid var(--line);margin-bottom:-1px}
.kpi b{display:block;font-size:24px;font-weight:600;line-height:1.2}
.kpi span{color:var(--muted);font-size:13px}
table{border-collapse:collapse;width:100%}
th,td{padding:9px 14px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
th{font-weight:500;color:var(--ink-2);font-size:13px;background:#FBFCFD}
td.n,th.n{text-align:right;white-space:nowrap}
tr:last-child td{border-bottom:0}
.scroll{overflow-x:auto}
.chip{display:inline-block;padding:1px 8px;border-radius:999px;font-size:12px;font-weight:500;white-space:nowrap}
.ok{background:var(--ok-bg);color:var(--ok)}.warn{background:var(--warn-bg);color:var(--warn)}.bad{background:var(--error-bg);color:var(--error)}.info{background:#F2F4F7;color:var(--ink-2)}
.calc{font-size:13px;color:var(--ink-2)}
.muted{color:var(--muted)}
.grid2{display:grid;grid-template-columns:1fr 1fr}
.grid2>div{min-width:0}
.grid2>div+div{border-left:1px solid var(--line)}
.bar{height:10px;background:var(--primary-soft);border-radius:3px;position:relative}
.bar i{position:absolute;top:0;bottom:0;background:var(--primary);border-radius:3px}
.note{font-size:13px;color:var(--ink-2);background:var(--canvas);border:1px solid var(--line);border-radius:6px;padding:10px 12px}
footer{margin-top:32px;color:var(--muted);font-size:13px}
@media (max-width:860px){.grid2{grid-template-columns:1fr}.grid2>div+div{border-left:0;border-top:1px solid var(--line)}}
"""


def e(s: object) -> str:
    return html.escape(str(s))


def page(title: str, body: str, description: str, footer: str) -> str:
    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>{e(title)}</title><meta name="description" content="{e(description)}">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Instrument+Sans:wght@400;500;600&display=swap" rel="stylesheet">
<style>{CSS}</style></head>
<body><div class="wrap">{body}<footer>{footer}</footer></div></body></html>
"""


def table(head: list[str], rows: list[list[object]], numeric_from: int = 1) -> str:
    th = "".join(f'<th class="{"n" if i >= numeric_from else ""}">{e(h)}</th>' for i, h in enumerate(head))
    trs = "".join("<tr>" + "".join(f'<td class="{"n" if i >= numeric_from else ""}">{c if str(c).startswith("<") else e(c)}</td>'
                                    for i, c in enumerate(r)) + "</tr>" for r in rows)
    return f'<div class="scroll"><table><thead><tr>{th}</tr></thead><tbody>{trs}</tbody></table></div>'


def chip(text: str, kind: str) -> str:
    return f'<span class="chip {kind}">{e(text)}</span>'
