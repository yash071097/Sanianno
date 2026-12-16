"""Stand-alone HTML report written to the report folder."""
from __future__ import annotations

from datetime import datetime
from html import escape

from openpyxl.utils import get_column_letter

from .report import compute_summary

MAX_ISSUE_ROWS = 2000

CSS = """
body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#222}
h1{margin-bottom:4px} h2{margin-top:32px;border-bottom:1px solid #ccc;padding-bottom:4px}
.meta{color:#555;font-size:13px}
.cards{display:flex;gap:12px;flex-wrap:wrap;margin:16px 0}
.card{border:1px solid #ddd;border-radius:6px;padding:10px 16px;min-width:130px}
.card b{display:block;font-size:24px}
table{border-collapse:collapse;font-size:13px;margin-top:8px}
th,td{border:1px solid #ddd;padding:4px 8px;text-align:left;vertical-align:top}
th{background:#eef2f9} td.n{text-align:right}
.Error{background:#ffd6d6} .Warning{background:#fff3b0}
"""


def _table(heads, rows, numeric=(), row_class=None):
    out = ["<table><tr>" + "".join(f"<th>{escape(h)}</th>" for h in heads) + "</tr>"]
    for row in rows:
        cls = f' class="{row_class(row)}"' if row_class and row_class(row) else ""
        cells = "".join(
            f'<td class="n">{escape(str(v))}</td>' if i in numeric else f"<td>{escape('' if v is None else str(v))}</td>"
            for i, v in enumerate(row))
        out.append(f"<tr{cls}>{cells}</tr>")
    out.append("</table>")
    return "\n".join(out)


def write_html_report(path, src, out_xlsx, sheet, scan, colmap, rules_text, all_rule_ids, rules_path):
    s = compute_summary(scan, rules_text, all_rule_ids)
    cards = [("Rows checked", s["checked"]), ("Rows with errors", s["err_rows"]),
             ("Clean rows", f"{s['clean']:.1%}"), ("Errors", s["errors"]), ("Warnings", s["warnings"]),
             ("Blank rows", len(s["blank_rows"]))]
    parts = [
        "<!DOCTYPE html><html><head><meta charset='utf-8'><title>QC report</title>"
        f"<style>{CSS}</style></head><body>",
        f"<h1>Annotation QC report</h1>",
        f"<div class='meta'>File: {escape(str(src))}<br>Sheet: {escape(sheet)}<br>"
        f"Rules: {escape(str(rules_path))}<br>Checked workbook: {escape(str(out_xlsx))}<br>"
        f"Generated: {datetime.now():%Y-%m-%d %H:%M:%S}</div>",
        "<div class='cards'>" + "".join(f"<div class='card'><b>{escape(str(v))}</b>{escape(k)}</div>"
                                         for k, v in cards) + "</div>",
        (f"<p>Blank rows (marked BLANK, not counted as checked): {escape(", ".join(map(str, s['blank_rows'][:200])))}</p>"
         if s["blank_rows"] else ""),
        "<h2>Problems by column</h2>",
        _table(["Column", "Errors", "Warnings"], s["by_column"], numeric=(1, 2)),
        "<h2>Problems by rule</h2>",
        _table(["Rule", "Description", "Severity", "Count"], s["by_rule"], numeric=(3,)),
        "<h2>Problems by annotator</h2>",
        _table(["Annotator", "Rows", "Rows with errors", "Errors", "Warnings", "Clean rows"],
               [(a, n, er, e, w, f"{c:.1%}") for a, n, er, e, w, c in s["by_annotator"]], numeric=(1, 2, 3, 4, 5)),
        "<h2>All problems</h2>",
    ]
    shown = scan.issues[:MAX_ISSUE_ROWS]
    rows = [(i.row, f"{get_column_letter(colmap[i.col_key])}{i.row}", i.place_id, i.annotator, i.col_name.strip(),
             i.value, i.severity, i.rule_id, i.message) for i in shown]
    parts.append(_table(["Row", "Cell", "ID", "Annotator", "Column", "Value", "Severity", "Rule", "Problem"],
                        rows, numeric=(0,), row_class=lambda r: r[6]))
    if len(scan.issues) > len(shown):
        parts.append(f"<p>Showing the first {len(shown)} of {len(scan.issues)} problems. "
                     "The checked workbook has the full list in QC_Issues.</p>")
    parts.append("</body></html>")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(parts), encoding="utf-8")
