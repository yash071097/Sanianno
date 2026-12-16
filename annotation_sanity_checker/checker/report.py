"""Write results into the workbook: highlights, notes, QC columns and QC sheets."""
from __future__ import annotations

from collections import Counter, defaultdict

from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .checks import VALUE_RULE_TEXT
from .rules import norm

AUTHOR = "QC Checker"
QC_HEADERS = ("QC_Errors", "QC_Warnings", "QC_Flags")
STATE_SHEET = "_QC_State"
LISTS_SHEET = "_QC_Lists"
LIVE_PRIORITY = 1000  # conditional-format rules at or above this belong to the checker

RED = PatternFill("solid", start_color="FFFF9B9B", end_color="FFFF9B9B")
YELLOW = PatternFill("solid", start_color="FFFFEB84", end_color="FFFFEB84")
HEADER_FILL = PatternFill("solid", start_color="FFD9E1F2", end_color="FFD9E1F2")
BOLD = Font(bold=True)


def _orig_rgb(cell) -> str:
    f = cell.fill
    if f is not None and f.fill_type == "solid" and f.fgColor is not None and f.fgColor.type == "rgb":
        return f.fgColor.rgb or ""
    return ""


def clean_previous(wb, ws, header_row: int):
    """Undo an earlier checker run so a _QC file can be checked again."""
    if STATE_SHEET in wb.sheetnames:
        for coord, rgb in wb[STATE_SHEET].iter_rows(min_row=2, max_col=2, values_only=True):
            if not coord:
                continue
            cell = ws[coord]
            if cell.comment is not None and cell.comment.author == AUTHOR:
                cell.comment = None
            cell.fill = PatternFill("solid", start_color=rgb, end_color=rgb) if rgb else PatternFill()
    for name in list(wb.sheetnames):
        if name.startswith("QC_") or name in (STATE_SHEET, LISTS_SHEET):
            del wb[name]
    qc_cols = [c.column for c in ws[header_row] if c.value in QC_HEADERS]
    for col in sorted(qc_cols, reverse=True):
        ws.delete_cols(col)
    # live checks added by an earlier --live run
    ws.data_validations.dataValidation = [
        dv for dv in ws.data_validations.dataValidation if LISTS_SHEET not in (dv.formula1 or "")
    ]
    cf = ws.conditional_formatting
    keep = []
    for rng in cf:
        rules = [r for r in rng.rules if (r.priority or 0) < LIVE_PRIORITY]
        if rules:
            keep.append((rng.sqref, rules))
    cf._cf_rules.clear()
    for sqref, rules in keep:
        for r in rules:
            cf.add(str(sqref), r)


def _last_header_col(ws, header_row: int) -> int:
    last = 0
    for c in ws[header_row]:
        if c.value is not None and str(c.value).strip():
            last = c.column
    return last


def _header(cell, text):
    cell.value = text
    cell.font = BOLD
    cell.fill = HEADER_FILL


def apply_report(wb, ws, scan, colmap, header_row, rules_text: dict, all_rule_ids: list):
    """Highlight cells, add QC columns and the QC_Issues / QC_Summary sheets."""
    by_cell = defaultdict(list)
    for iss in scan.issues:
        by_cell[(iss.row, colmap[iss.col_key])].append(iss)

    state = wb.create_sheet(STATE_SHEET)
    state.sheet_state = "hidden"
    state.append(["cell", "original_fill_rgb"])
    for (row, col), items in by_cell.items():
        cell = ws.cell(row, col)
        state.append([cell.coordinate, _orig_rgb(cell)])
        has_error = any(i.severity == "Error" for i in items)
        cell.fill = RED if has_error else YELLOW
        if cell.comment is None:
            text = "\n".join(f"[{i.severity}] {i.rule_id}: {i.message}" for i in items)
            note = Comment(text, AUTHOR)
            note.width, note.height = 380, 40 + 32 * len(items)
            cell.comment = note

    last = _last_header_col(ws, header_row)
    c_err, c_warn, c_flag = last + 1, last + 2, last + 3
    for col, title in zip((c_err, c_warn, c_flag), QC_HEADERS):
        _header(ws.cell(header_row, col), title)
    flags = defaultdict(list)
    for iss in scan.issues:
        flags[iss.row].append(f"{iss.col_name.strip()}: {iss.message}")
    for row, info in scan.row_info.items():
        ws.cell(row, c_err, info["errors"])
        ws.cell(row, c_warn, info["warnings"])
        ws.cell(row, c_flag, " ; ".join(flags[row]) if flags[row] else "OK")
    for row in scan.blank_rows:
        ws.cell(row, c_flag, "BLANK")

    _issues_sheet(wb, ws, scan, colmap)
    _summary_sheet(wb, ws, scan, rules_text, all_rule_ids)


def _issues_sheet(wb, ws, scan, colmap):
    sh = wb.create_sheet("QC_Issues")
    heads = ["Row", "Cell", "ID", "Annotator", "Column", "Value", "Severity", "Rule", "Problem"]
    for i, h in enumerate(heads, start=1):
        _header(sh.cell(1, i), h)
    link_font = Font(color="FF0563C1", underline="single")
    for n, iss in enumerate(scan.issues, start=2):
        coord = f"{get_column_letter(colmap[iss.col_key])}{iss.row}"
        sh.cell(n, 1, iss.row)
        link = sh.cell(n, 2, coord)
        link.hyperlink = f"#'{ws.title}'!{coord}"
        link.font = link_font
        sh.cell(n, 3, iss.place_id)
        sh.cell(n, 4, iss.annotator)
        sh.cell(n, 5, iss.col_name.strip())
        sh.cell(n, 6, None if iss.value is None else str(iss.value))
        sh.cell(n, 7, iss.severity)
        sh.cell(n, 8, iss.rule_id)
        sh.cell(n, 9, iss.message)
    sh.freeze_panes = "A2"
    sh.auto_filter.ref = f"A1:I{max(len(scan.issues) + 1, 2)}"
    for col, width in zip("ABCDEFGHI", (7, 9, 14, 16, 28, 40, 10, 9, 90)):
        sh.column_dimensions[col].width = width




def compute_summary(scan, rules_text, all_rule_ids):
    """Numbers shared by the QC_Summary sheet and the HTML report."""
    errors = [i for i in scan.issues if i.severity == "Error"]
    warns = [i for i in scan.issues if i.severity == "Warning"]
    err_rows = {r for r, info in scan.row_info.items() if info["errors"]}
    warn_rows = {r for r, info in scan.row_info.items() if info["warnings"]}
    checked = scan.rows_checked

    names = {}
    for i in scan.issues:
        names.setdefault(i.col_key, i.col_name.strip())
    e_by, w_by = Counter(i.col_key for i in errors), Counter(i.col_key for i in warns)
    by_column = [(names[k], e_by[k], w_by[k]) for k in sorted(names, key=lambda k: -(e_by[k] + w_by[k]))]

    sev = {i.rule_id: i.severity for i in scan.issues}
    cnt = Counter(i.rule_id for i in scan.issues)
    by_rule = [(rid, rules_text.get(rid, VALUE_RULE_TEXT.get(rid, "")),
                sev.get(rid, rules_text.get(f"sev:{rid}", "Error")), cnt[rid]) for rid in all_rule_ids]

    ann = defaultdict(lambda: {"rows": 0, "err_rows": 0, "e": 0, "w": 0})
    for info in scan.row_info.values():
        a = ann[str(info["annotator"]).strip() if info["annotator"] not in (None, "") else "(blank)"]
        a["rows"] += 1
        a["err_rows"] += 1 if info["errors"] else 0
        a["e"] += info["errors"]
        a["w"] += info["warnings"]
    by_annotator = [(k, v["rows"], v["err_rows"], v["e"], v["w"], (v["rows"] - v["err_rows"]) / v["rows"])
                    for k, v in sorted(ann.items())]
    return {
        "checked": checked,
        "err_rows": len(err_rows),
        "warn_only_rows": len(warn_rows - err_rows),
        "blank_rows": list(scan.blank_rows),
        "clean": (checked - len(err_rows)) / checked if checked else 1.0,
        "errors": len(errors),
        "warnings": len(warns),
        "by_column": by_column,
        "by_rule": by_rule,
        "by_annotator": by_annotator,
    }


def _summary_sheet(wb, ws, scan, rules_text, all_rule_ids):
    sh = wb.create_sheet("QC_Summary", 0)
    s = compute_summary(scan, rules_text, all_rule_ids)
    r = 1
    sh.cell(r, 1, f"QC Summary - sheet '{ws.title}'").font = Font(bold=True, size=14)
    r += 2
    for label, val in (
        ("Rows checked", s["checked"]),
        ("Rows with errors", s["err_rows"]),
        ("Rows with warnings only", s["warn_only_rows"]),
        ("Clean rows % (no errors)", f"{s['clean']:.1%}"),
        ("Total errors", s["errors"]),
        ("Total warnings", s["warnings"]),
        ("Blank rows (nothing in any checked column)", len(s["blank_rows"])),
        ("Blank row numbers", ", ".join(map(str, s["blank_rows"][:200])) + (" ..." if len(s["blank_rows"]) > 200 else "")),
    ):
        sh.cell(r, 1, label).font = BOLD
        sh.cell(r, 2, val)
        r += 1

    def table(title, heads, rows):
        nonlocal r
        r += 1
        sh.cell(r, 1, title).font = Font(bold=True, size=12)
        r += 1
        for i, h in enumerate(heads, start=1):
            _header(sh.cell(r, i), h)
        r += 1
        for row in rows:
            for i, v in enumerate(row, start=1):
                sh.cell(r, i, v)
            r += 1

    table("Problems by column", ["Column", "Errors", "Warnings"], s["by_column"])
    table("Problems by rule", ["Rule", "Description", "Severity", "Count"], s["by_rule"])
    table("Problems by annotator",
          ["Annotator", "Rows", "Rows with errors", "Errors", "Warnings", "Clean rows %"],
          [(a, n, er, e, w, f"{c:.1%}") for a, n, er, e, w, c in s["by_annotator"]])

    for col, width in zip("ABCDEF", (46, 80, 18, 12, 12, 14)):
        sh.column_dimensions[col].width = width
    wb.active = 0
    for sheet in wb.worksheets:
        sheet.sheet_view.tabSelected = sheet is sh
