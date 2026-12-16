"""Value checks and combination checks. Pure functions plus a sheet scanner."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime

from .rules import BLANK, FILLED, ColumnRule, Condition, Rules, is_blank, norm

V_REQ, V_LIST, V_URL, V_DATE = "V-REQ", "V-LIST", "V-URL", "V-DATE"
VALUE_RULE_TEXT = {
    V_REQ: "Required column is blank",
    V_LIST: "Value is not in the allowed list (exact spelling, spacing and case)",
    V_URL: "Link must start with http:// or https://",
    V_DATE: "Date must be YYYY-MM-DD or an Excel date",
}
_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


@dataclass
class Issue:
    row: int
    col_key: str
    col_name: str
    value: object
    severity: str
    rule_id: str
    message: str
    place_id: object = None
    annotator: object = None


@dataclass
class ScanResult:
    rows_checked: int = 0
    issues: list = field(default_factory=list)
    row_info: dict = field(default_factory=dict)  # row -> dict(id, annotator, errors, warnings)
    blank_rows: list = field(default_factory=list)  # rows inside the data with every checked column empty


def check_value(rule: ColumnRule, value):
    """Return a list of (rule_id, message) for one cell against its column rule."""
    if is_blank(value):
        return [(V_REQ, "Required value is missing")] if rule.required else []
    if rule.type == "List":
        text = value if isinstance(value, str) else str(value)
        if text in rule.allowed:
            return []
        for allowed in rule.allowed:
            if norm(allowed) == norm(text):
                return [(V_LIST, f"Spelling/spacing/case differs from the list \u2013 use '{allowed}'")]
        return [(V_LIST, f"'{text.strip()}' is not an allowed value")]
    if rule.type == "URL":
        text = str(value).strip().lower()
        if text.startswith("http://") or text.startswith("https://"):
            return []
        return [(V_URL, f"'{str(value).strip()}' is not a link (must start with http:// or https://)")]
    if rule.type == "Date":
        if isinstance(value, (datetime, date)):
            return []
        text = str(value).strip()
        if _DATE_RE.match(text):
            try:
                datetime.strptime(text, "%Y-%m-%d")
                return []
            except ValueError:
                pass
        return [(V_DATE, f"'{text}' is not a valid date (use YYYY-MM-DD)")]
    return []


def condition_applies(cond: Condition, if_value) -> bool:
    if cond.has == [FILLED]:
        return not is_blank(if_value)
    if cond.has == [BLANK]:
        return is_blank(if_value)
    return norm(if_value) in cond.has_norm


def check_condition(cond: Condition, if_value, then_value):
    """Return a message when the combination is wrong, else None.

    'one of' / 'not one of' ignore an empty THEN cell; the required-column
    check reports that instead, so the same gap is not flagged twice.
    """
    if not condition_applies(cond, if_value):
        return None
    blank = is_blank(then_value)
    if cond.must == "filled":
        bad = blank
    elif cond.must == "blank":
        bad = not blank
    elif blank:
        bad = False
    elif cond.must == "one of":
        bad = norm(then_value) not in cond.values_norm
    else:
        bad = norm(then_value) in cond.values_norm
    return (cond.message or cond.default_message()) if bad else None


def find_columns(ws, header_row: int, keys):
    """Map normalized header key -> 1-based column index. Returns (map, duplicates)."""
    found, dupes = {}, set()
    for idx, cell in enumerate(ws[header_row], start=1):
        key = norm(cell.value)
        if not key:
            continue
        if key in found:
            dupes.add(key)
        else:
            found[key] = idx
    return {k: v for k, v in found.items() if k in keys}, {d for d in dupes if d in keys}


def usable_rules(rules: Rules, colmap: dict, log=print):
    """Drop rules whose columns are missing from the sheet, with a warning each."""
    columns = []
    for col in rules.columns:
        if col.key in colmap:
            columns.append(col)
        else:
            log(f"WARNING: column '{col.name.strip()}' not found in the sheet - its rules are skipped")
    conds = []
    for c in rules.conditions:
        missing = [n for n, k in ((c.if_col, c.if_key), (c.then_col, c.then_key)) if k not in colmap]
        if missing:
            log(f"WARNING: condition {c.id} skipped - column not found: " + ", ".join(m.strip() for m in missing))
        else:
            conds.append(c)
    return columns, conds


def _matched_keys(row, keys):
    return {norm(v) for v in row if v is not None and norm(v) in keys}


def best_header_row(ws, keys, max_scan=30):
    """(matched_count, row_number) of the row in the first rows that holds the most rule headers."""
    best = (0, None)
    limit = min(ws.max_row, max_scan)
    for r, row in enumerate(ws.iter_rows(min_row=1, max_row=limit, values_only=True), start=1):
        n = len(_matched_keys(row, keys))
        if n > best[0]:
            best = (n, r)
    return best


def locate_data(wb, keys, sheet, header_row, sheet_is_explicit=False):
    """Find the data sheet and header row even when the layout moved.

    Columns are always found by header text, so extra or fewer columns before the
    annotator columns do not matter. This also copes with a renamed sheet or a header
    row that is not where the rules say. Returns (worksheet, header_row, note) or
    (None, None, error_message).
    """
    keys = set(keys)
    need = max(2, len(keys) // 2)

    def settle(ws):
        configured = len(_matched_keys(next(ws.iter_rows(min_row=header_row, max_row=header_row,
                                                         values_only=True), ()), keys))
        count, row = best_header_row(ws, keys)
        if row is not None and count > configured:
            return ws, row, count, f"header row {row} used on '{ws.title}' (rules say {header_row})"
        return ws, header_row, configured, None

    notes = []
    if sheet in wb.sheetnames:
        ws, row, count, note = settle(wb[sheet])
        if count >= 1 or sheet_is_explicit:
            return ws, row, note
    elif sheet_is_explicit:
        return None, None, f"sheet '{sheet}' not found. Sheets in the file: {', '.join(wb.sheetnames)}"
    best = None
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        cand = settle(ws)
        if best is None or cand[2] > best[2]:
            best = cand
    if best is None or best[2] < need:
        return None, None, (f"no sheet with the annotation headers was found "
                            f"(sheets: {', '.join(wb.sheetnames)}). Use --sheet, or check the Columns in rules.xlsx.")
    ws, row, count, note = best
    return ws, row, f"sheet '{ws.title}' used (rules say '{sheet}')" + (f"; {note}" if note else "")


def scan_sheet(ws, header_row, colmap, columns, conds, id_key, ann_key) -> ScanResult:
    result = ScanResult()
    col_keys = [c.key for c in columns]
    id_idx, ann_idx = colmap.get(id_key), colmap.get(ann_key)
    rows = list(ws.iter_rows(min_row=header_row + 1, values_only=True))
    last_data = 0  # last row holding anything at all; blanks after it are just unused sheet area
    for n, row in enumerate(rows, start=header_row + 1):
        if any(not is_blank(v) for v in row):
            last_data = n
    for row_no, row in enumerate(rows, start=header_row + 1):
        row = tuple(row) + (None,) * (max(colmap.values()) - len(row))

        def get(key, row=row):
            return row[colmap[key] - 1]

        if all(is_blank(get(k)) for k in col_keys):
            if row_no <= last_data:
                result.blank_rows.append(row_no)
            continue
        result.rows_checked += 1
        pid = row[id_idx - 1] if id_idx else None
        ann = row[ann_idx - 1] if ann_idx else None
        found = []
        for col in columns:
            for rule_id, msg in check_value(col, get(col.key)):
                sev = col.url_severity if rule_id == V_URL else "Error"
                found.append((col.key, col.name, sev, rule_id, msg))
        for cond in conds:
            msg = check_condition(cond, get(cond.if_key), get(cond.then_key))
            if msg:
                found.append((cond.then_key, cond.then_col, cond.severity, cond.id, msg))
        info = {"id": pid, "annotator": ann, "errors": 0, "warnings": 0}
        for key, name, sev, rule_id, msg in found:
            result.issues.append(Issue(row_no, key, name, get(key), sev, rule_id, msg, pid, ann))
            info["errors" if sev == "Error" else "warnings"] += 1
        result.row_info[row_no] = info
    return result