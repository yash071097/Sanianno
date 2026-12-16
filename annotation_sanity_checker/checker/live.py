"""Live checks inside Excel: dropdowns and conditional formatting."""
from __future__ import annotations

from openpyxl.formatting.rule import Rule
from openpyxl.styles import PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.datavalidation import DataValidation

from .report import LISTS_SHEET, LIVE_PRIORITY
from .rules import BLANK, FILLED, norm

DXF_RED = DifferentialStyle(fill=PatternFill(start_color="FFFF9B9B", end_color="FFFF9B9B", fill_type="solid"))
DXF_YELLOW = DifferentialStyle(fill=PatternFill(start_color="FFFFEB84", end_color="FFFFEB84", fill_type="solid"))


class _ListStore:
    """Writes value lists into the hidden _QC_Lists sheet and returns range references."""

    def __init__(self, sheet):
        self.sheet = sheet
        self.next_col = 1
        self.cache = {}

    def add(self, title, values):
        key = tuple(values)
        if key not in self.cache:
            col = self.next_col
            self.next_col += 1
            self.sheet.cell(1, col, title)
            for i, v in enumerate(values, start=2):
                self.sheet.cell(i, col, v)
            letter = get_column_letter(col)
            self.cache[key] = f"{LISTS_SHEET}!${letter}$2:${letter}${len(values) + 1}"
        return self.cache[key]


def _norm_unique(values):
    seen, out = set(), []
    for v in values:
        n = norm(v)
        if n and n not in seen:
            seen.add(n)
            out.append(n)
    return out


def _remove_columns_from_validations(ws, target_cols):
    kept = []
    for dv in ws.data_validations.dataValidation:
        pieces = []
        for cr in dv.sqref.ranges:
            segs = [(cr.min_col, cr.max_col)]
            for t in target_cols:
                nxt = []
                for a, b in segs:
                    if t < a or t > b:
                        nxt.append((a, b))
                        continue
                    if a <= t - 1:
                        nxt.append((a, t - 1))
                    if t + 1 <= b:
                        nxt.append((t + 1, b))
                segs = nxt
            for a, b in segs:
                pieces.append(CellRange(min_col=a, max_col=b, min_row=cr.min_row, max_row=cr.max_row).coord)
        if pieces:
            dv.sqref = MultiCellRange(" ".join(pieces))
            kept.append(dv)
    ws.data_validations.dataValidation = kept


def _runs(indexes):
    runs, indexes = [], sorted(indexes)
    for i in indexes:
        if runs and i == runs[-1][1] + 1:
            runs[-1][1] = i
        else:
            runs.append([i, i])
    return runs


def apply_live(wb, ws, header_row, last_row, colmap, columns, conds):
    r0 = header_row + 1
    last_row = max(last_row, r0)
    lists_ws = wb.create_sheet(LISTS_SHEET)
    lists_ws.sheet_state = "hidden"
    store = _ListStore(lists_ws)

    def col(key):
        return f"${get_column_letter(colmap[key])}{r0}"

    # 1. dropdowns (replace whatever dropdowns existed on these columns)
    list_cols = [c for c in columns if c.type == "List"]
    _remove_columns_from_validations(ws, [colmap[c.key] for c in list_cols])
    exact_ref = {}
    for c in list_cols:
        ref = store.add(c.name.strip(), c.allowed)
        exact_ref[c.key] = ref
        letter = get_column_letter(colmap[c.key])
        dv = DataValidation(type="list", formula1=f"={ref}", allow_blank=True, errorStyle="stop",
                            showErrorMessage=True, errorTitle="Not allowed",
                            error="Pick a value from the dropdown list.")
        dv.add(f"{letter}{r0}:{letter}{last_row}")
        ws.add_data_validation(dv)

    # 2. conditional formatting. Errors are added first so red wins over yellow.
    prio = [LIVE_PRIORITY]

    def add_cf(key, formula, warning=False):
        letter = get_column_letter(colmap[key])
        rule = Rule(type="expression", formula=[formula], dxf=DXF_YELLOW if warning else DXF_RED,
                    priority=prio[0])
        prio[0] += 1
        ws.conditional_formatting.add(f"{letter}{r0}:{letter}{last_row}", rule)

    active_runs = _runs([colmap[c.key] for c in columns])
    active = "(" + "+".join(
        f"COUNTA(${get_column_letter(a)}{r0}:${get_column_letter(b)}{r0})" for a, b in active_runs) + ")>0"

    for c in columns:
        x = col(c.key)
        if c.required:
            add_cf(c.key, f"AND(LEN(TRIM({x}))=0,{active})")
        if c.type == "List":
            add_cf(c.key, f"AND(LEN(TRIM({x}))>0,SUMPRODUCT(--EXACT({x},{exact_ref[c.key]}))=0)")
        elif c.type == "URL":
            add_cf(c.key, f'AND(LEN(TRIM({x}))>0,LEFT(TRIM({x}),7)<>"http://",LEFT(TRIM({x}),8)<>"https://")',
                   warning=c.url_severity == "Warning")
        elif c.type == "Date":
            add_cf(c.key, f"AND(LEN(TRIM({x}))>0,NOT(ISNUMBER({x})),"
                          f"NOT(AND(LEN(TRIM({x}))=10,ISNUMBER(DATEVALUE(TRIM({x}))))))")

    # Condition lists are compared in normalized form (trim, collapse spaces, lower-case),
    # matching the Python checker. COUNTIF/TRIM on raw lists would reject values with double spaces.
    def cond_formula(cond):
        i, t = col(cond.if_key), col(cond.then_key)
        if cond.has == [FILLED]:
            if_part = f"LEN(TRIM({i}))>0"
        elif cond.has == [BLANK]:
            if_part = f"AND({active},LEN(TRIM({i}))=0)"
        else:
            ref = store.add(f"{cond.id} IF", _norm_unique(cond.has))
            if_part = f"SUMPRODUCT(--({ref}=LOWER(TRIM({i}))))>0"
        if cond.must == "filled":
            then_part = f"LEN(TRIM({t}))=0"
        elif cond.must == "blank":
            then_part = f"LEN(TRIM({t}))>0"
        else:
            ref = store.add(f"{cond.id} THEN", _norm_unique(cond.values))
            test = "=0" if cond.must == "one of" else ">0"
            then_part = f"AND(LEN(TRIM({t}))>0,SUMPRODUCT(--({ref}=LOWER(TRIM({t}))))" + test + ")"
        return f"AND({if_part},{then_part})"

    for warning in (False, True):
        for cond in conds:
            if (cond.severity == "Warning") == warning:
                add_cf(cond.then_key, cond_formula(cond), warning)
