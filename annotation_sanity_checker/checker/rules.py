"""Load and validate rules.xlsx (Settings, Columns, Conditions sheets)."""
from __future__ import annotations

from dataclasses import dataclass, field

import openpyxl

COLUMN_TYPES = ("List", "URL", "Date", "Text")
MUST_BE = ("one of", "not one of", "filled", "blank")
SEVERITIES = ("Error", "Warning")
FILLED = "(filled)"
BLANK = "(blank)"


class RulesError(Exception):
    """Raised when rules.xlsx is missing something or holds an invalid rule."""


def norm(value) -> str:
    """Normalized comparison key: trim, collapse whitespace, lower-case."""
    if value is None:
        return ""
    return " ".join(str(value).split()).lower()


def is_blank(value) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


@dataclass
class ColumnRule:
    name: str
    type: str
    required: bool
    allowed: list = field(default_factory=list)
    url_severity: str = "Error"  # severity of a failed URL check; set from Settings "URL severity"

    def __post_init__(self):
        self.key = norm(self.name)


@dataclass
class Condition:
    id: str
    if_col: str
    has: list
    then_col: str
    must: str
    values: list
    severity: str
    message: str = ""

    def __post_init__(self):
        self.if_key = norm(self.if_col)
        self.then_key = norm(self.then_col)
        self.has_norm = {norm(v) for v in self.has}
        self.values_norm = {norm(v) for v in self.values}

    def if_text(self) -> str:
        name = self.if_col.strip()
        if self.has == [FILLED]:
            return f"'{name}' is filled"
        if self.has == [BLANK]:
            return f"'{name}' is blank"
        return f"'{name}' is " + " or ".join(f"'{v}'" for v in self.has)

    def describe(self) -> str:
        then = f"'{self.then_col.strip()}' must be {self.must}"
        if self.values:
            then += ": " + " | ".join(self.values)
        return f"IF {self.if_text()} THEN {then}"

    def default_message(self) -> str:
        then = self.then_col.strip()
        if self.must == "filled":
            return f"'{then}' must be filled when {self.if_text()}"
        if self.must == "blank":
            return f"'{then}' must be blank when {self.if_text()}"
        verb = "one of" if self.must == "one of" else "none of"
        return f"'{then}' should be {verb}: " + " | ".join(self.values) + f" (because {self.if_text()})"


@dataclass
class Rules:
    settings: dict
    columns: list
    conditions: list

    @property
    def data_sheet(self) -> str:
        return self.settings["data sheet"]

    @property
    def header_row(self) -> int:
        return int(self.settings["header row"])


def _text(value):
    """Cell text exactly as stored (no trimming). None for empty cells."""
    if value is None:
        return None
    return value if isinstance(value, str) else str(value)


def _yes(value) -> bool:
    return norm(value) in ("yes", "y", "true", "1")


def load_rules(path) -> Rules:
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except FileNotFoundError:
        raise RulesError(f"Rules file not found: {path}")
    for name in ("Settings", "Columns", "Conditions"):
        if name not in wb.sheetnames:
            raise RulesError(f"rules.xlsx is missing the '{name}' sheet")

    settings = {}
    for key, val in wb["Settings"].iter_rows(min_row=2, max_col=2, values_only=True):
        if not is_blank(key):
            settings[norm(key)] = None if val is None else str(val).strip()
    for needed in ("data sheet", "header row", "id column", "annotator column"):
        if not settings.get(needed):
            raise RulesError(f"Settings sheet needs a value for '{needed}'")
    try:
        int(settings["header row"])
    except ValueError:
        raise RulesError("Settings: 'Header row' must be a number")

    columns, seen = [], set()
    for n, row in enumerate(wb["Columns"].iter_rows(min_row=2, values_only=True), start=2):
        if is_blank(row[0]):
            continue
        name, ctype = _text(row[0]), (_text(row[1]) or "").strip()
        if norm(ctype) not in [t.lower() for t in COLUMN_TYPES]:
            raise RulesError(f"Columns row {n}: Type '{ctype}' must be one of {', '.join(COLUMN_TYPES)}")
        ctype = next(t for t in COLUMN_TYPES if t.lower() == norm(ctype))
        allowed = [_text(v) for v in row[3:] if not is_blank(v)]
        if ctype == "List" and not allowed:
            raise RulesError(f"Columns row {n}: '{name.strip()}' is a List but has no allowed values")
        rule = ColumnRule(name, ctype, _yes(row[2]), allowed)
        url_sev = (settings.get("url severity") or "Error").strip().capitalize()
        if url_sev not in SEVERITIES:
            raise RulesError("Settings: 'URL severity' must be Error or Warning")
        rule.url_severity = url_sev
        if rule.key in seen:
            raise RulesError(f"Columns row {n}: '{name.strip()}' is listed twice")
        seen.add(rule.key)
        columns.append(rule)
    if not columns:
        raise RulesError("The Columns sheet has no rules")

    conditions, ids = [], set()
    for n, row in enumerate(wb["Conditions"].iter_rows(min_row=2, max_col=8, values_only=True), start=2):
        if all(is_blank(c) for c in row):
            continue
        cid, if_col, has, then_col, must, vals, sev, msg = (list(row) + [None] * 8)[:8]
        cid = (_text(cid) or "").strip()
        if not cid:
            raise RulesError(f"Conditions row {n}: ID is empty")
        if cid in ids:
            raise RulesError(f"Conditions row {n}: ID '{cid}' is used twice")
        ids.add(cid)
        if is_blank(if_col) or is_blank(then_col):
            raise RulesError(f"Condition {cid}: 'If column' and 'Then column' are required")
        must = norm(must)
        if must not in MUST_BE:
            raise RulesError(f"Condition {cid}: 'Must be' must be one of {', '.join(MUST_BE)}")
        sev = (_text(sev) or "").strip().capitalize()
        if sev not in SEVERITIES:
            raise RulesError(f"Condition {cid}: Severity must be Error or Warning")
        has_list = [v.strip() for v in (_text(has) or "").split("|") if v.strip()]
        if not has_list:
            raise RulesError(f"Condition {cid}: 'Has value' is empty (use {FILLED} or {BLANK} for filled/blank)")
        values = [v.strip() for v in (_text(vals) or "").split("|") if v.strip()]
        if must in ("one of", "not one of") and not values:
            raise RulesError(f"Condition {cid}: 'Values' is required when Must be = '{must}'")
        conditions.append(Condition(cid, _text(if_col), has_list, _text(then_col), must, values, sev,
                                    (_text(msg) or "").strip()))
    return Rules(settings, columns, conditions)
