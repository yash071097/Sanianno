"""Annotation Sanity Checker - command line entry point.

    python sanity_checker.py [INPUT.xlsx] [--rules rules.xlsx] [--sheet Annotation]
                             [--out OUT.xlsx] [--live] [--id-col place_id] [--annotator-col Annotator]
                             [--input-dir DIR] [--output-dir DIR] [--report-dir DIR] [--no-report]

With no INPUT, every .xlsx in the input folder that has no up-to-date output is checked. Checked workbooks go to the
output folder and an HTML report per workbook goes to the report folder.

Exit code 0 = no errors, 1 = errors found, 2 = could not run.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import openpyxl

from checker import checks, live, report
from checker.fastload import load_workbook_fast
from checker.htmlreport import write_html_report
from checker.rules import RulesError, load_rules, norm

HERE = Path(__file__).resolve().parent


def default_output(src: Path, out_dir: Path) -> Path:
    out = out_dir / f"{src.stem}_QC.xlsx"
    if out.resolve() == src.resolve():  # input is already <out_dir>/<name>_QC.xlsx
        out = out_dir / f"{src.stem}_rerun.xlsx"
    return out


def check_file(src: Path, out: Path, report_path, rules, rules_path, args, log) -> int:
    sheet = args.sheet or rules.data_sheet
    id_names = [norm(n) for n in (args.id_col or rules.settings["id column"]).split("|") if norm(n)]
    ann_key = norm(args.annotator_col or rules.settings["annotator column"])
    header_row = rules.header_row

    wb, notes = load_workbook_fast(src)
    for note in notes:
        log("Note: " + note)
    ws, header_row, found = checks.locate_data(wb, [c.key for c in rules.columns], sheet, header_row,
                                                sheet_is_explicit=bool(args.sheet))
    if ws is None:
        log(f"ERROR in {src.name}: {found}")
        return 2
    if found:
        log(f"Note: {found}")
    sheet = ws.title

    report.clean_previous(wb, ws, header_row)

    wanted = {c.key for c in rules.columns}
    for cond in rules.conditions:
        wanted.update((cond.if_key, cond.then_key))
    wanted.update(id_names)
    wanted.add(ann_key)
    colmap, dupes = checks.find_columns(ws, header_row, wanted)
    for key in sorted(dupes):
        log(f"WARNING: header '{key}' appears more than once; using the first one (column "
            f"{openpyxl.utils.get_column_letter(colmap[key])})")
    id_key = next((n for n in id_names if n in colmap), id_names[0] if id_names else "")
    columns, conds = checks.usable_rules(rules, colmap, log)
    if not columns:
        log("ERROR: none of the rule columns were found in the sheet. Check the header row and rules.xlsx.")
        return 2
    if id_key not in colmap:
        log(f"WARNING: none of the ID columns ({' | '.join(id_names)}) found; IDs will be blank in the reports")
    if ann_key not in colmap:
        log(f"WARNING: annotator column '{ann_key}' not found; annotators will be blank in the reports")

    scan = checks.scan_sheet(ws, header_row, colmap, columns, conds, id_key, ann_key)

    descriptions = dict(checks.VALUE_RULE_TEXT)
    all_ids = list(checks.VALUE_RULE_TEXT)
    descriptions["sev:V-URL"] = next((c.url_severity for c in columns if c.type == "URL"), "Error")
    for cond in conds:
        descriptions[cond.id] = cond.describe()
        descriptions[f"sev:{cond.id}"] = cond.severity
        all_ids.append(cond.id)
    report.apply_report(wb, ws, scan, colmap, header_row, descriptions, all_ids)
    if args.live:
        live.apply_live(wb, ws, header_row, ws.max_row, colmap, columns, conds)

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    if report_path is not None:
        write_html_report(report_path, src, out, sheet, scan, colmap, descriptions, all_ids, rules_path)

    errors = sum(1 for i in scan.issues if i.severity == "Error")
    warns = len(scan.issues) - errors
    bad_rows = sum(1 for r in scan.row_info.values() if r["errors"] or r["warnings"])
    blanks = f" {len(scan.blank_rows)} blank rows marked BLANK." if scan.blank_rows else ""
    log(f"Checked {scan.rows_checked} rows: {errors} errors, {warns} warnings in {bad_rows} rows.{blanks} Saved: {out}")
    if report_path is not None:
        log(f"Report: {report_path}")
    return 1 if errors else 0


def run(argv=None, log=print) -> int:
    ap = argparse.ArgumentParser(description="Check annotation workbooks against rules.xlsx")
    ap.add_argument("input", nargs="?", help="workbook to check (default: every .xlsx in the input folder)")
    ap.add_argument("--rules", default=str(HERE / "rules.xlsx"), help="rules workbook")
    ap.add_argument("--sheet", help="data sheet (default: from rules Settings)")
    ap.add_argument("--out", help="output path for a single input file (default: <output-dir>/<name>_QC.xlsx)")
    ap.add_argument("--live", action="store_true", help="add dropdowns and red highlighting inside Excel")
    ap.add_argument("--id-col", help="row ID column (default: from rules Settings)")
    ap.add_argument("--annotator-col", help="annotator column (default: from rules Settings)")
    ap.add_argument("--input-dir", default=str(HERE / "input"), help="folder scanned when no INPUT is given")
    ap.add_argument("--output-dir", default=str(HERE / "output"), help="folder for checked workbooks")
    ap.add_argument("--report-dir", default=str(HERE / "report"), help="folder for HTML reports")
    ap.add_argument("--no-report", action="store_true", help="do not write the HTML report")
    ap.add_argument("--force", action="store_true", help="in folder mode, re-check files that already have an output")
    args = ap.parse_args(argv)

    if args.input:
        sources = [Path(args.input)]
        if not sources[0].is_file():
            log(f"ERROR: input file not found: {sources[0]}")
            return 2
    else:
        in_dir = Path(args.input_dir)
        sources = sorted(p for p in in_dir.glob("*.xlsx") if not p.name.startswith("~$")) if in_dir.is_dir() else []
        if not sources:
            log(f"ERROR: no .xlsx files in the input folder: {in_dir}\nCopy the workbooks to check into it.")
            return 2
        if args.out:
            log("ERROR: --out works with a single input file only; use --output-dir for several")
            return 2
        if not args.force:
            todo = []
            for src in sources:
                done = default_output(src, Path(args.output_dir))
                if done.is_file() and done.stat().st_mtime >= src.stat().st_mtime:
                    log(f"Skipped (already processed): {src.name}")
                else:
                    todo.append(src)
            sources = todo
            if not sources:
                log("Nothing new to process. Use --force to check every file again.")
                return 0

    try:
        rules = load_rules(args.rules)
    except RulesError as exc:
        log(f"ERROR in rules: {exc}")
        return 2

    out_dir, report_dir = Path(args.output_dir), Path(args.report_dir)
    worst = 0
    for n, src in enumerate(sources, start=1):
        if len(sources) > 1:
            log(f"[{n}/{len(sources)}] {src.name}")
        out = Path(args.out) if args.out else default_output(src, out_dir)
        if out.resolve() == src.resolve():
            log("ERROR: the output file must differ from the input file (the input is never modified)")
            worst = 2
            continue
        report_path = None if args.no_report else report_dir / f"{out.stem}_report.html"
        try:
            code = check_file(src, out, report_path, rules, args.rules, args, log)
        except Exception as exc:  # keep a batch going when one file is unreadable
            log(f"ERROR: could not check {src.name}: {exc}")
            code = 2
        worst = 2 if (worst == 2 or code == 2) else max(worst, code)
    return worst


def main():
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except Exception:
            pass
    sys.exit(run())


if __name__ == "__main__":
    main()
