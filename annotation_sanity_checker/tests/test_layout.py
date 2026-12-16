"""The tool must find columns by header, so the layout in front of them may change."""
import sys
import tempfile
import unittest
import warnings
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import sanity_checker  # noqa: E402
from build_rules import G_ACTIVE_SV, OW_ACTIVE_CY  # noqa: E402

HEADERS = ["Existence - OW/TP Status", "Sources", "Official/Third party - Link", "Standard Comment",
           "Existence - Google status", "Sources2", "Google - Link", "Standard Comment3", "Annotator", "Date"]

GOOD = ["Active", "Official website", "https://a.com", OW_ACTIVE_CY, "Active", "Google", "https://b.com", G_ACTIVE_SV, "asha", None]
BAD = ["Does Not Exist", None, None, OW_ACTIVE_CY, "Active", "Google", "https://b.com", G_ACTIVE_SV, "ravi", None]  # C04


def make_book(path, filler, sheet="Annotation", header_row=1):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for r in range(1, header_row):
        ws.cell(r, 1, "title line")
    pad = ["x%d" % i for i in range(filler)]
    ws.cell(header_row, 1, "place_id")
    for i, name in enumerate(pad, start=2):
        ws.cell(header_row, i, name)
    for i, name in enumerate(HEADERS, start=2 + filler):
        ws.cell(header_row, i, name)
    rows = [GOOD, BAD, [None] * len(HEADERS), GOOD, [None] * len(HEADERS), BAD]
    for n, values in enumerate(rows, start=header_row + 1):
        ws.cell(n, 1, f"p{n}")  # an ID, so a blank annotation row is still a real row
        for i, v in enumerate(values, start=2 + filler):
            ws.cell(n, i, v)
    ws.cell(header_row + len(rows) + 5, 1, None)  # unused trailing area stays unmarked
    wb.save(path)


def run(path, *extra):
    msgs = []
    out = Path(path).with_name(Path(path).stem + "_QC.xlsx")
    code = sanity_checker.run([str(path), "--out", str(out), "--no-report", *extra], log=msgs.append)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(out)
    return code, msgs, wb


class Layout(unittest.TestCase):
    def check_book(self, **kw):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "in.xlsx"
            make_book(path, **kw)
            return run(path)

    def issues(self, wb):
        return [(r[7], r[8]) for r in wb["QC_Issues"].iter_rows(min_row=2, values_only=True)]

    def test_same_results_whatever_comes_before_the_columns(self):
        results = []
        for filler in (0, 7, 40):
            code, msgs, wb = self.check_book(filler=filler)
            self.assertEqual(code, 1)
            results.append([rule for rule, _ in self.issues(wb)])
        self.assertEqual(results[0], ["C04", "C04"])
        self.assertEqual(results[0], results[1])
        self.assertEqual(results[1], results[2])

    def test_blank_rows_marked_and_run_continues(self):
        code, msgs, wb = self.check_book(filler=5)
        ws = wb["Annotation"]
        flag_col = [c.value for c in ws[1]].index("QC_Flags") + 1
        flags = [ws.cell(r, flag_col).value for r in range(2, 9)]
        self.assertEqual(flags[:6], ["OK", flags[1], "BLANK", "OK", "BLANK", flags[5]])
        self.assertIn("should be one of", flags[1])
        self.assertTrue(any("2 blank rows marked BLANK" in m for m in msgs))
        self.assertIsNone(ws.cell(8, flag_col).value)  # rows after the data are not marked
        summary = wb["QC_Summary"]
        labels = {summary.cell(r, 1).value: summary.cell(r, 2).value for r in range(1, 14)}
        self.assertEqual(labels["Rows checked"], 4)
        self.assertEqual(labels["Blank rows (nothing in any checked column)"], 2)

    def test_header_row_and_sheet_name_may_move(self):
        code, msgs, wb = self.check_book(filler=3, sheet="Data 2024", header_row=4)
        self.assertEqual([rule for rule, _ in self.issues(wb)], ["C04", "C04"])
        self.assertTrue(any("sheet 'Data 2024' used" in m for m in msgs), msgs)

    def test_explicit_wrong_sheet_still_errors(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "in.xlsx"
            make_book(path, filler=2)
            msgs = []
            code = sanity_checker.run([str(path), "--sheet", "Nope", "--no-report"], log=msgs.append)
            self.assertEqual(code, 2)


if __name__ == "__main__":
    unittest.main()
