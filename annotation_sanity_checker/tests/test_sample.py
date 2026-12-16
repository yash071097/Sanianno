"""Acceptance tests on the sample workbook (spec sections 7.1 and 9)."""
import hashlib
import sys
import tempfile
import unittest
import warnings
from collections import Counter
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import sanity_checker  # noqa: E402

SAMPLE = ROOT / "samples" / "Spectre_Matched_Sensitive (QA).xlsx"


def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def load(path):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return openpyxl.load_workbook(path)


@unittest.skipUnless(SAMPLE.exists(), "sample workbook not present")
class SampleRun(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.out = Path(cls.tmp.name) / "sample_QC.xlsx"
        cls.hash_before = sha(SAMPLE)
        cls.messages = []
        cls.code = sanity_checker.run([str(SAMPLE), "--out", str(cls.out), "--live", "--report-dir", str(Path(cls.tmp.name) / "rep")], log=cls.messages.append)
        cls.wb = load(cls.out)
        rows = list(cls.wb["QC_Issues"].iter_rows(min_row=2, values_only=True))
        cls.issues = rows
        cls.by_rule = Counter(r[7] for r in rows)

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_exit_code_and_console(self):
        self.assertEqual(self.code, 1)
        self.assertTrue(any(m.startswith("Checked 698 rows: 1 errors, 203 warnings") for m in self.messages))

    def test_html_report_written(self):
        html = (Path(self.tmp.name) / "rep" / "sample_QC_report.html").read_text(encoding="utf-8")
        self.assertIn("Annotation QC report", html)
        self.assertIn("Rows checked", html)
        self.assertIn("Official Website", html)

    def test_batch_from_input_folder(self):
        base = Path(self.tmp.name)
        (base / "in").mkdir(exist_ok=True)
        import shutil
        shutil.copy(SAMPLE, base / "in" / "one.xlsx")
        msgs = []
        code = sanity_checker.run(["--input-dir", str(base / "in"), "--output-dir", str(base / "out"),
                                   "--report-dir", str(base / "rep2")], log=msgs.append)
        self.assertEqual(code, 1)
        self.assertTrue((base / "out" / "one_QC.xlsx").exists())
        self.assertTrue((base / "rep2" / "one_QC_report.html").exists())

    def test_input_unchanged(self):
        self.assertEqual(sha(SAMPLE), self.hash_before)

    def test_expected_counts(self):
        expected = {"V-LIST": 1, "V-URL": 11, "C15": 15, "C16": 21, "C19": 72, "C21": 84}
        for rule, n in expected.items():
            self.assertEqual(self.by_rule[rule], n, rule)
        for rule in ("V-REQ", "V-DATE", "C09", "C10", "C01", "C02", "C03", "C04", "C05", "C06", "C07", "C08",
                     "C11", "C12", "C13", "C14", "C17", "C18", "C23", "C24"):
            self.assertEqual(self.by_rule[rule], 0, rule)

    def test_wrong_case_is_on_sources(self):
        hits = [r for r in self.issues if r[7] == "V-LIST"]
        self.assertEqual(hits[0][4], "Sources")
        self.assertEqual(hits[0][5], "Official Website")

    def test_summary_matches_issues(self):
        sh = self.wb["QC_Summary"]
        self.assertEqual(self.wb.sheetnames[0], "QC_Summary")
        top = {sh.cell(r, 1).value: sh.cell(r, 2).value for r in range(1, 10)}
        self.assertEqual(top["Rows checked"], 698)
        self.assertEqual(top["Total errors"], sum(1 for r in self.issues if r[6] == "Error"))
        self.assertEqual(top["Total warnings"], sum(1 for r in self.issues if r[6] == "Warning"))
        rule_rows = {}
        for r in range(1, sh.max_row + 1):
            if sh.cell(r, 1).value in self.by_rule or str(sh.cell(r, 1).value).startswith(("C", "V-")):
                if isinstance(sh.cell(r, 4).value, int):
                    rule_rows[sh.cell(r, 1).value] = sh.cell(r, 4).value
        self.assertEqual(sum(rule_rows.values()), len(self.issues))

    def test_flagged_cells_have_fill_note_and_link(self):
        ws = self.wb["Annotation"]
        issues = self.wb["QC_Issues"]
        for n in sorted({2, min(50, len(self.issues) + 1), len(self.issues) + 1}):
            cell = ws[issues.cell(n, 2).value]
            self.assertIsNotNone(cell.comment)
            self.assertIn(cell.fill.fgColor.rgb, ("FFFF9B9B", "FFFFEB84"))
            self.assertIn(f"'Annotation'!{cell.coordinate}", issues.cell(n, 2).hyperlink.location
                          if issues.cell(n, 2).hyperlink.location else issues.cell(n, 2).hyperlink.target)

    def test_qc_columns_added_once(self):
        ws = self.wb["Annotation"]
        headers = [c.value for c in ws[1]]
        for h in ("QC_Errors", "QC_Warnings", "QC_Flags"):
            self.assertEqual(headers.count(h), 1)
        self.assertEqual(headers[-3:], ["QC_Errors", "QC_Warnings", "QC_Flags"])

    def test_live_checks_present(self):
        ws = self.wb["Annotation"]
        self.assertEqual(self.wb["_QC_Lists"].sheet_state, "hidden")
        dv_text = " ".join(str(dv.sqref) for dv in ws.data_validations.dataValidation)
        for col in ("KL2:KL709", "KO2:KO709", "KS2:KS709"):
            self.assertIn(col, dv_text)
        self.assertGreater(len(list(ws.conditional_formatting)), 5)

    def test_rerun_does_not_duplicate(self):
        out2 = Path(self.tmp.name) / "again.xlsx"
        msgs = []
        code = sanity_checker.run([str(self.out), "--out", str(out2), "--live", "--no-report"], log=msgs.append)
        self.assertEqual(code, 1)
        self.assertTrue(any("1 errors, 203 warnings" in m for m in msgs))
        wb2 = load(out2)
        self.assertEqual([s for s in wb2.sheetnames if s.startswith("QC_")], ["QC_Summary", "QC_Issues"])
        headers = [c.value for c in wb2["Annotation"][1]]
        self.assertEqual(headers.count("QC_Errors"), 1)
        self.assertEqual(sum(1 for _ in wb2["QC_Issues"].iter_rows(min_row=2)), len(self.issues))
        self.assertEqual(len(wb2["Annotation"].data_validations.dataValidation),
                         len(self.wb["Annotation"].data_validations.dataValidation))


if __name__ == "__main__":
    unittest.main()
