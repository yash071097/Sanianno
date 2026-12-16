"""A new row in rules.xlsx Conditions changes results with no code change."""
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import sanity_checker  # noqa: E402


def make_rules(path, extra=False):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    st = wb.create_sheet("Settings")
    st.append(["Key", "Value"])
    for row in (("Data sheet", "Data"), ("Header row", 1), ("ID column", "id"), ("Annotator column", "who")):
        st.append(row)
    cols = wb.create_sheet("Columns")
    cols.append(["Column", "Type", "Required", "Allowed value 1", "Allowed value 2"])
    cols.append(["Status", "List", "Yes", "Active", "Closed"])
    cols.append(["Note", "Text", "No"])
    cond = wb.create_sheet("Conditions")
    cond.append(["ID", "If column", "Has value", "Then column", "Must be", "Values", "Severity", "Message"])
    if extra:
        cond.append(["X1", "Status", "Closed", "Note", "filled", "", "Warning", ""])
    wb.save(path)


def make_data(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["id", "who", "Status", "Note"])
    ws.append([1, "a", "Closed", None])
    ws.append([2, "b", "closed", "x"])
    ws.append([None, None, None, None])
    wb.save(path)


class RulesEdit(unittest.TestCase):
    def test_new_condition_changes_results(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            data = tmp / "d.xlsx"
            make_data(data)
            logs = []
            for name, extra, expect in (("r1.xlsx", False, "1 errors, 0 warnings"),
                                        ("r2.xlsx", True, "1 errors, 1 warnings")):
                make_rules(tmp / name, extra)
                logs.clear()
                sanity_checker.run([str(data), "--rules", str(tmp / name), "--out", str(tmp / "o.xlsx"), "--no-report"],
                                   log=logs.append)
                self.assertTrue(any(f"Checked 2 rows: {expect}" in m for m in logs), logs)

    def test_folder_mode_skips_processed_files(self):
        import os
        import time
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            (tmp / "in").mkdir()
            make_data(tmp / "in" / "a.xlsx")
            make_data(tmp / "in" / "b.xlsx")
            make_rules(tmp / "r.xlsx")
            base = ["--rules", str(tmp / "r.xlsx"), "--input-dir", str(tmp / "in"),
                    "--output-dir", str(tmp / "out"), "--no-report"]

            def go(*extra):
                logs = []
                sanity_checker.run(base + list(extra), log=logs.append)
                return [m for m in logs if m.startswith("Checked")], [m for m in logs if m.startswith("Skipped")]

            done, skipped = go()
            self.assertEqual((len(done), len(skipped)), (2, 0))
            done, skipped = go()  # nothing new
            self.assertEqual((len(done), len(skipped)), (0, 2))
            (tmp / "in" / "c.xlsx").write_bytes((tmp / "in" / "a.xlsx").read_bytes())  # a new file
            done, skipped = go()
            self.assertEqual((len(done), len(skipped)), (1, 2))
            later = time.time() + 5  # b edited after it was processed
            os.utime(tmp / "in" / "b.xlsx", (later, later))
            done, skipped = go()
            self.assertEqual((len(done), len(skipped)), (1, 2))
            done, skipped = go("--force")
            self.assertEqual((len(done), len(skipped)), (3, 0))

    def test_missing_sheet_exits_cleanly(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            make_data(tmp / "d.xlsx")
            make_rules(tmp / "r.xlsx")
            logs = []
            code = sanity_checker.run([str(tmp / "d.xlsx"), "--rules", str(tmp / "r.xlsx"), "--sheet", "Nope", "--no-report"],
                                      log=logs.append)
            self.assertEqual(code, 2)
            self.assertTrue(any("not found" in m for m in logs))


if __name__ == "__main__":
    unittest.main()
