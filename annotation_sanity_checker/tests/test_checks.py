"""Unit tests for value checks and combination checks."""
import sys
import unittest
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from checker.checks import V_DATE, V_LIST, V_REQ, V_URL, check_condition, check_value
from checker.rules import BLANK, FILLED, ColumnRule, Condition


def lst(required=True):
    return ColumnRule("Sources", "List", required, ["Official website", "Third party website", "Odd  Spacing "])


def cond(has, must, values=(), then="B"):
    return Condition("T1", "A", list(has), then, must, list(values), "Error")


class ValueChecks(unittest.TestCase):
    def test_exact_match_ok(self):
        self.assertEqual(check_value(lst(), "Official website"), [])
        self.assertEqual(check_value(lst(), "Odd  Spacing "), [])

    def test_case_variant(self):
        (rid, msg), = check_value(lst(), "Official Website")
        self.assertEqual(rid, V_LIST)
        self.assertIn("use 'Official website'", msg)

    def test_spacing_variant(self):
        (rid, msg), = check_value(lst(), "Odd Spacing")
        self.assertEqual(rid, V_LIST)
        self.assertIn("Spelling/spacing/case", msg)

    def test_not_in_list(self):
        (rid, msg), = check_value(lst(), "Wikipedia")
        self.assertEqual(rid, V_LIST)
        self.assertIn("not an allowed value", msg)

    def test_required_blank(self):
        self.assertEqual(check_value(lst(), None)[0][0], V_REQ)
        self.assertEqual(check_value(lst(), "   ")[0][0], V_REQ)
        self.assertEqual(check_value(lst(required=False), None), [])

    def test_url(self):
        rule = ColumnRule("Link", "URL", False)
        self.assertEqual(check_value(rule, "https://a.com"), [])
        self.assertEqual(check_value(rule, " HTTP://a.com"), [])
        self.assertEqual(check_value(rule, "Locate us")[0][0], V_URL)
        self.assertEqual(check_value(rule, None), [])

    def test_date(self):
        rule = ColumnRule("Date", "Date", False)
        self.assertEqual(check_value(rule, date(2024, 1, 5)), [])
        self.assertEqual(check_value(rule, "2024-01-05"), [])
        self.assertEqual(check_value(rule, "05/01/2024")[0][0], V_DATE)
        self.assertEqual(check_value(rule, "2024-13-40")[0][0], V_DATE)

    def test_text_only_required(self):
        rule = ColumnRule("Annotator", "Text", True)
        self.assertEqual(check_value(rule, "Asha"), [])
        self.assertEqual(check_value(rule, "")[0][0], V_REQ)


class UrlSeverity(unittest.TestCase):
    def test_url_failure_uses_configured_severity(self):
        from checker.checks import scan_sheet
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Link"])
        ws.append(["Locate us"])
        for sev in ("Warning", "Error"):
            rule = ColumnRule("Link", "URL", False)
            rule.url_severity = sev
            res = scan_sheet(ws, 1, {"link": 1}, [rule], [], "id", "who")
            self.assertEqual([i.severity for i in res.issues], [sev])


class ConditionChecks(unittest.TestCase):
    def test_one_of_pass_and_fail(self):
        c = cond(["Active"], "one of", ["X"])
        self.assertIsNone(check_condition(c, "Active", "X"))
        self.assertIsNotNone(check_condition(c, "Active", "Y"))

    def test_one_of_ignores_blank_then(self):
        self.assertIsNone(check_condition(cond(["Active"], "one of", ["X"]), "Active", None))

    def test_if_not_matching_is_ignored(self):
        self.assertIsNone(check_condition(cond(["Active"], "one of", ["X"]), "Close", "Y"))

    def test_if_value_matches_after_normalizing(self):
        self.assertIsNotNone(check_condition(cond(["Active"], "one of", ["X"]), " active ", "Y"))

    def test_double_space_value_matches(self):
        c = cond(["Close"], "one of", ["third party  reviews"])
        self.assertIsNone(check_condition(c, "Close", "third party  reviews"))

    def test_not_one_of(self):
        c = cond(["Active"], "not one of", ["Close"])
        self.assertIsNotNone(check_condition(c, "Active", "Close"))
        self.assertIsNone(check_condition(c, "Active", "Active"))
        self.assertIsNone(check_condition(c, "Active", None))

    def test_filled_and_blank(self):
        f = cond(["Active", "Close"], "filled")
        self.assertIsNotNone(check_condition(f, "Close", None))
        self.assertIsNone(check_condition(f, "Close", "x"))
        b = cond(["Does Not Exist"], "blank")
        self.assertIsNotNone(check_condition(b, "Does Not Exist", "x"))
        self.assertIsNone(check_condition(b, "Does Not Exist", " "))

    def test_special_if_values(self):
        self.assertIsNotNone(check_condition(cond([FILLED], "filled"), "x", None))
        self.assertIsNone(check_condition(cond([FILLED], "filled"), None, None))
        self.assertIsNotNone(check_condition(cond([BLANK], "filled"), None, None))

    def test_custom_message(self):
        c = cond(["A"], "filled")
        c.message = "custom"
        self.assertEqual(check_condition(c, "A", None), "custom")


if __name__ == "__main__":
    unittest.main()
