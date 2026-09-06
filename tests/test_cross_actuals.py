import contextlib
import importlib.util
import io
import pathlib
import unittest


spec = importlib.util.spec_from_file_location("cross_check", pathlib.Path(__file__).parents[1] / "tools/check.py")
check = importlib.util.module_from_spec(spec)
spec.loader.exec_module(check)


def item(amount, kind="지출", fund=0, row=2):
    return dict(code="401", kind=kind, fund=fund, name=kind, vals=[amount, amount], row=row)


def document(items):
    return dict(items=items, file="fixture.xlsx", name="Sheet", cc=6)


class CrossActualTests(unittest.TestCase):
    def compare(self, left, right):
        check.FAILS.clear()
        check.FINDINGS.clear()
        with contextlib.redirect_stdout(io.StringIO()) as output:
            check.check_cross_actuals(document(left), document(right))
        return output.getvalue()

    def test_same_code_income_difference_is_not_hidden_by_expense(self):
        result = self.compare([item(100, "수입"), item(50)], [item(999, "수입"), item(50)])
        self.assertIn("[FAIL]", result)
        self.assertIn("수입 / 학생회비 / 코드 401", result)
        self.assertIn("결산 불일치", result)

    def test_same_code_fund_difference_is_not_hidden(self):
        result = self.compare([item(100), item(50, fund=1)], [item(999), item(50, fund=1)])
        self.assertIn("[FAIL]", result)

    def test_duplicate_identity_is_reported_and_not_compared_arbitrarily(self):
        result = self.compare([item(100, row=2), item(50, row=3)], [item(50)])
        self.assertIn("동일 항목 중복 (2, 3행)", result)
        self.assertNotIn("결산 불일치", result)
        self.assertEqual(len(check.FINDINGS), 1)

    def test_valid_shared_codes_match_independent_of_order(self):
        rows = [item(100, "수입"), item(50), item(70, fund=1)]
        self.assertIn("[OK]", self.compare(rows, list(reversed(rows))))
        self.assertFalse(check.FINDINGS)

    def test_changed_kind_is_missing_identity_on_each_side(self):
        result = self.compare([item(100, "수입")], [item(100)])
        self.assertIn("감사원본에만", result)
        self.assertIn("총학본에만", result)


if __name__ == "__main__":
    unittest.main()
