import importlib.util
import json
import pathlib
import sys
import tempfile
import unittest
import zipfile
from unittest.mock import patch


spec = importlib.util.spec_from_file_location("check", pathlib.Path(__file__).parents[1] / "tools/check.py")
check = importlib.util.module_from_spec(spec)
spec.loader.exec_module(check)


class ReliabilityTests(unittest.TestCase):
    def test_empty_input_resets_inventory_and_preserves_argv(self):
        check.INV = {"targets": ["감사원"]}
        previous = sys.argv
        with tempfile.TemporaryDirectory() as directory:
            result = json.loads(check.run_all([directory]))
        self.assertEqual(result["status"], "unrecognized")
        self.assertEqual(result["targets"], [])
        self.assertIs(sys.argv, previous)

    def test_parse_failure_is_error(self):
        with tempfile.TemporaryDirectory() as directory:
            path = pathlib.Path(directory) / "broken.xlsx"
            path.write_bytes(b"not a workbook")
            result = json.loads(check.run_all([str(path)]))
        self.assertEqual(result["status"], "error")
        self.assertGreater(result["error_count"], 0)

    def test_runtime_exception_is_not_skip_or_clean(self):
        def main():
            check.INV = {"targets": ["총학"]}
            check.run("test", lambda: 1 / 0)
        with patch.object(check, "main", main):
            result = json.loads(check.run_all([]))
        self.assertEqual(result["status"], "error")
        self.assertEqual(result["skip_count"], 0)

    def test_missing_formula_cache_does_not_pass_sum_check(self):
        with tempfile.TemporaryDirectory() as directory:
            path = pathlib.Path(directory) / "budget.xlsx"
            wb = check.openpyxl.Workbook()
            ws = wb.active
            for cell, value in {"F1": "코드", "G1": "예산", "H1": "결산", "A2": "지출",
                                "F3": "401", "D3": "행사", "G3": "=100", "H3": "=100",
                                "C4": "지출소계", "G4": "=999", "H4": "=999"}.items():
                ws[cell] = value
            wb.save(path)
            result = json.loads(check.run_all([str(path)]))
        self.assertEqual(result["status"], "error")
        self.assertIn("금액 수식 계산값", " ".join(result["errors"]))
        self.assertEqual(check.INV["actual"], [])

    def test_failed_check_without_finding_still_reports_issue(self):
        def main():
            check.INV = {"targets": ["총학"]}
            check.out("FAIL", "balance mismatch")
        with patch.object(check, "main", main):
            result = json.loads(check.run_all([]))
        self.assertEqual(result["status"], "issues")
        self.assertEqual(result["fail_count"], 1)

    def test_missing_checks_are_incomplete(self):
        def main():
            check.INV = {"targets": ["총학"]}
            check.out("SKIP", "missing comparison file")
        with patch.object(check, "main", main):
            result = json.loads(check.run_all([]))
        self.assertEqual(result["status"], "incomplete")

    def test_zip_rejects_traversal_and_keeps_duplicate_basenames(self):
        with tempfile.TemporaryDirectory() as directory:
            archive = pathlib.Path(directory) / "test.zip"
            for member in ("../outside.pdf", "a/../../outside.pdf", "C:/outside.pdf", "..\\outside.pdf"):
                with self.subTest(member=member):
                    with zipfile.ZipFile(archive, "w") as z:
                        z.writestr(member, b"bad")
                    for extract in (check.unzip_all, check.unzip_members):
                        with self.assertRaises(ValueError):
                            extract(str(archive))
            with zipfile.ZipFile(archive, "w") as z:
                z.writestr("a/same.pdf", b"first")
                z.writestr("b/same.pdf", b"second")
            paths = check.unzip_members(str(archive))
            self.assertEqual([pathlib.Path(p).read_bytes() for p in paths], [b"first", b"second"])


if __name__ == "__main__":
    unittest.main()
