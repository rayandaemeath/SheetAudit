import hashlib
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook
from sheetaudit.audit import audit, InputError

RULES = {"required": ["ID", "Q"], "numeric": ["Q", "P", "T"],
         "unique": ["ID"], "products": [{"quantity": "Q", "unit_price": "P", "total": "T"}]}


class AuditTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)

    def tearDown(self):
        self.temp.cleanup()

    def csv(self, content):
        path = self.root / "table.csv"
        path.write_text(content, encoding="utf-8")
        return path

    def test_clean_zero_and_decimal_tolerance(self):
        result = audit(self.csv("ID,Q,P,T\nA,0,2,0\nB,0.1,0.2,0.03\n"), RULES)
        self.assertEqual(result["issue_count"], 0)
        self.assertEqual(result["rows_checked"], 2)

    def test_findings_and_no_leak(self):
        result = audit(self.csv("ID,Q,P,T\nprivate-example,2,5,9\nprivate-example,,5,0\nC,NaN,1,0\n"), RULES)
        codes = [x["code"] for x in result["issues"]]
        self.assertIn("product_mismatch", codes)
        self.assertIn("duplicate_key", codes)
        self.assertIn("missing_required", codes)
        self.assertIn("invalid_number", codes)
        self.assertIn("product_unverified", codes)
        self.assertNotIn("private-example", json.dumps(result))
        dup = next(i for i in result["issues"] if i["code"] == "duplicate_key")
        self.assertEqual((dup["row"], dup["first_row"]), (3, 2))

    def test_composite_key_missing_and_duplicate(self):
        result = audit(self.csv("A,B\nx,y\nx,z\nx,y\nx,\n"), {"unique": ["A", "B"]})
        self.assertEqual([x["code"] for x in result["issues"]], ["duplicate_key", "missing_key"])

    def test_blank_rows_and_extra_cells(self):
        result = audit(self.csv("ID,Q\nA,1\n,\nB,2,extra\n"), {"required": ["ID"]})
        self.assertEqual(result["blank_rows_skipped"], 1)
        self.assertEqual(result["issues"][0]["code"], "extra_cells")

    def test_missing_header(self):
        with self.assertRaises(InputError):
            audit(self.csv("ID,Q\nA,1\n"), {"required": ["T"]})

    def test_duplicate_header(self):
        with self.assertRaises(InputError):
            audit(self.csv("ID,ID\nA,1\n"), {"required": ["ID"]})

    def test_bad_rules(self):
        for rules in ({}, {"required": "ID"}, {"products": [{"quantity": "Q"}]}, {"unknown": []}):
            with self.subTest(rules=rules), self.assertRaises(InputError):
                audit(self.csv("ID,Q\nA,1\n"), rules)

    def test_csv_bom_and_quoted_record(self):
        path = self.csv("\ufeffID,Q\n\"A,b\",1\n")
        self.assertEqual(audit(path, {"required": ["ID"], "numeric": ["Q"]})["issue_count"], 0)

    def test_xlsx_formula_and_source_unchanged(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Demo"
        sheet.append(["ID", "Q", "P", "T"])
        sheet.append(["A", 2, 5, "=B2*C2"])
        sheet.append(["B", 1, 5, 5])
        workbook.create_sheet("Other")
        path = self.root / "sample.xlsx"
        workbook.save(path)
        workbook.close()
        before = hashlib.sha256(path.read_bytes()).hexdigest()
        with self.assertRaises(InputError):
            audit(path, RULES)
        result = audit(path, RULES, "Demo")
        self.assertEqual([i["code"] for i in result["issues"]], ["formula_unverified"])
        self.assertEqual(before, hashlib.sha256(path.read_bytes()).hexdigest())

    def test_cli_exit_codes(self):
        rules = self.root / "rules.json"
        rules.write_text(json.dumps({"required": ["ID"]}), encoding="utf-8")
        for data, code in (("ID,Q\nA,1\n", 0), ("ID,Q\n,1\n", 1), ("Q\n1\n", 2)):
            run = subprocess.run([sys.executable, "-m", "sheetaudit", str(self.csv(data)),
                                  "--rules", str(rules)], capture_output=True, text=True)
            self.assertEqual(run.returncode, code, run.stderr)


if __name__ == "__main__":
    unittest.main()
