"""Tests for ZeroKeep — every corruption class, protection, repair, CLI.

Run with:  python -m unittest discover -s tests -v
"""
import contextlib
import io
import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import zerokeep as zk

SAMPLE = ("name,mobile,cnic,code,batch,fee\n"
          "Ayesha,03001234567,3520212345678,MARCH1,1-2,45000\n"
          "Bilal,03219876543,3520298765432,12E5,3-4,45000\n")


class ZeroKeepTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def make_table(self, text, name="contacts.csv"):
        p = self.dir / name
        p.write_text(text, encoding="utf-8")
        return p, zk.read_csv(p)

    def test_classify_leading_zero(self):
        self.assertEqual(zk.classify("03001234567"), zk.LEADING_ZERO)

    def test_classify_long_number_cnic(self):
        self.assertEqual(zk.classify("3520212345678"), zk.LONG_NUMBER)

    def test_classify_scientific_code(self):
        self.assertEqual(zk.classify("12E5"), zk.SCIENTIFIC_CODE)

    def test_classify_date_like_codes(self):
        self.assertEqual(zk.classify("MARCH1"), zk.DATE_LIKE)
        self.assertEqual(zk.classify("1-2"), zk.DATE_LIKE)
        self.assertEqual(zk.classify("SEPT2"), zk.DATE_LIKE)

    def test_classify_formula_injection(self):
        self.assertEqual(zk.classify("=2+5"), zk.FORMULA)
        self.assertEqual(zk.classify("@SUM(A1:A9)"), zk.FORMULA)

    def test_safe_values_not_flagged(self):
        self.assertIsNone(zk.classify("45000"))
        self.assertIsNone(zk.classify("Ayesha Khan"))
        self.assertIsNone(zk.classify("98.5"))
        self.assertIsNone(zk.classify(""))

    def test_audit_finds_all_classes(self):
        _, table = self.make_table(SAMPLE)
        result = zk.audit(table)
        self.assertEqual(result.by_risk[zk.LEADING_ZERO], 2)
        self.assertEqual(result.by_risk[zk.LONG_NUMBER], 2)
        self.assertEqual(result.by_risk[zk.DATE_LIKE], 3)  # MARCH1, 1-2, 3-4
        self.assertEqual(result.by_risk[zk.SCIENTIFIC_CODE], 1)
        self.assertNotIn(table.header.index("fee"), result.text_columns)
        self.assertIn(table.header.index("mobile"), result.text_columns)

    def test_protect_writes_text_codes_and_numeric_fees(self):
        _, table = self.make_table(SAMPLE)
        result = zk.audit(table)
        out = self.dir / "contacts.safe.xlsx"
        zk.write_xlsx(table, result.text_columns, out)
        with zipfile.ZipFile(out) as z:
            sheet = z.read("xl/worksheets/sheet1.xml").decode()
        self.assertIn("03001234567", sheet)      # survives byte-for-byte
        self.assertIn("3520212345678", sheet)
        self.assertIn('t="inlineStr"', sheet)
        self.assertIn("<v>45000</v>", sheet)      # fee stays numeric

    def test_original_never_touched(self):
        src, _ = self.make_table(SAMPLE)
        before = src.read_bytes()
        self.assertEqual(zk.main(["protect", str(src)]), 0)
        self.assertEqual(src.read_bytes(), before)
        self.assertTrue((self.dir / "contacts.safe.xlsx").exists())
        self.assertTrue((self.dir / "contacts.audit.md").exists())

    def test_refuses_overwrite_without_force(self):
        src, _ = self.make_table(SAMPLE)
        self.assertEqual(zk.main(["protect", str(src)]), 0)
        self.assertEqual(zk.main(["protect", str(src)]), 2)
        self.assertEqual(zk.main(["protect", str(src), "--force"]), 0)

    def test_check_exit_code_gates_on_risk(self):
        risky, _ = self.make_table(SAMPLE)
        self.assertEqual(zk.main(["check", str(risky)]), 1)
        safe, _ = self.make_table("name,fee\nAyesha,45000\n", "safe.csv")
        self.assertEqual(zk.main(["check", str(safe)]), 0)

    def test_dry_run_writes_nothing(self):
        src, _ = self.make_table(SAMPLE)
        self.assertEqual(zk.main(["protect", str(src), "--dry-run"]), 0)
        self.assertFalse((self.dir / "contacts.safe.xlsx").exists())

    def test_repair_restores_stripped_mobile_and_cnic(self):
        _, table = self.make_table(
            "name,mobile,cnic\nAyesha,3001234567,520212345678\n")
        changes = zk.repair(table)
        self.assertEqual(table.rows[0][1], "03001234567")
        self.assertEqual(table.rows[0][2], "0520212345678")
        self.assertEqual(len(changes), 2)

    def test_repair_ignores_non_phone_columns(self):
        _, table = self.make_table("name,fee\nAyesha,3001234567\n")
        self.assertEqual(zk.repair(table), [])
        self.assertEqual(table.rows[0][1], "3001234567")

    def test_semicolon_and_bom_detection(self):
        p = self.dir / "eu.csv"
        p.write_bytes(b"\xef\xbb\xbfname;mobile\nAyesha;03001234567\n")
        table = zk.read_csv(p)
        self.assertEqual(table.delimiter, ";")
        self.assertTrue(table.has_bom)
        self.assertEqual(table.header, ["name", "mobile"])


    def test_json_audit_is_parseable_and_complete(self):
        src, _ = self.make_table(SAMPLE)
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = zk.main(["check", str(src), "--json"])
        self.assertEqual(code, 1)
        data = json.loads(buf.getvalue())
        self.assertEqual(data["by_risk"][zk.LEADING_ZERO], 2)
        self.assertIn("mobile", data["text_columns"])
        self.assertTrue(any(f["value"] == "03001234567"
                            for f in data["findings"]))

    def test_json_protect_stdout_stays_pure_json(self):
        src, _ = self.make_table(SAMPLE)
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            self.assertEqual(zk.main(["protect", str(src), "--json"]), 0)
        json.loads(buf.getvalue())  # no trailing human text
        self.assertTrue((self.dir / "contacts.safe.xlsx").exists())


    def test_text_columns_forces_safe_looking_column_to_text(self):
        # roll numbers like 59 look safe today; tomorrow's 059 would not.
        src, _ = self.make_table("name,roll_no,fee\nAyesha,59,45000\n")
        self.assertEqual(zk.main(
            ["protect", str(src), "--text-columns", "roll_no"]), 0)
        with zipfile.ZipFile(self.dir / "contacts.safe.xlsx") as z:
            sheet = z.read("xl/worksheets/sheet1.xml").decode()
        self.assertIn(">59</t>", sheet)        # stored as text
        self.assertIn("<v>45000</v>", sheet)   # fee still numeric

    def test_text_columns_unknown_name_is_an_error(self):
        src, _ = self.make_table(SAMPLE)
        self.assertEqual(zk.main(
            ["protect", str(src), "--text-columns", "rollno"]), 2)
        self.assertFalse((self.dir / "contacts.safe.xlsx").exists())

    def test_out_dir_writes_outputs_elsewhere(self):
        src, _ = self.make_table(SAMPLE)
        out = self.dir / "protected"
        self.assertEqual(zk.main(
            ["protect", str(src), "--out-dir", str(out)]), 0)
        self.assertTrue((out / "contacts.safe.xlsx").exists())
        self.assertTrue((out / "contacts.audit.md").exists())
        self.assertFalse((self.dir / "contacts.safe.xlsx").exists())


    def test_xlsx_has_bold_header_widths_and_autofilter(self):
        _, table = self.make_table(SAMPLE)
        out = self.dir / "contacts.safe.xlsx"
        zk.write_xlsx(table, zk.audit(table).text_columns, out)
        with zipfile.ZipFile(out) as z:
            sheet = z.read("xl/worksheets/sheet1.xml").decode()
            styles = z.read("xl/styles.xml").decode()
        self.assertIn('s="1"', sheet)                 # bold header style
        self.assertIn("<b/>", styles)
        self.assertIn("<cols>", sheet)
        self.assertIn('width="15"', sheet)            # CNIC col: 13+2
        self.assertIn('<autoFilter ref="A1:F3"/>', sheet)

    def test_batch_protect_many_files_one_run(self):
        a, _ = self.make_table(SAMPLE, "class-a.csv")
        b, _ = self.make_table(SAMPLE, "class-b.csv")
        self.assertEqual(zk.main(["protect", str(a), str(b)]), 0)
        self.assertTrue((self.dir / "class-a.safe.xlsx").exists())
        self.assertTrue((self.dir / "class-b.safe.xlsx").exists())

    def test_batch_check_exit_one_if_any_file_risky(self):
        safe, _ = self.make_table("name,fee\nAyesha,45000\n", "safe.csv")
        risky, _ = self.make_table(SAMPLE, "risky.csv")
        self.assertEqual(zk.main(["check", str(safe), str(risky)]), 1)
        self.assertEqual(zk.main(["check", str(safe)]), 0)

    def test_batch_missing_file_does_not_stop_the_rest(self):
        good, _ = self.make_table(SAMPLE, "good.csv")
        missing = self.dir / "nope.csv"
        self.assertEqual(
            zk.main(["protect", str(missing), str(good)]), 2)
        self.assertTrue((self.dir / "good.safe.xlsx").exists())

    def test_batch_json_is_one_parseable_array(self):
        a, _ = self.make_table(SAMPLE, "a.csv")
        b, _ = self.make_table("name,fee\nAyesha,45000\n", "b.csv")
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = zk.main(["check", str(a), str(b), "--json"])
        self.assertEqual(code, 1)
        data = json.loads(buf.getvalue())
        self.assertEqual([d["source"] for d in data], ["a.csv", "b.csv"])
        self.assertEqual(data[1]["at_risk"], 0)

    def test_duplicate_and_blank_headers_warn(self):
        _, table = self.make_table("name,mobile,,Mobile\nAyesha,0300,x,0301\n")
        result = zk.audit(table)
        self.assertTrue(any("duplicate header" in w
                            for w in result.warnings))
        self.assertTrue(any("blank header" in w for w in result.warnings))
        report = zk.format_audit(table, result, "x.csv")
        self.assertIn("Structural warnings:", report)

    def test_ragged_rows_warn_and_still_pad(self):
        _, table = self.make_table(
            "name,mobile,fee\nAyesha,03001234567\nBilal,03219876543,45000,x\n")
        self.assertEqual(table.ragged_rows, [1, 2])
        self.assertEqual(table.rows[0], ["Ayesha", "03001234567", ""])
        result = zk.audit(table)
        self.assertTrue(any("do not match the header width" in w
                            for w in result.warnings))

    def test_warnings_reach_json_even_when_safe(self):
        src, _ = self.make_table("name,name\nAyesha,Khan\n")
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = zk.main(["check", str(src), "--json"])
        self.assertEqual(code, 0)  # warnings inform, corruption gates
        data = json.loads(buf.getvalue())
        self.assertEqual(len(data["warnings"]), 1)

    def test_protect_embeds_audit_sheet_in_workbook(self):
        src, _ = self.make_table(SAMPLE)
        self.assertEqual(zk.main(["protect", str(src)]), 0)
        with zipfile.ZipFile(self.dir / "contacts.safe.xlsx") as z:
            names = z.namelist()
            self.assertIn("xl/worksheets/sheet2.xml", names)
            audit_sheet = z.read("xl/worksheets/sheet2.xml").decode()
            workbook = z.read("xl/workbook.xml").decode()
        self.assertIn("ZeroKeep Audit", workbook)
        self.assertIn("contacts.csv", audit_sheet)
        self.assertIn("MARCH1 [date-like]", audit_sheet)
        self.assertIn("03001234567 [leading-zero]", audit_sheet)

    def test_write_xlsx_without_audit_stays_single_sheet(self):
        _, table = self.make_table(SAMPLE)
        out = self.dir / "plain.xlsx"
        zk.write_xlsx(table, zk.audit(table).text_columns, out)
        with zipfile.ZipFile(out) as z:
            self.assertNotIn("xl/worksheets/sheet2.xml", z.namelist())


if __name__ == "__main__":
    unittest.main()
