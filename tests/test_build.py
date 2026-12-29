# -*- coding: utf-8 -*-
"""Unit and end-to-end tests for build.py (stdlib unittest only).

All files are created in tempfile.TemporaryDirectory; nothing is written to the repo.
"""
import base64
import contextlib
import datetime as dt
import gzip
import io
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import openpyxl  # noqa: E402

import build  # noqa: E402

PLACEHOLDERS = (
    "__META_JSON__",
    "__DATA_GZ_B64__",
    "__DATA_PLAIN_B64__",
    "__INBOUND_GZ_B64__",
    "__INBOUND_PLAIN_B64__",
)


def write_xlsx(path, sheets):
    """sheets: list of (title, rows). Empty rows list -> empty sheet."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, rows in sheets:
        ws = wb.create_sheet(title)
        for r in rows:
            ws.append(list(r))
    wb.save(path)
    wb.close()


def write_text(path, text, encoding="utf-8"):
    with open(path, "w", encoding=encoding, newline="") as fh:
        fh.write(text)


def plain_b64(obj):
    raw = json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    return base64.b64encode(raw).decode("ascii")


class TmpDirMixin:
    def setUp(self):
        self._td = tempfile.TemporaryDirectory()
        self.tmp = Path(self._td.name)

    def tearDown(self):
        self._td.cleanup()


class TestCellText(unittest.TestCase):
    def test_none(self):
        self.assertEqual(build.cell_text(None), "")

    def test_datetime(self):
        self.assertEqual(build.cell_text(dt.datetime(2026, 1, 2, 3, 4, 5)), "2026-01-02 03:04:05")

    def test_date(self):
        self.assertEqual(build.cell_text(dt.date(2026, 1, 2)), "2026-01-02")

    def test_strip_string(self):
        self.assertEqual(build.cell_text("  abc \t\n"), "abc")

    def test_number(self):
        self.assertEqual(build.cell_text(42), "42")


class TestLoadRowsXlsx(TmpDirMixin, unittest.TestCase):
    def setUp(self):
        super().setUp()
        self.path = self.tmp / "book.xlsx"
        write_xlsx(self.path, [
            ("First", [("SN", "Name"), ("A1", "x"), (None, None), ("A2", "y")]),
            ("Second", [("Serial", "Qty", "Extra"), ("B1", 3, "e")]),
        ])

    def test_default_first_sheet(self):
        header, rows = build.load_rows(self.path)
        self.assertEqual(header, ["SN", "Name"])
        self.assertEqual(rows, [["A1", "x"], ["A2", "y"]])  # blank row skipped

    def test_sheet_by_name(self):
        header, rows = build.load_rows(self.path, sheet="Second")
        self.assertEqual(header, ["Serial", "Qty", "Extra"])
        self.assertEqual(rows, [["B1", "3", "e"]])

    def test_sheet_by_index(self):
        header, _ = build.load_rows(self.path, sheet="1")
        self.assertEqual(header, ["Serial", "Qty", "Extra"])
        header0, _ = build.load_rows(self.path, sheet="0")
        self.assertEqual(header0, ["SN", "Name"])

    def test_missing_sheet_name(self):
        with self.assertRaises(ValueError):
            build.load_rows(self.path, sheet="Nope")

    def test_index_out_of_range(self):
        for bad in ("2", "-1"):
            with self.subTest(sheet=bad), self.assertRaises(ValueError):
                build.load_rows(self.path, sheet=bad)

    def test_empty_sheet(self):
        p = self.tmp / "empty.xlsx"
        write_xlsx(p, [("Blank", [])])
        with self.assertRaises(ValueError):
            build.load_rows(p)


class TestLoadRowsCsv(TmpDirMixin, unittest.TestCase):
    def test_bom_blank_and_padding(self):
        p = self.tmp / "data.csv"
        write_text(p, "SN,Name,Qty\r\nA1,x,1\r\n\r\n,,\r\nA2,y\r\nA3,z,3,overflow\r\n", encoding="utf-8-sig")
        header, rows = build.load_rows(p)
        self.assertEqual(header, ["SN", "Name", "Qty"])  # BOM stripped
        self.assertEqual(rows, [["A1", "x", "1"], ["A2", "y", ""], ["A3", "z", "3"]])

    def test_uppercase_suffix(self):
        p = self.tmp / "DATA.CSV"
        write_text(p, "SN\nA1\n")
        self.assertEqual(build.load_rows(p), (["SN"], [["A1"]]))

    def test_empty_csv(self):
        p = self.tmp / "empty.csv"
        write_text(p, "")
        with self.assertRaises(ValueError):
            build.load_rows(p)


class TestSnColumn(unittest.TestCase):
    def test_aliases_case_insensitive(self):
        for alias in ("SerialNumber", "Serial Number", "serial_number", "SN", "sn", "SERIALNUMBER", " Sn "):
            with self.subTest(alias=alias):
                self.assertEqual(build.sn_column(["Name", alias, "Qty"]), 1)

    def test_fallback_zero(self):
        self.assertEqual(build.sn_column(["Name", "Qty"]), 0)

    def test_explicit_name(self):
        self.assertEqual(build.sn_column(["SN", "Code"], explicit=" code "), 1)

    def test_explicit_index(self):
        self.assertEqual(build.sn_column(["SN", "Code", "X"], explicit="2"), 2)

    def test_explicit_invalid(self):
        for bad in ("Missing", "3", "-1"):
            with self.subTest(explicit=bad), self.assertRaises(ValueError):
                build.sn_column(["SN", "Code", "X"], explicit=bad)


class TestColumnMapping(unittest.TestCase):
    def test_default_aliases_and_labels(self):
        header = ["SN", "状态", "库位", "类别"]
        result = build.resolve_columns(header)
        self.assertEqual(result["indexes"], {"status": 1, "category": 3, "location": 2})
        self.assertEqual(result["labels"], {"status": "状态", "category": "类别", "location": "库位"})

    def test_missing_fields_fall_back_to_defaults(self):
        result = build.resolve_columns(["SN", "Name"])
        self.assertEqual(result["indexes"], {"status": -1, "category": -1, "location": -1})
        self.assertEqual(result["labels"], {"status": "Status", "category": "Category", "location": "Warehouse"})

    def test_explicit_name_and_index(self):
        result = build.resolve_columns(["SN", "当前状态", "库位"], ["status= 当前状态 ", "location=2"])
        self.assertEqual(result["indexes"]["status"], 1)
        self.assertEqual(result["indexes"]["location"], 2)
        self.assertEqual(result["labels"]["status"], "当前状态")

    def test_explicit_invalid_specs(self):
        header = ["SN", "状态"]
        for specs in (
            ["status"],
            ["bogus=状态"],
            ["status="],
            ["status=Missing"],
            ["status=9"],
            ["status=状态", "status=0"],
        ):
            with self.subTest(specs=specs), self.assertRaises(ValueError):
                build.resolve_columns(header, specs)


class TestDedupe(unittest.TestCase):
    def test_dedupe(self):
        rows = [["a1", "first"], ["A1", "dup"], ["", "empty"], ["  ", "blank"], ["b2", "keep"], [" a1 ", "dup2"]]
        self.assertEqual(build.dedupe(rows, 0), [["a1", "first"], ["b2", "keep"]])


class TestB64Gzip(unittest.TestCase):
    def test_roundtrip(self):
        raw = "hello 世界 ".encode("utf-8") * 50
        enc = build.b64_gzip(raw)
        self.assertIsInstance(enc, str)
        self.assertEqual(gzip.decompress(base64.b64decode(enc)), raw)

    def test_empty(self):
        self.assertEqual(gzip.decompress(base64.b64decode(build.b64_gzip(b""))), b"")


class TestMain(TmpDirMixin, unittest.TestCase):
    def run_main(self, argv):
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = build.main(argv)
        return code, out.getvalue(), err.getvalue()

    def setUp(self):
        super().setUp()
        self.header = ["SerialNumber", "Name"]
        self.data = [["S%03d" % i, "n%d" % i] for i in range(10)]
        self.xlsx = self.tmp / "in.xlsx"
        write_xlsx(self.xlsx, [("Main", [self.header] + self.data + [["s000", "dup"]])])
        self.out = self.tmp / "out" / "index.html"

    def assert_clean_html(self):
        self.assertTrue(self.out.is_file())
        html = self.out.read_text(encoding="utf-8")
        for ph in PLACEHOLDERS:
            self.assertNotIn(ph, html)
        self.assertFalse(list(self.out.parent.glob("*.tmp*")))
        return html

    def test_xlsx_full(self):
        code, stdout, _ = self.run_main(["--input", str(self.xlsx), "--output", str(self.out)])
        self.assertEqual(code, 0)
        html = self.assert_clean_html()
        self.assertIn(plain_b64({"header": self.header, "rows": self.data}), html)
        self.assertIn('"totalRows": 11', html)
        self.assertIn('"uniqueRows": 10', html)
        self.assertIn('"embeddedRows": 10', html)
        self.assertIn(plain_b64({"header": [], "rows": []}), html)
        self.assertIn("embedded: 10", stdout)

    def test_csv_input(self):
        csv_path = self.tmp / "in.csv"
        write_text(csv_path, "Code,SN\r\nx,A\r\ny,a\r\nz,B\r\n", encoding="utf-8-sig")
        code, _, _ = self.run_main(["--input", str(csv_path), "--output", str(self.out)])
        self.assertEqual(code, 0)
        html = self.assert_clean_html()
        self.assertIn(plain_b64({"header": ["Code", "SN"], "rows": [["x", "A"], ["z", "B"]]}), html)
        self.assertIn('"snIndex": 1', html)

    def test_column_mapping_embedded_in_html(self):
        mapped = self.tmp / "mapped.xlsx"
        header = ["SN", "当前状态", "库位"]
        rows = [["A1", "In Stock", "WH-1"], ["A2", "In Repair", "WH-2"]]
        write_xlsx(mapped, [("Main", [header] + rows)])
        code, _, err = self.run_main([
            "--input", str(mapped), "--output", str(self.out),
            "--sn-column", "SN", "--map", "status=当前状态", "--map", "location=2"])
        self.assertEqual(code, 0, err)
        html = self.assert_clean_html()
        self.assertIn(plain_b64({"header": header, "rows": rows}), html)
        self.assertIn('"status": 1', html)
        self.assertIn('"location": 2', html)
        self.assertIn('"category": -1', html)
        self.assertIn('"status": "当前状态"', html)
        self.assertIn('"location": "库位"', html)

    @unittest.skipUnless(shutil.which("node"), "dashboard smoke test needs Node.js")
    def test_outbound_stock_status(self):
        src = self.tmp / "stock.csv"
        write_text(src, "SN,Warehouse,Availability\n"
                   "A,Stockholm,In Stock\nB,Stockholm,Out of Stock\n"
                   "C,Stockholm,Not in Stock\nD,Stockholm,Awaiting restock\n"
                   "E,Stockholm, in  STOCK \nF,Stockholm,\n")
        code, _, err = self.run_main([
            "--input", str(src), "--output", str(self.out), "--map", "status=Availability"])
        self.assertEqual(code, 0, err)
        subprocess.run(["node", str(ROOT / "tests" / "check_stock.cjs"), str(self.out)], check=True)

    def test_bad_column_mapping_returns_2(self):
        code, _, err = self.run_main([
            "--input", str(self.xlsx), "--output", str(self.out), "--map", "bogus=Name"])
        self.assertEqual(code, 2)
        self.assertIn("Unknown field", err)
        self.assertFalse(self.out.exists())

    def test_pilot_limit(self):
        code, stdout, _ = self.run_main(
            ["--input", str(self.xlsx), "--output", str(self.out), "--pilot", "--pilot-limit", "3"])
        self.assertEqual(code, 0)
        html = self.assert_clean_html()
        self.assertIn(plain_b64({"header": self.header, "rows": self.data[:3]}), html)
        self.assertIn('"embeddedRows": 3', html)
        self.assertIn('"uniqueRows": 10', html)
        self.assertIn('"pilot": true', html)
        self.assertIn("(pilot)", stdout)

    def test_pilot_limit_ignored_without_pilot(self):
        code, _, _ = self.run_main(["--input", str(self.xlsx), "--output", str(self.out), "--pilot-limit", "3"])
        self.assertEqual(code, 0)
        self.assertIn('"embeddedRows": 10', self.assert_clean_html())

    def test_inbound(self):
        ib = self.tmp / "inbound.csv"
        write_text(ib, "SN,Dock\nS001,D1\nS002,D2\n")
        code, _, _ = self.run_main(
            ["--input", str(self.xlsx), "--output", str(self.out), "--inbound", str(ib)])
        self.assertEqual(code, 0)
        html = self.assert_clean_html()
        self.assertIn(plain_b64({"header": ["SN", "Dock"], "rows": [["S001", "D1"], ["S002", "D2"]]}), html)

    def test_missing_input(self):
        code, _, err = self.run_main(["--input", str(self.tmp / "nope.xlsx"), "--output", str(self.out)])
        self.assertEqual(code, 2)
        self.assertIn("not found", err)
        self.assertFalse(self.out.exists())

    def test_missing_inbound(self):
        code, _, _ = self.run_main(
            ["--input", str(self.xlsx), "--output", str(self.out), "--inbound", str(self.tmp / "nope.csv")])
        self.assertEqual(code, 2)
        self.assertFalse(self.out.exists())

    def test_pilot_limit_below_one(self):
        for bad in ("0", "-5"):
            with self.subTest(limit=bad):
                code, _, err = self.run_main(
                    ["--input", str(self.xlsx), "--output", str(self.out), "--pilot", "--pilot-limit", bad])
                self.assertEqual(code, 2)
                self.assertIn("--pilot-limit", err)
        self.assertFalse(self.out.exists())

    def test_bad_sheet_returns_2(self):
        code, _, _ = self.run_main(["--input", str(self.xlsx), "--output", str(self.out), "--sheet", "Nope"])
        self.assertEqual(code, 2)

    def test_bad_sn_column_returns_2(self):
        code, _, _ = self.run_main(["--input", str(self.xlsx), "--output", str(self.out), "--sn-column", "Bogus"])
        self.assertEqual(code, 2)

    def test_sample_inventory_csv_builds(self):
        sample_csv = build.HERE / "examples" / "sample_inventory.csv"
        sample_xlsx = build.HERE / "examples" / "sample_inventory.xlsx"
        self.assertTrue(sample_csv.is_file())
        self.assertEqual(build.load_rows(sample_csv), build.load_rows(sample_xlsx))
        code, _, _ = self.run_main(
            ["--input", str(sample_csv), "--output", str(self.out), "--sn-column", "SerialNumber"])
        self.assertEqual(code, 0)
        html = self.assert_clean_html()
        self.assertIn('"uniqueRows": 150', html)
        self.assertIn('"embeddedRows": 150', html)


if __name__ == "__main__":
    unittest.main()
