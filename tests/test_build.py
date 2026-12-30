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
import re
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


class BuildMixin(TmpDirMixin):
    def run_main(self, argv):
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            try:
                code = build.main(argv)
            except SystemExit as exc:
                code = exc.code
        return code, out.getvalue(), err.getvalue()

    def assert_clean_html(self, out=None):
        out = out or self.out
        self.assertTrue(out.is_file())
        html = out.read_text(encoding="utf-8")
        for ph in PLACEHOLDERS:
            self.assertNotIn(ph, html)
        self.assertFalse(list(out.parent.glob("*.tmp*")))
        return html


class TestResolveConflicts(unittest.TestCase):
    def test_first_last_skip(self):
        rows = [["a1", "v1"], ["A1", "v2"], ["b2", "b"], [" a1 ", "v3"], ["", "blank"], ["B2", "b2"]]
        self.assertEqual(build.resolve_conflicts(rows, 0, "first"),
                         [["a1", "v1"], ["b2", "b"]])
        self.assertEqual(build.resolve_conflicts(rows, 0, "last"),
                         [[" a1 ", "v3"], ["B2", "b2"]])
        self.assertEqual(build.resolve_conflicts(rows, 0, "skip"), [])

    def test_invalid_policy(self):
        with self.assertRaises(ValueError):
            build.resolve_conflicts([["A1"]], 0, "bogus")


class TestMergeSources(TmpDirMixin, unittest.TestCase):
    def setUp(self):
        super().setUp()
        self.book = self.tmp / "book.xlsx"
        write_xlsx(self.book, [
            ("A", [["SN", "Status", "Qty"], ["S1", "In Stock", "1"], ["S2", "In Repair", "2"]]),
            ("B", [["SerialNumber", "状态", "Note"], ["S1", "In Use", "x"], ["S3", "In Stock", "y"]]),
        ])
        self.sources = build.collect_sources([str(self.book)], all_sheets=True)

    def test_collect_all_sheets(self):
        self.assertEqual(len(self.sources), 2)
        self.assertEqual([s["sheet"] for s in self.sources], ["A", "B"])
        self.assertEqual([s["snIndex"] for s in self.sources], [0, 0])
        self.assertEqual(self.sources[1]["columnMap"]["status"], 1)

    def test_union_header_and_field_normalization(self):
        m = build.merge_sources(self.sources)
        self.assertEqual(m["header"], ["SN", "Status", "Qty", "SerialNumber", "状态", "Note", "Source"])
        self.assertEqual(m["snIndex"], 0)
        self.assertEqual(m["columns"]["indexes"], {"status": 1, "category": -1, "location": -1})
        self.assertEqual(m["columns"]["labels"], {"status": "Status", "category": "Category", "location": "Warehouse"})
        self.assertEqual(m["totalRows"], 4)
        self.assertEqual(m["uniqueRows"], 3)
        rows = {r[0]: r for r in m["rows"]}
        self.assertEqual(rows["S1"][1], "In Stock")  # first-wins
        self.assertEqual(rows["S1"][6], "book.xlsx / A")
        self.assertEqual(rows["S3"][1], "In Stock")  # alias 状态 -> unified Status
        self.assertEqual(rows["S3"][3], "S3")        # alias SerialNumber -> unified SN
        self.assertEqual(rows["S3"][6], "book.xlsx / B")

    def test_conflict_policies(self):
        for policy, expected in (("first", "In Stock"), ("last", "In Use"), ("skip", None)):
            with self.subTest(policy=policy):
                m = build.merge_sources(self.sources, conflict=policy)
                rows = {r[0]: r for r in m["rows"]}
                self.assertEqual("S1" in rows, expected is not None)
                if expected is not None:
                    self.assertEqual(rows["S1"][1], expected)
                self.assertEqual(m["uniqueRows"], 2 if expected is None else 3)

    def test_no_source_column(self):
        m = build.merge_sources(self.sources, include_source=False)
        self.assertEqual(m["sourceColumn"], None)
        self.assertNotIn("Source", m["header"])

    def test_custom_source_column(self):
        m = build.merge_sources(self.sources, source_column="Origin")
        self.assertEqual(m["header"][-1], "Origin")
        self.assertEqual(m["sourceColumn"], "Origin")

    def test_source_column_name_collision(self):
        with self.assertRaises(ValueError):
            build.merge_sources(self.sources, source_column="Status")


class TestMergeMain(BuildMixin, unittest.TestCase):
    def setUp(self):
        super().setUp()
        self.out = self.tmp / "out" / "merged.html"
        self.book = self.tmp / "book.xlsx"
        write_xlsx(self.book, [
            ("A", [["SN", "Status", "Qty"], ["S1", "In Stock", "1"], ["S2", "In Repair", "2"]]),
            ("B", [["SerialNumber", "状态", "Note"], ["S1", "In Use", "x"], ["S3", "In Stock", "y"]]),
        ])

    def test_all_sheets_build(self):
        code, stdout, err = self.run_main(["--input", str(self.book), "--all-sheets", "--output", str(self.out)])
        self.assertEqual(code, 0, err)
        html = self.assert_clean_html()
        self.assertIn('"merged": true', html)
        self.assertIn('"sourceColumn": "Source"', html)
        self.assertIn('"totalRows": 4', html)
        self.assertIn('"uniqueRows": 3', html)
        self.assertIn('"embeddedRows": 3', html)
        self.assertIn('"sheet": "A"', html)
        self.assertIn('"sheet": "B"', html)
        self.assertIn("Merged 2 sheets: 4 rows", stdout)

    def test_multiple_inputs(self):
        other = self.tmp / "other.csv"
        write_text(other, "SN,Status,Qty\nS3,In Stock,9\nS4,Retired,1\n")
        code, _, err = self.run_main([
            "--input", str(self.book), "--input", str(other), "--sheet", "A", "--output", str(self.out)])
        self.assertEqual(code, 0, err)
        html = self.assert_clean_html()
        self.assertIn('"totalRows": 4', html)
        self.assertIn('"uniqueRows": 4', html)
        self.assertIn('"source": "2 sheets from 2 files"', html)

    def test_per_file_sheet_selection(self):
        other = self.tmp / "other.xlsx"
        write_xlsx(other, [("X", [["SN"], ["S1"]]), ("Y", [["SN"], ["Y1"]])])
        code, _, err = self.run_main([
            "--input", str(self.book), "--input", str(other),
            "--sheet", "B", "--sheet", "1", "--output", str(self.out)])
        self.assertEqual(code, 0, err)
        html = self.assert_clean_html()
        self.assertIn('"sheet": "B"', html)
        self.assertIn('"sheet": "Y"', html)
        self.assertNotIn('"sheet": "A"', html)

    def test_conflict_policies_cli(self):
        for policy, expect_rows, expected_status in (("first", 3, "In Stock"),
                                                     ("last", 3, "In Use"),
                                                     ("skip", 2, None)):
            with self.subTest(policy=policy):
                code, _, err = self.run_main([
                    "--input", str(self.book), "--all-sheets",
                    "--on-conflict", policy, "--output", str(self.out)])
                self.assertEqual(code, 0, err)
                html = self.assert_clean_html()
                self.assertIn('"embeddedRows": %d' % expect_rows, html)
                self.assertIn('"conflictPolicy": "%s"' % policy, html)
                payload = json.loads(base64.b64decode(
                    re.search(r'var DATA_PLAIN = "([^"]+)";', html).group(1)).decode("utf-8"))
                row_s1 = next((r for r in payload["rows"] if r[0] == "S1"), None)
                if expected_status is None:
                    self.assertIsNone(row_s1)
                else:
                    self.assertEqual(row_s1[1], expected_status)

    def test_no_source_column_cli(self):
        code, _, err = self.run_main([
            "--input", str(self.book), "--all-sheets", "--no-source-column", "--output", str(self.out)])
        self.assertEqual(code, 0, err)
        html = self.assert_clean_html()
        self.assertIn('"sourceColumn": null', html)
        payload = json.loads(base64.b64decode(
            re.search(r'var DATA_PLAIN = "([^"]+)";', html).group(1)).decode("utf-8"))
        self.assertNotIn("Source", payload["header"])

    def test_single_input_backward_compatible(self):
        code, _, err = self.run_main(["--input", str(self.book), "--output", str(self.out)])
        self.assertEqual(code, 0, err)
        html = self.assert_clean_html()
        self.assertIn('"merged": false', html)
        self.assertIn('"sourceColumn": null', html)
        self.assertIn('"uniqueRows": 2', html)
        self.assertIn('"source": "book.xlsx"', html)

    def test_map_and_pilot_with_merge(self):
        mapped = self.tmp / "mapped.xlsx"
        write_xlsx(mapped, [
            ("A", [["SN", "Code", "Status"], ["S1", "C1", "In Stock"], ["S2", "C2", "In Repair"]]),
            ("B", [["SN", "Code", "Status"], ["S3", "C3", "In Stock"]]),
        ])
        code, _, err = self.run_main([
            "--input", str(mapped), "--all-sheets", "--map", "status=Code",
            "--pilot", "--pilot-limit", "2", "--output", str(self.out)])
        self.assertEqual(code, 0, err)
        html = self.assert_clean_html()
        self.assertIn('"embeddedRows": 2', html)
        self.assertIn('"uniqueRows": 3', html)
        self.assertIn('"pilot": true', html)
        self.assertIn('"status": 1', html)

    def test_example_all_sheets(self):
        sample = build.HERE / "examples" / "sample_inventory.xlsx"
        code, _, err = self.run_main(["--input", str(sample), "--all-sheets", "--output", str(self.out)])
        self.assertEqual(code, 0, err)
        html = self.assert_clean_html()
        self.assertIn('"totalRows": 160', html)
        self.assertIn('"uniqueRows": 157', html)
        self.assertIn('"embeddedRows": 157', html)
        self.assertIn('"sheet": "WarehouseB"', html)

    def test_invalid_merge_args(self):
        cases = [
            (["--input", str(self.book), "--all-sheets", "--sheet", "A"], "Cannot combine"),
            (["--input", str(self.book), "--input", str(self.book), "--sheet", "A", "--sheet", "0", "--sheet", "1"],
             "Number of --sheet"),
            (["--input", str(self.tmp / "missing.xlsx"), "--all-sheets"], "not found"),
            (["--input", str(self.book), "--all-sheets", "--on-conflict", "bogus"], "invalid choice"),
        ]
        for argv, message in cases:
            with self.subTest(argv=argv):
                code, _, err = self.run_main(argv + ["--output", str(self.out)])
                self.assertEqual(code, 2)
                self.assertIn(message, err)
                self.assertFalse(self.out.exists())


if __name__ == "__main__":
    unittest.main()
