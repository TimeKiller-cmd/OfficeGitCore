import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula

from excel_diff import diff_workbooks


ROOT = Path(__file__).resolve().parents[1]


class ExcelAdapterTests(unittest.TestCase):
    def setUp(self):
        directory = self.enterContext(TemporaryDirectory())
        self.before = Path(directory) / "before.xlsx"
        self.after = Path(directory) / "after.xlsx"

    def save(self, path, sheets, *, states=None):
        with_workbook = Workbook()
        try:
            with_workbook.remove(with_workbook.active)
            for name, rows in sheets.items():
                sheet = with_workbook.create_sheet(name)
                for row in rows:
                    sheet.append(row)
                if states and name in states:
                    sheet.sheet_state = states[name]
            with_workbook.save(path)
        finally:
            with_workbook.close()

    def compare(self, before, after, **options):
        self.save(self.before, {"Data": before})
        self.save(self.after, {"Data": after})
        return diff_workbooks(self.before, self.after, **options)["changes"]

    def test_insert_and_delete_do_not_cascade(self):
        earlier = [("ID", "Name"), (1, "A"), (3, "C"), (4, "D")]
        later = [*earlier[:2], (2, "B"), *earlier[2:]]
        for before, after, kind, side in ((earlier, later, "row_added", "after"),
                                           (later, earlier, "row_deleted", "before")):
            with self.subTest(kind=kind):
                changes = self.compare(before, after)
                self.assertEqual([change["type"] for change in changes], [kind])
                self.assertEqual(changes[0][side], 3)

    def test_columns_move_without_cell_changes(self):
        changes = self.compare(
            [("ID", "Name", "Code"), (1, "A", "X"), (2, "B", "X")],
            [("Code", "ID", "Name"), ("X", 2, "B"), ("X", 1, "A")])
        self.assertEqual({(item["type"], item["before"], item["after"]) for item in changes},
                         {("column_moved", "A1", "B1"), ("column_moved", "B1", "C1"),
                          ("column_moved", "C1", "A1")})

    def test_change_coordinates_after_row_and_column_moves(self):
        changes = self.compare(
            [("ID", "Name"), (1, "A"), (2, "B")],
            [("Name", "ID"), ("B", 2), ("Updated", 1)])
        self.assertEqual([item["type"] for item in changes],
                         ["column_moved", "column_moved", "value_change"])
        change = changes[-1]
        self.assertEqual((change["before_cell"], change["after_cell"]), ("B2", "A3"))
        self.assertEqual((change["before"], change["after"]), ("A", "Updated"))

    def test_duplicate_keys_require_review(self):
        for options in ({}, {"key_columns": ["ID"]}):
            with self.subTest(options=options):
                changes = self.compare(
                    [("ID", "Name"), (1, "A"), (2, "B")],
                    [("ID", "Name"), (1, "A"), (1, "C"), (2, "B")], **options)
                self.assertEqual([item["type"] for item in changes], ["duplicate_key_warning"])
                self.assertEqual(changes[0]["rows"], [2, 3])
                self.assertEqual(changes[0]["side"], "after")

    def test_formula_and_value_are_separate(self):
        changes = self.compare(
            [("ID", "Formula", "Value", "Conversion"), (1, "=1+1", 7, "=2")],
            [("ID", "Formula", "Value", "Conversion"), (1, "=3-1", 8, 2)])
        self.assertEqual([(item["type"], item["before_cell"], item["after_cell"],
                           item["before"], item["after"]) for item in changes],
                         [("formula_change", "B2", "B2", "=1+1", "=3-1"),
                          ("value_change", "C2", "C2", 7, 8),
                          ("formula_change", "D2", "D2", "=2", 2)])
        self.assertTrue(all(item["confidence"] and item["evidence"] for item in changes))

    def test_added_and_deleted_sheets(self):
        self.save(self.before, {"Common": [("ID",), (1,)], "Old": [("A",)]})
        self.save(self.after, {"Common": [("ID",), (1,)], "New": [("B",)]})
        changes = diff_workbooks(self.before, self.after)["changes"]
        self.assertEqual([(item["type"], item["sheet"]) for item in changes],
                         [("sheet_deleted", "Old"), ("sheet_added", "New")])

    def test_formula_header_is_compared_even_when_data_key_is_ambiguous(self):
        for earlier, later in (("=1+1", "=3-1"), ("=1+1", "Total"),
                               (None, "=1+1"), ("=1+1", None)):
            with self.subTest(earlier=earlier, later=later):
                changes = self.compare(
                    [("ID", earlier), (1, 5), (1, 6)],
                    [("ID", later), (1, 5), (1, 6)])
                formulas = [item for item in changes if item["type"] == "formula_change"]
                self.assertEqual([(item["before_cell"], item["after_cell"],
                                   item["before"], item["after"]) for item in formulas],
                                 [("B1", "B1", earlier, later)])
                self.assertTrue(any(item["type"] == "duplicate_key_warning" for item in changes))

    def test_array_formula_range_change_and_identical_formula(self):
        def rows(ref):
            return [("ID", "Array"), (1, ArrayFormula(ref=ref, text="=ROW()"))]

        self.assertEqual(self.compare(rows("B2:B3"), rows("B2:B3")), [])
        changes = self.compare(rows("B2:B3"), rows("B2:B4"))
        self.assertEqual([item["type"] for item in changes], ["formula_change"])
        self.assertEqual(changes[0]["before"]["ref"], "B2:B3")
        self.assertEqual(changes[0]["after"]["ref"], "B2:B4")

    def test_sheet_reorder_and_visibility_change(self):
        rows = [("ID",), (1,)]
        self.save(self.before, {"First": rows, "Second": rows})
        self.save(self.after, {"Second": rows, "First": rows}, states={"First": "veryHidden"})
        changes = diff_workbooks(self.before, self.after)["changes"]
        by_type = {item["type"]: item for item in changes}
        self.assertEqual(len(changes), 2)
        self.assertEqual((by_type["sheet_order_change"]["before"],
                          by_type["sheet_order_change"]["after"]),
                         (["First", "Second"], ["Second", "First"]))
        state = by_type["sheet_visibility_change"]
        self.assertEqual((state["sheet"], state["before"], state["after"]),
                         ("First", "visible", "veryHidden"))

    def test_new_sheet_does_not_cause_order_change_and_limits_are_reported(self):
        rows = [("ID",), (1,)]
        self.save(self.before, {"First": rows, "Second": rows})
        self.save(self.after, {"New": rows, "First": rows, "Second": rows})
        result = diff_workbooks(self.before, self.after)
        self.assertEqual([item["type"] for item in result["changes"]], ["sheet_added"])
        self.assertTrue({"formula_cache", "merged_cells", "defined_names", "tables", "row_order"}
                        <= set(result["unsupported"]))

    def test_merged_cell_structure_is_explicitly_unsupported(self):
        book = Workbook()
        try:
            book.active["A1"] = "Merged"
            book.save(self.before)
            book.active.merge_cells("A1:B1")
            book.save(self.after)
        finally:
            book.close()
        result = diff_workbooks(self.before, self.after)
        self.assertEqual(result["changes"], [])
        self.assertIn("merged_cells", result["unsupported"])

    def test_formula_cache_only_change_is_explicitly_unsupported(self):
        self.save(self.before, {"Data": [("Value",), ("=1+1",)]})
        with ZipFile(self.before) as source, ZipFile(self.after, "w") as target:
            for name in source.namelist():
                data = source.read(name)
                if name == "xl/worksheets/sheet1.xml":
                    formula = b"<f>1+1</f><v></v>"
                    self.assertIn(formula, data)
                    data = data.replace(formula, b"<f>1+1</f><v>2</v>", 1)
                target.writestr(name, data)
        result = diff_workbooks(self.before, self.after)
        self.assertEqual(result["changes"], [])
        self.assertIn("formula_cache", result["unsupported"])

    def test_cli_explicit_key_and_inputs_unchanged(self):
        self.save(self.before, {"Data": [("Group", "ID"), ("X", 1), ("X", 3)]})
        self.save(self.after, {"Data": [("Group", "ID"), ("X", 1), ("X", 2), ("X", 3)]})
        original = [path.read_bytes() for path in (self.before, self.after)]
        for selector in ("ID", "B"):
            with self.subTest(selector=selector):
                result = subprocess.run(
                    [sys.executable, "-B", "-W", "error", str(ROOT / "excel_diff.py"),
                     str(self.before), str(self.after), "--key", selector, "--json"],
                    capture_output=True, text=True, check=True)
                self.assertEqual(result.stderr, "")
                changes = json.loads(result.stdout)["changes"]
                self.assertEqual([item["type"] for item in changes], ["row_added"])
                self.assertEqual(changes[0]["evidence"], "explicit_key")
        self.assertEqual([path.read_bytes() for path in (self.before, self.after)], original)
