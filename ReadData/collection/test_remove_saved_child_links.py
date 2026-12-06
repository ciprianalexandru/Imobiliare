import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

import remove_saved_child_links as cleanup


class CleanupTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        directory = Path(self.temporary.name)
        self.child = directory / "child_links.xlsx"
        self.important = directory / "Important.xlsx"
        self.trash = directory / "Trash.xlsx"
        self.write(self.child, [
            ["Child Link", "ID", "City"],
            ["first", "123", "Brasov"],
            ["keep", "456", "Cluj"],
            ["duplicate", 123, "Sibiu"],
            ["trash", " 789 ", "Iasi"],
            ["blank", None, "Bucuresti"],
        ])
        self.write(self.important, [["ID", "Child Link"], [123, "old"]])
        self.write(self.trash, [["Child Link", "ID"], ["old", 789]])

    def write(self, path, rows):
        workbook = Workbook()
        for row in rows:
            workbook.active.append(row)
        workbook.create_sheet("Other").append(["preserve"])
        workbook.save(path)
        workbook.close()

    def values(self, path):
        workbook = load_workbook(path, read_only=True)
        try:
            return list(workbook.worksheets[0].values), workbook["Other"]["A1"].value
        finally:
            workbook.close()

    def test_removes_all_matching_ids_preserving_other_rows_and_workbooks(self):
        original_important = self.important.read_bytes()
        original_trash = self.trash.read_bytes()
        self.assertEqual(cleanup.remove_saved_child_links(self.child, self.important, self.trash), 3)
        rows, other = self.values(self.child)
        self.assertEqual(rows, [
            ("Child Link", "ID", "City"),
            ("keep", "456", "Cluj"),
            ("blank", None, "Bucuresti"),
        ])
        self.assertEqual(other, "preserve")
        self.assertEqual(self.important.read_bytes(), original_important)
        self.assertEqual(self.trash.read_bytes(), original_trash)

    def test_no_matches_does_not_rewrite_file(self):
        self.write(self.important, [["ID"], [999]])
        self.write(self.trash, [["ID"], [998]])
        before = self.child.read_bytes()
        self.assertEqual(cleanup.remove_saved_child_links(self.child, self.important, self.trash), 0)
        self.assertEqual(self.child.read_bytes(), before)

    def test_missing_or_invalid_exclusion_workbook_does_not_modify_source(self):
        before = self.child.read_bytes()
        self.trash.unlink()
        with self.assertRaises(FileNotFoundError):
            cleanup.remove_saved_child_links(self.child, self.important, self.trash)
        self.write(self.trash, [["wrong"], ["123"]])
        with self.assertRaisesRegex(ValueError, "exactly one ID"):
            cleanup.remove_saved_child_links(self.child, self.important, self.trash)
        self.assertEqual(self.child.read_bytes(), before)

    def test_formula_ids_are_not_silently_skipped(self):
        before = self.child.read_bytes()
        self.write(self.important, [["ID"], ["=123"]])
        with self.assertRaisesRegex(ValueError, "ID formula"):
            cleanup.remove_saved_child_links(self.child, self.important, self.trash)
        self.assertEqual(self.child.read_bytes(), before)

    def test_external_change_during_cleanup_prevents_replacement(self):
        before = self.child.read_bytes()
        original = cleanup.load_excluded_ids

        def change_workbook(path):
            ids = original(path)
            if path == self.trash:
                self.write(self.important, [["ID"], ["456"]])
            return ids

        with patch.object(cleanup, "load_excluded_ids", side_effect=change_workbook):
            with self.assertRaisesRegex(ValueError, "changed during cleanup"):
                cleanup.remove_saved_child_links(self.child, self.important, self.trash)
        self.assertEqual(self.child.read_bytes(), before)


if __name__ == "__main__":
    unittest.main()
