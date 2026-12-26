import importlib.util
import os
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "ReadData" / "collection"))

spec = importlib.util.spec_from_file_location("collection_desktop", ROOT / "desktop-collection" / "app.py")
desktop = importlib.util.module_from_spec(spec)
spec.loader.exec_module(desktop)

from PySide6.QtCore import Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QMessageBox
from openpyxl import Workbook, load_workbook


class DesktopTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.application = QApplication.instance() or QApplication([])

    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        directory = Path(self.temporary.name)
        self.child = directory / "child_links.xlsx"
        self.important = directory / "Important.xlsx"
        self.trash = directory / "Trash.xlsx"
        self.input = directory / "input.txt"
        self.input.write_text("https://example.test/search\n", encoding="utf-8")
        workbook = Workbook()
        workbook.active.append(["Parent Link", "Child Link", "ID", "City"])
        workbook.active.append(["parent", "not-a-url", "123", "Brasov"])
        workbook.save(self.child)
        workbook.close()
        for name, value in (("CHILD_FILE", self.child), ("IMPORTANT_FILE", self.important),
                            ("TRASH_FILE", self.trash), ("INPUT_FILE", self.input)):
            patcher = patch.object(desktop, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)
        self.window = desktop.CollectionWindow()
        self.addCleanup(self.window.close)

    def wait_until(self, predicate):
        deadline = time.monotonic() + 10
        while not predicate() and time.monotonic() < deadline:
            self.application.processEvents()
            time.sleep(0.01)
        self.assertTrue(predicate(), "Operation timed out")
        self.application.processEvents()

    def test_collected_row_moves_with_details(self):
        self.window.load_file(self.child)
        self.wait_until(lambda: self.window.worker is None)
        self.assertIn("City: Brasov", self.window.details.text())
        self.assertTrue(self.window.star_button.isEnabled())
        with patch.object(QMessageBox, "question") as question:
            self.window.star_button.click()
            question.assert_not_called()
        self.wait_until(lambda: self.window.worker is None)
        workbook = load_workbook(self.important, data_only=True)
        try:
            self.assertEqual(list(workbook.active.values)[1], ("parent", "not-a-url", "123", "Brasov"))
        finally:
            workbook.close()
        self.assertEqual(self.window.items, [])
        self.assertFalse(self.window.star_button.isEnabled())

    def test_reload_empty_collected_workbook_clears_previous_items(self):
        self.window.load_file(self.child)
        self.wait_until(lambda: self.window.worker is None)
        self.assertEqual(len(self.window.items), 1)
        workbook = load_workbook(self.child)
        workbook.active.delete_rows(2)
        workbook.save(self.child)
        workbook.close()
        self.window.reload_file()
        self.wait_until(lambda: self.window.worker is None)
        self.assertEqual(self.window.items, [])
        self.assertFalse(self.window.delete_button.isEnabled())
        self.assertFalse(self.window.star_button.isEnabled())

    def test_collection_controls_share_one_scrollable_row(self):
        self.window.show()
        self.window.load_file(self.child)
        self.wait_until(lambda: self.window.worker is None)
        controls = (
            self.window.save_input_button, self.window.extract_button,
            self.window.description_button, self.window.child_button,
            self.window.important_button, self.window.trash_button, self.window.star_button,
            self.window.trash_child_button, self.window.copy_button, self.window.row_input,
            self.window.goto_button,
        )
        for width in (1440, 900):
            with self.subTest(width=width):
                self.window.resize(width, 900)
                self.wait_until(lambda: self.window.width() == width)
                row = self.window.collection_scroll.widget()
                self.assertTrue(all(control.parentWidget() is row for control in controls))
                self.assertEqual(len({control.geometry().center().y() for control in controls}), 1)
                self.assertEqual([control.x() for control in controls],
                                 sorted(control.x() for control in controls))
                if width == 900:
                    self.assertGreater(self.window.collection_scroll.horizontalScrollBar().maximum(), 0)
                    self.window.copy_button.setFocus()
                    QTest.keyClick(self.window.copy_button, Qt.Key.Key_Tab)
                    self.wait_until(lambda: self.window.row_input.hasFocus())
                    QTest.keyClick(self.window.row_input, Qt.Key.Key_Tab)
                    self.wait_until(lambda: self.window.goto_button.hasFocus())
                    viewport = self.window.collection_scroll.viewport()
                    center = self.window.goto_button.mapTo(
                        viewport, self.window.goto_button.rect().center()
                    )
                    self.assertTrue(viewport.rect().contains(center))

    def test_other_app_switch_targets_link_viewer(self):
        app_path = (desktop.VIEWER_DIR / "app.py").resolve()
        python = app_path.parent / ".venv" / "Scripts" / "python.exe"
        with patch("app.QProcess") as process, \
                patch.object(self.window, "close") as close:
            process.startDetached.return_value = (True, 123)
            self.window.other_app_button.click()
            process.startDetached.assert_called_once_with(
                str(python), [str(app_path)], str(app_path.parent)
            )
            close.assert_called_once_with()

    def test_source_editor_toggle_preserves_unsaved_text(self):
        self.window.show()
        self.application.processEvents()
        self.window.input_editor.setPlainText("https://example.test/unsaved")
        self.assertTrue(self.window.input_editor.isVisible())
        self.window.source_toggle.click()
        self.assertFalse(self.window.input_editor.isVisible())
        self.assertTrue(self.window.collection_scroll.isVisible())
        self.window.source_toggle.click()
        self.assertTrue(self.window.input_editor.isVisible())
        self.assertEqual(self.window.input_editor.toPlainText(), "https://example.test/unsaved")

    def test_collapsed_output_retains_process_messages(self):
        self.window.show()
        self.application.processEvents()
        self.window.log_toggle.click()
        self.assertFalse(self.window.log.isVisible())
        (self.child.parent / "output.py").write_text("print('completed output')", encoding="utf-8")
        with patch.object(desktop, "COLLECTION_DIR", self.child.parent):
            self.window.start_steps([("output.py", [])])
            self.wait_until(lambda: self.window.process is None)
        self.assertFalse(self.window.log.isVisible())
        self.window.log_toggle.click()
        self.assertTrue(self.window.log.isVisible())
        self.assertIn("completed output", self.window.log.toPlainText())

    def test_collect_children_starts_parsing_workflow(self):
        with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes), \
             patch.object(self.window, "start_steps") as start:
            self.window.collect_children()
        start.assert_called_once_with(
            [(desktop.PARSING_DIR / "extract_child_links.py", []),
             (desktop.PARSING_DIR / "parse_child_links.py", [])],
            refresh_children=True,
        )

    def test_navigation_and_move_to_trash(self):
        workbook = load_workbook(self.child)
        workbook.active.append(["parent", "another-invalid-url", "456", "Brasov"])
        workbook.save(self.child)
        workbook.close()
        self.window.load_file(self.child)
        self.wait_until(lambda: self.window.worker is None)
        self.window.next_button.click()
        self.assertEqual(self.window.id_field.text(), "456")
        self.window.previous_button.click()
        self.assertEqual(self.window.id_field.text(), "123")
        with patch.object(QMessageBox, "question") as question:
            self.window.trash_child_button.click()
            question.assert_not_called()
        self.wait_until(lambda: self.window.worker is None)
        workbook = load_workbook(self.trash, read_only=True)
        try:
            self.assertEqual(list(workbook.active.values)[1][2], "123")
        finally:
            workbook.close()
        self.assertEqual(self.window.id_field.text(), "456")

    def test_delete_moves_collected_item_to_trash(self):
        self.window.load_file(self.child)
        self.wait_until(lambda: self.window.worker is None)
        self.assertTrue(self.window.delete_button.isEnabled())
        with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.No):
            self.window.delete_button.click()
        self.assertEqual(len(self.window.items), 1)
        self.assertFalse(self.trash.exists())
        with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes):
            self.window.delete_button.click()
        self.wait_until(lambda: self.window.worker is None)
        workbook = load_workbook(self.trash, read_only=True)
        try:
            self.assertEqual(list(workbook.active.values)[1], ("parent", "not-a-url", "123", "Brasov"))
        finally:
            workbook.close()
        self.assertEqual(self.window.items, [])
        self.assertFalse(self.window.delete_button.isEnabled())

    def test_delete_still_moves_important_but_not_other_files(self):
        self.window.load_file(self.child)
        self.wait_until(lambda: self.window.worker is None)
        with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes):
            self.window.move_to_important()
        self.wait_until(lambda: self.window.worker is None)
        self.window.load_file(self.important)
        self.wait_until(lambda: self.window.worker is None)
        self.assertTrue(self.window.delete_button.isEnabled())
        with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes):
            self.window.delete_button.click()
        self.wait_until(lambda: self.window.worker is None)
        self.assertTrue(self.trash.exists())
        self.window.load_file(self.trash)
        self.wait_until(lambda: self.window.worker is None)
        self.assertFalse(self.window.delete_button.isEnabled())

    def test_pipeline_runs_steps_and_reports_failures(self):
        directory = self.child.parent
        (directory / "first.py").write_text("print('first step')", encoding="utf-8")
        (directory / "fail.py").write_text("raise SystemExit(4)", encoding="utf-8")
        (directory / "last.py").write_text("print('should not run')", encoding="utf-8")
        with patch.object(desktop, "COLLECTION_DIR", directory):
            self.window.start_steps([("first.py", []), ("fail.py", []), ("last.py", [])])
            self.wait_until(lambda: self.window.process is None)
        log = self.window.log.toPlainText()
        self.assertIn("first step", log)
        self.assertIn("exit code 4", log)
        self.assertNotIn("should not run", log)

    def test_rejects_invalid_input_without_saving(self):
        self.window.input_editor.setPlainText("file:///C:/test")
        with self.assertRaises(ValueError):
            self.window.source_urls()
        self.assertEqual(self.input.read_text(encoding="utf-8"), "https://example.test/search\n")

    def test_jump_to_row_and_copy_link(self):
        self.window.load_file(self.child)
        self.wait_until(lambda: self.window.worker is None)
        self.window.row_input.setValue(2)
        self.window.go_to_row()
        self.window.copy_link()
        self.assertEqual(self.application.clipboard().text(), "not-a-url")
        self.window.row_input.setValue(3)
        self.window.go_to_row()
        self.assertIn("No link found", self.window.message.text())

    def test_description_extraction_requires_columns(self):
        with patch.object(QMessageBox, "warning") as warning:
            self.window.extract_descriptions()
        warning.assert_called_once()
        self.assertIsNone(self.window.process)


if __name__ == "__main__":
    unittest.main()
