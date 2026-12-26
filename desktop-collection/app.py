"""Desktop collection and property management using the existing workflows."""

import codecs
import sys
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

ROOT = Path(__file__).resolve().parent.parent
VIEWER_DIR = ROOT / "desktop-link-viewer"
COLLECTION_DIR = ROOT / "ReadData" / "collection"
PARSING_DIR = ROOT / "ReadData" / "parsing"
sys.path.insert(0, str(VIEWER_DIR))

from PySide6.QtCore import QProcess, QTimer, Qt, QUrl
from PySide6.QtWidgets import (
    QApplication, QFrame, QHBoxLayout, QLabel, QMessageBox, QPlainTextEdit, QScrollArea,
    QSpinBox, QToolButton, QVBoxLayout, QWidget,
)
from defusedxml.common import DefusedXmlException
from openpyxl import load_workbook

from app import LinkViewer, SpreadsheetLoader, TrashMover
from link_data import load_items, validated_url

CHILD_FILE = ROOT / "Data_files" / "child_links.xlsx"
INPUT_FILE = ROOT / "Data_files" / "input.txt"
IMPORTANT_FILE = ROOT / "Data_files" / "Important.xlsx"
TRASH_FILE = ROOT / "Data_files" / "Trash.xlsx"


class CollectedLoader(SpreadsheetLoader):
    def run(self):
        try:
            self.loaded.emit(load_items(self.path, allow_empty=True))
        except ValueError as error:
            self.failed.emit(str(error))


class CollectionWindow(LinkViewer):
    def __init__(self):
        self.process = None
        self.steps = []
        super().__init__(
            important_path=IMPORTANT_FILE, trash_path=TRASH_FILE,
            other_app_path=VIEWER_DIR / "app.py", other_app_name="Link Viewer",
        )
        self.setWindowTitle("desktop-collection")
        self.delete_button.setToolTip("Move the selected collected or Important row to Trash.xlsx")

        panel = QWidget()
        panel_layout = QVBoxLayout(panel)
        panel_layout.setContentsMargins(0, 0, 0, 0)
        self.source_toggle = QToolButton()
        self.source_toggle.setText("Source URLs (one per line; # starts a comment)")
        self.source_toggle.setAccessibleName("Show or hide source URLs")
        self.source_toggle.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self.source_toggle.setArrowType(Qt.ArrowType.DownArrow)
        self.source_toggle.setCheckable(True)
        self.source_toggle.setChecked(True)
        self.source_toggle.setToolTip("Collapse source URLs")
        panel_layout.addWidget(self.source_toggle, alignment=Qt.AlignmentFlag.AlignLeft)
        self.input_editor = QPlainTextEdit()
        self.input_editor.setAccessibleName("Source URLs")
        self.input_editor.setMaximumHeight(110)
        try:
            self.input_editor.setPlainText(INPUT_FILE.read_text(encoding="utf-8-sig"))
        except OSError as error:
            self.show_message(f"Could not read {INPUT_FILE}: {error}")
        panel_layout.addWidget(self.input_editor)
        self.source_toggle.toggled.connect(self.set_source_expanded)
        controls_row = QWidget()
        controls = QHBoxLayout(controls_row)
        controls.setContentsMargins(0, 0, 0, 0)
        self.save_input_button = self.button("Save URLs", self.save_input)
        self.extract_button = self.button("Collect child links", self.collect_children)
        self.description_button = self.button("Extract descriptions", self.extract_descriptions)
        self.child_button = self.button("Browse collected", lambda: self.load_file(CHILD_FILE))
        self.important_button = self.button("Browse Important", lambda: self.load_file(IMPORTANT_FILE))
        self.trash_button = self.button("Browse Trash", lambda: self.load_file(TRASH_FILE))
        self.star_button = self.button("Important", self.move_to_important)
        self.trash_child_button = self.button("Trash", self.move_child_to_trash)
        self.copy_button = self.button("Copy link", self.copy_link)
        self.row_input = QSpinBox()
        self.row_input.setRange(1, 2147483647)
        self.row_input.setAccessibleName("Spreadsheet row")
        self.goto_button = self.button("Go to row", self.go_to_row)
        for button in (self.save_input_button, self.extract_button, self.description_button, self.child_button,
                       self.important_button, self.trash_button, self.star_button,
                       self.trash_child_button, self.copy_button):
            controls.addWidget(button)
        controls.addWidget(self.row_input)
        controls.addWidget(self.goto_button)
        controls.addStretch()
        self.collection_scroll = QScrollArea()
        self.collection_scroll.setAccessibleName("Collection and property controls")
        self.collection_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.collection_scroll.setWidgetResizable(True)
        self.collection_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.collection_scroll.setWidget(controls_row)
        self.collection_scroll.setFixedHeight(
            controls_row.sizeHint().height()
            + self.collection_scroll.horizontalScrollBar().sizeHint().height()
        )
        panel_layout.addWidget(self.collection_scroll)
        self.log_toggle = QToolButton()
        self.log_toggle.setText("Collection output")
        self.log_toggle.setAccessibleName("Show or hide collection output")
        self.log_toggle.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self.log_toggle.setArrowType(Qt.ArrowType.DownArrow)
        self.log_toggle.setCheckable(True)
        self.log_toggle.setChecked(True)
        self.log_toggle.setToolTip("Collapse collection output")
        panel_layout.addWidget(self.log_toggle, alignment=Qt.AlignmentFlag.AlignLeft)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setAccessibleName("Collection output")
        self.log.setMaximumHeight(120)
        panel_layout.addWidget(self.log)
        self.log_toggle.toggled.connect(self.set_log_expanded)
        self.centralWidget().layout().insertWidget(0, panel)
        self.details = QLabel()
        self.details.setTextFormat(Qt.TextFormat.PlainText)
        self.details.setWordWrap(True)
        self.details.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.centralWidget().layout().insertWidget(4, self.details)
        self.update_controls()

    def set_source_expanded(self, expanded):
        self.input_editor.setVisible(expanded)
        self.source_toggle.setArrowType(Qt.ArrowType.DownArrow if expanded else Qt.ArrowType.RightArrow)
        self.source_toggle.setToolTip("Collapse source URLs" if expanded else "Expand source URLs")

    def set_log_expanded(self, expanded):
        self.log.setVisible(expanded)
        self.log_toggle.setArrowType(Qt.ArrowType.DownArrow if expanded else Qt.ArrowType.RightArrow)
        self.log_toggle.setToolTip("Collapse collection output" if expanded else "Expand collection output")

    def load_file(self, path):
        if path.resolve() != CHILD_FILE.resolve():
            return super().load_file(path)
        if self.worker is not None:
            return
        self.worker = CollectedLoader(path, self)
        self.worker.loaded.connect(self.file_loaded)
        self.worker.failed.connect(self.show_message)
        self.worker.finished.connect(self.file_load_finished)
        self.show_message(f"Loading {path.name}...")
        self.update_controls()
        self.worker.start()

    def file_loaded(self, items):
        super().file_loaded(items)
        if not items:
            self.show_message("No collected items found.")

    def save_input(self):
        try:
            INPUT_FILE.write_text(self.input_editor.toPlainText(), encoding="utf-8")
        except OSError as error:
            QMessageBox.critical(self, "Cannot save URLs", str(error))
            return False
        self.show_message(f"Saved source URLs to {INPUT_FILE}")
        return True

    def source_urls(self):
        urls = []
        for line in self.input_editor.toPlainText().splitlines():
            value = line.strip()
            if value and not value.startswith("#"):
                urls.append(validated_url(value))
        if not urls:
            raise ValueError("Enter at least one source URL.")
        return urls

    def collect_children(self):
        try:
            self.source_urls()
        except ValueError as error:
            QMessageBox.warning(self, "Invalid source URLs", str(error))
            return
        if QMessageBox.question(
            self, "Update collected workbook?",
            f"This will save the URLs and add new links to {CHILD_FILE}. Close it in Excel first. Continue?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        ) != QMessageBox.StandardButton.Yes:
            return
        if self.save_input():
            self.start_steps([(PARSING_DIR / "extract_child_links.py", []),
                              (PARSING_DIR / "parse_child_links.py", [])],
                             refresh_children=True)

    def extract_descriptions(self):
        try:
            workbook = load_workbook(CHILD_FILE, read_only=True, data_only=True)
            try:
                headers = next(workbook.worksheets[0].iter_rows(max_row=1, values_only=True))
            finally:
                workbook.close()
            if "Description" not in headers or "Child Link" not in headers:
                raise ValueError("The collected workbook needs Child Link and Description columns.")
        except (OSError, ValueError, IndexError, StopIteration, BadZipFile, ParseError,
                DefusedXmlException) as error:
            QMessageBox.warning(self, "Cannot extract descriptions", str(error))
            return
        if QMessageBox.question(
            self, "Update descriptions?",
            "This updates the collected workbook. Close it in Excel first. "
            "The existing extractor skips imobiliare.ro and may take a long time. Continue?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        ) == QMessageBox.StandardButton.Yes:
            self.start_steps([("extract_descriptions_v2.py", [])], refresh_children=True)

    def copy_link(self):
        if self.items:
            QApplication.clipboard().setText(self.items[self.index].link)
            self.show_message("Item link copied.")

    def refresh_page(self):
        if self.current_url is not None:
            self.browser.load(QUrl(self.current_url))

    def go_to_row(self):
        row = self.row_input.value()
        for index, item in enumerate(self.items):
            if item.row_number == row:
                self.index = index
                self.show_item()
                return
        self.show_message(f"No link found at spreadsheet row {row}.")

    def start_steps(self, steps, refresh_children=False):
        if self.process is not None or self.worker is not None:
            return
        self.steps = list(steps)
        self.refresh_children = refresh_children
        self.log.clear()
        self.process = QProcess(self)
        self.decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
        self.process.setProcessChannelMode(QProcess.ProcessChannelMode.MergedChannels)
        self.process.readyReadStandardOutput.connect(self.read_output)
        self.process.finished.connect(self.step_finished)
        self.process.errorOccurred.connect(self.process_error)
        self.update_controls()
        self.start_next_step()

    def start_next_step(self):
        script, arguments = self.steps.pop(0)
        script_path = Path(script)
        if not script_path.is_absolute():
            script_path = COLLECTION_DIR / script_path
        self.log.appendPlainText(f"Starting {script_path.name}...")
        self.process.setWorkingDirectory(str(script_path.parent))
        self.process.start(sys.executable, ["-u", "-X", "utf8", str(script_path), *arguments])

    def read_output(self):
        text = self.decoder.decode(bytes(self.process.readAllStandardOutput()))
        self.log.moveCursor(self.log.textCursor().MoveOperation.End)
        self.log.insertPlainText(text)

    def process_error(self, error):
        if error == QProcess.ProcessError.FailedToStart:
            self.finish_process(f"Could not start collection: {self.process.errorString()}")

    def step_finished(self, exit_code, exit_status):
        self.read_output()
        tail = self.decoder.decode(b"", final=True)
        if tail:
            self.log.insertPlainText(tail)
        if exit_status != QProcess.ExitStatus.NormalExit or exit_code != 0:
            self.finish_process(f"Collection failed (exit code {exit_code}); see output above.")
        elif self.steps:
            self.decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
            self.start_next_step()
        else:
            refresh = self.refresh_children
            self.finish_process("Collection finished.")
            if refresh:
                self.load_file(CHILD_FILE)

    def finish_process(self, message):
        self.log.appendPlainText(message)
        self.process.deleteLater()
        self.process = None
        self.steps = []
        self.show_message(message)
        self.update_controls()

    def move_to_important(self):
        self.move_child(IMPORTANT_FILE)

    def move_child_to_trash(self):
        self.move_child(TRASH_FILE)

    def delete_item(self):
        if self.file_path is not None and self.file_path.resolve() == CHILD_FILE.resolve():
            self.move_child(TRASH_FILE, confirm=True)
        else:
            super().delete_item()

    def move_child(self, destination, *, confirm=False):
        if (self.process is not None or self.worker is not None or not self.items
                or self.file_path is None or self.file_path.resolve() != CHILD_FILE.resolve()):
            return
        if confirm and QMessageBox.question(
            self, "Move property?",
            f"Move the selected row to {destination.name}? Close both workbooks in Excel first.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        ) != QMessageBox.StandardButton.Yes:
            return
        self.worker = TrashMover(self.file_path, destination, self.items[self.index], self)
        self.worker.loaded.connect(lambda items: self.move_finished(items, destination))
        self.worker.failed.connect(self.show_message)
        self.worker.finished.connect(self.file_load_finished)
        self.show_message(f"Moving to {destination.name}...")
        self.update_controls()
        self.worker.start()

    def move_finished(self, items, destination):
        self.item_deleted(items)
        self.show_message(f"Moved the item to {destination.name}.")

    def show_item(self):
        super().show_item()
        if not hasattr(self, "details"):
            return
        self.details.clear()
        if not self.items or not self.file_path or self.file_path.suffix.lower() != ".xlsx":
            return
        try:
            workbook = load_workbook(self.file_path, read_only=True, data_only=True)
            try:
                sheet = workbook.worksheets[0]
                headers = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))
                row = next(sheet.iter_rows(min_row=self.items[self.index].row_number,
                                           max_row=self.items[self.index].row_number,
                                           values_only=True))
                fields = dict(zip(headers, row))
                text = " | ".join(f"{key}: {fields[key]}" for key in
                                  ("Property Type", "City", "Region", "Rooms", "Description")
                                  if fields.get(key) is not None)
                self.details.setText(text)
            finally:
                workbook.close()
        except (OSError, ValueError, IndexError, StopIteration, BadZipFile, ParseError,
                DefusedXmlException) as error:
            self.show_message(f"Could not read property details: {error}")

    def update_controls(self):
        super().update_controls()
        if not hasattr(self, "star_button"):
            return
        busy = self.process is not None or self.worker is not None
        self.other_app_button.setEnabled(not busy)
        is_child = self.file_path is not None and self.file_path.resolve() == CHILD_FILE.resolve()
        for button in (self.save_input_button, self.extract_button, self.description_button, self.child_button,
                       self.important_button, self.trash_button):
            button.setEnabled(not busy)
        self.input_editor.setEnabled(not busy)
        self.star_button.setEnabled(not busy and is_child and bool(self.items))
        self.trash_child_button.setEnabled(not busy and is_child and bool(self.items))
        if is_child:
            self.delete_button.setEnabled(not busy and bool(self.items))
        self.copy_button.setEnabled(bool(self.items))
        self.goto_button.setEnabled(not busy and bool(self.items))
        self.row_input.setEnabled(not busy and bool(self.items))
        if self.process is not None:
            for button in (self.open_button, self.config_button, self.reload_file_button,
                           self.delete_button):
                button.setEnabled(False)

    def closeEvent(self, event):
        if self.process is not None:
            self.show_message("Wait for collection to finish before closing.")
            event.ignore()
            return
        super().closeEvent(event)


def main():
    application = QApplication(sys.argv)
    application.setApplicationName("desktop-collection")
    window = CollectionWindow()
    window.show()
    QTimer.singleShot(0, lambda: window.load_file(CHILD_FILE))
    return application.exec()


if __name__ == "__main__":
    sys.exit(main())
