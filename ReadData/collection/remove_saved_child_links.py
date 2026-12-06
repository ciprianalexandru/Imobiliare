"""Remove collected rows whose IDs already appear in Important or Trash."""

import os
import sys
import tempfile
from io import BytesIO
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl import load_workbook

import sys
from pathlib import Path

PARSING_DIR = Path(__file__).resolve().parent.parent / "parsing"
if str(PARSING_DIR) not in sys.path:
    sys.path.insert(0, str(PARSING_DIR))

from extract_child_links import WORKBOOK_DIR, load_excluded_ids


def id_column(sheet, path: Path) -> int:
    headers = [cell.value for cell in sheet[1]]
    if headers.count("ID") != 1:
        raise ValueError(f"{path} must contain exactly one ID column.")
    return headers.index("ID") + 1


def check_id_formulas(sheet, column: int, path: Path) -> None:
    if any(row[0].data_type == "f" for row in
           sheet.iter_rows(min_row=2, min_col=column, max_col=column)):
        raise ValueError(f"{path} contains an ID formula; replace it with its value before running.")


def remove_saved_child_links(child_path: Path, important_path: Path, trash_path: Path) -> int:
    paths = (child_path, important_path, trash_path)
    if len({path.resolve() for path in paths}) != len(paths):
        raise ValueError("The collected, Important, and Trash workbooks must be different files.")
    snapshots = {path: path.read_bytes() for path in paths}
    for path in (important_path, trash_path):
        with BytesIO(snapshots[path]) as stream:
            workbook = load_workbook(stream, read_only=True)
            try:
                sheet = workbook.active
                check_id_formulas(sheet, id_column(sheet, path), path)
            finally:
                workbook.close()
    excluded = load_excluded_ids(important_path) | load_excluded_ids(trash_path)

    with BytesIO(snapshots[child_path]) as stream:
        workbook = load_workbook(stream)
        try:
            sheet = workbook.active
            column = id_column(sheet, child_path)
            check_id_formulas(sheet, column, child_path)
            rows = [
                row for row in range(2, sheet.max_row + 1)
                if sheet.cell(row, column).value is not None
                and str(sheet.cell(row, column).value).strip() in excluded
            ]
            if not rows:
                if any(path.read_bytes() != snapshots[path] for path in paths):
                    raise ValueError("A workbook changed during cleanup. Close other apps and retry.")
                return 0
            for row in reversed(rows):
                sheet.delete_rows(row)
            with tempfile.NamedTemporaryFile(
                prefix=".child-links-cleanup-", suffix=".xlsx",
                dir=child_path.parent, delete=False,
            ) as staged:
                staged_path = Path(staged.name)
            try:
                workbook.save(staged_path)
                if any(path.read_bytes() != snapshots[path] for path in paths):
                    raise ValueError("A workbook changed during cleanup. Close other apps and retry.")
                os.replace(staged_path, child_path)
            finally:
                staged_path.unlink(missing_ok=True)
            return len(rows)
        finally:
            workbook.close()


def main() -> int:
    try:
        count = remove_saved_child_links(
            WORKBOOK_DIR / "child_links.xlsx",
            WORKBOOK_DIR / "Important.xlsx",
            WORKBOOK_DIR / "Trash.xlsx",
        )
    except (OSError, ValueError, BadZipFile, ParseError) as error:
        print(f"Cleanup failed: {error}", file=sys.stderr)
        return 1
    print(f"Removed {count} matching row(s) from {WORKBOOK_DIR / 'child_links.xlsx'}.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
