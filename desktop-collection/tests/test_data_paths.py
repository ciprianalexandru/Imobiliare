import importlib.util
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "ReadData" / "collection"))


def load_copy(path, name):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class SharedDataPathTests(unittest.TestCase):
    def test_collection_and_parser_share_data_files(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            collection = root / "ReadData" / "collection"
            collection.mkdir(parents=True)
            parsing = root / "ReadData" / "parsing"
            parsing.mkdir()
            data = root / "Data_files"
            data.mkdir()
            for name in ("extract_child_links.py", "parse_child_links.py", "child_link_parse_template"):
                shutil.copyfile(ROOT / "ReadData" / "parsing" / name, parsing / name)
            (data / "input.txt").write_text("https://example.test/search\n", encoding="utf-8")
            (data / "filter_city.txt").write_text("", encoding="utf-8")
            for name, row_id in (("Important.xlsx", "456"), ("Trash.xlsx", "789")):
                workbook = Workbook()
                workbook.active.append(["ID", "Child Link"])
                workbook.active.append([row_id, "old"])
                workbook.save(data / name)
                workbook.close()
            extract = load_copy(parsing / "extract_child_links.py", "path_test_extract")
            parse = load_copy(parsing / "parse_child_links.py", "path_test_parse")

            class Browser:
                def __init__(self, **kwargs):
                    self.page = type("Page", (), {"url": ""})()

                def __enter__(self):
                    return self

                def __exit__(self, *args):
                    pass

                def _load(self, url):
                    self.page.url = url
                    return True

                def _offer_links(self):
                    return [
                        "https://example.test/casa-de-vanzare-brasov-4-camere-123",
                        "https://example.test/casa-de-vanzare-brasov-4-camere-456",
                        "https://example.test/casa-de-vanzare-brasov-4-camere-789",
                    ]

                def _next_page_url(self):
                    return None

            with patch.object(extract, "ImobiliareScraper", Browser), \
                 patch.object(extract, "ImoradarScraper"):
                self.assertEqual(extract.main(), 0)
            self.assertEqual(parse.main(), 0)
            workbook = load_workbook(data / "child_links.xlsx", read_only=True)
            try:
                self.assertEqual(workbook.active["C2"].value, "123")
                self.assertEqual(workbook.active.max_row, 2)
                self.assertEqual(workbook.active["D2"].value, "casa")
                self.assertEqual(workbook.active["E2"].value, "brasov")
            finally:
                workbook.close()
            self.assertFalse((collection / "input.txt").exists())
            self.assertFalse((root / "ReadData" / "child_links.xlsx").exists())


if __name__ == "__main__":
    unittest.main()
