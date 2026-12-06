import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
import extract_child_links as collection


class FakeBrowser:
    def __init__(self, pages):
        self.pages = pages
        self.visited = []
        self.delay_seconds = 0
        self.page = self
        self.url = ""

    def _load(self, url):
        self.visited.append(url)
        self.url = url
        return self.pages.get(url) is not None

    def content(self):
        return self.pages[self.url]


def row(link, identifier):
    return {"parent": "https://example.test/search", "child": link, "id": identifier}


class CityFilterTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.directory = Path(self.temporary.name)
        self.output = self.directory / "child_links.xlsx"
        self.trash = self.directory / "Trash.xlsx"
        patcher = patch.object(collection, "WORKBOOK_DIR", self.directory)
        patcher.start()
        self.addCleanup(patcher.stop)

    def write_trash(self):
        workbook = Workbook()
        workbook.active.append(["Child Link", "ID", "Other"])
        workbook.active.append(["old", "999", "preserved"])
        workbook.save(self.trash)
        workbook.close()

    def write_collected(self):
        workbook = Workbook()
        workbook.active.append(["Parent Link", "Child Link", "ID"])
        workbook.active.append(["parent", "https://example.test/old-55", "55"])
        workbook.save(self.output)
        workbook.close()

    def read_rows(self, path):
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            return list(workbook.active.values)
        finally:
            workbook.close()

    def test_filter_urls_then_save_to_trash(self):
        self.write_trash()
        terms_file = self.directory / "filter_city.txt"
        terms_file.write_text("Rasnov\nGhimbav\n", encoding="utf-8")
        terms = collection.load_filter_terms(terms_file)
        url_match = row("https://example.test/R%C3%A2%C8%99nov-1", "1")
        description_match = row("https://example.test/home-2", "2")
        keep = row("https://example.test/home-3", "3")
        existing = row("https://example.test/home-999", "999")
        kept, rejected = collection.filter_child_links(
            [url_match, description_match, keep, existing], terms, {"999"}
        )
        self.assertEqual(kept, [description_match, keep])
        self.assertEqual(rejected, [url_match])
        self.assertEqual(collection.save_child_links_to_excel(kept, self.output, rejected), 2)
        self.assertEqual(self.read_rows(self.output)[1][:3],
                         (description_match["parent"], description_match["child"], "2"))
        trash_rows = self.read_rows(self.trash)
        self.assertEqual(trash_rows[1], ("old", "999", "preserved", None))
        self.assertEqual([r[1] for r in trash_rows[2:]], ["1"])
        self.assertEqual(trash_rows[2][3], url_match["parent"])

    def test_duplicate_id_with_matching_alias_goes_to_trash_once(self):
        first = row("https://example.test/other-1", "1")
        matching = row("https://example.test/ghimbav-1", "1")
        kept, rejected = collection.filter_child_links(
            [first, matching], ["ghimbav"], set()
        )
        self.assertEqual(kept, [])
        self.assertEqual(rejected, [matching])

    def test_collection_does_not_open_child_pages(self):
        self.write_trash()
        input_file = self.directory / "input.txt"
        input_file.write_text("https://example.test/search", encoding="utf-8")
        filter_file = self.directory / "filter_city.txt"
        filter_file.write_text("Ghimbav\n", encoding="utf-8")
        matched_url = "https://example.test/ghimbav-1"
        matched_description = "https://example.test/home-2"
        kept_url = "https://example.test/home-3"
        pages = {
            "https://example.test/search": "search",
            matched_description: '<div data-cy="listing-description-section"><p>Ghimbav</p></div>',
            kept_url: '<div data-cy="listing-description-section"><p>Brasov</p></div>',
        }

        visited = []

        class Browser(FakeBrowser):
            def __init__(self, **kwargs):
                super().__init__(pages)
                self.visited = visited

            def __enter__(self):
                return self

            def __exit__(self, *args):
                pass

            def _offer_links(self):
                return [matched_url, matched_description, kept_url]

            def _next_page_url(self):
                return None

        with patch.object(collection, "INPUT_FILE", input_file), \
             patch.object(collection, "OUTPUT_FILE", self.output), \
             patch.object(collection, "FILTER_FILE", filter_file), \
             patch.object(collection, "ImobiliareScraper", Browser), \
             patch.object(collection, "ImoradarScraper"):
            self.assertEqual(collection.main(), 0)
            self.assertEqual([r[2] for r in self.read_rows(self.output)[1:]], ["2", "3"])
            self.assertEqual([r[1] for r in self.read_rows(self.trash)[1:]], ["999", "1"])
            self.assertEqual(visited, ["https://example.test/search"])

    def test_empty_filter_keeps_first_alias(self):
        first = row("https://example.test/other-1", "1")
        second = row("https://example.test/ghimbav-1", "1")
        kept, rejected = collection.filter_child_links([first, second], [], set())
        self.assertEqual(kept, [first])
        self.assertEqual(rejected, [])

    def test_collection_skips_ids_in_all_three_workbooks_before_filtering(self):
        self.write_trash()
        self.write_collected()
        important = Workbook()
        important.active.append(["ID", "Child Link"])
        important.active.append([88, "saved"])
        important.save(self.directory / "Important.xlsx")
        important.close()
        input_file = self.directory / "input.txt"
        input_file.write_text("https://example.test/search", encoding="utf-8")
        filter_file = self.directory / "filter_city.txt"
        filter_file.write_text("Ghimbav\n", encoding="utf-8")

        class Browser(FakeBrowser):
            def __init__(self, **kwargs):
                super().__init__({"https://example.test/search": "search"})

            def __enter__(self):
                return self

            def __exit__(self, *args):
                pass

            def _offer_links(self):
                return ["https://example.test/ghimbav-55", "https://example.test/home-88",
                        "https://example.test/home-999", "https://example.test/home-2"]

            def _next_page_url(self):
                return None

        with patch.object(collection, "INPUT_FILE", input_file), \
             patch.object(collection, "OUTPUT_FILE", self.output), \
             patch.object(collection, "FILTER_FILE", filter_file), \
             patch.object(collection, "ImobiliareScraper", Browser), \
             patch.object(collection, "ImoradarScraper"):
            self.assertEqual(collection.main(), 0)
        self.assertEqual([r[2] for r in self.read_rows(self.output)[1:]], ["55", "2"])
        self.assertEqual([r[1] for r in self.read_rows(self.trash)[1:]], ["999"])

    def test_missing_filter_file_stops_before_opening_browser(self):
        self.write_trash()
        original_trash = self.trash.read_bytes()
        self.write_collected()
        original_output = self.output.read_bytes()
        input_file = self.directory / "input.txt"
        input_file.write_text("https://example.test/search", encoding="utf-8")
        with patch.object(collection, "INPUT_FILE", input_file), \
             patch.object(collection, "OUTPUT_FILE", self.output), \
             patch.object(collection, "FILTER_FILE", self.directory / "missing.txt"), \
             patch.object(collection, "ImobiliareScraper") as browser:
            with self.assertRaises(FileNotFoundError):
                collection.main()
            browser.assert_not_called()
        self.assertEqual(self.output.read_bytes(), original_output)
        self.assertEqual(self.trash.read_bytes(), original_trash)

    def test_failed_output_replacement_restores_trash(self):
        self.write_trash()
        original_trash = self.trash.read_bytes()
        self.write_collected()
        original_output = self.output.read_bytes()
        replace = os.replace

        def fail_child(source, destination):
            if Path(destination) == self.output:
                raise PermissionError("locked")
            return replace(source, destination)

        with patch.object(collection.os, "replace", side_effect=fail_child):
            with self.assertRaisesRegex(RuntimeError, "original workbooks were preserved"):
                collection.save_child_links_to_excel([], self.output, [row("https://example.test/x", "1")])
        self.assertEqual(self.output.read_bytes(), original_output)
        self.assertEqual(self.trash.read_bytes(), original_trash)

    def test_changed_filter_file_aborts_commit(self):
        self.write_trash()
        original_trash = self.trash.read_bytes()
        self.write_collected()
        original_output = self.output.read_bytes()
        path = self.directory / "filter_city.txt"
        path.write_text("old", encoding="utf-8")
        snapshots = {p: collection.file_snapshot(p) for p in
                     (self.output, self.trash, self.directory / "Important.xlsx", path)}
        path.write_text("new", encoding="utf-8")
        with self.assertRaisesRegex(RuntimeError, "changed during collection"):
            collection.save_child_links_to_excel([], self.output, [row("https://example.test/x", "1")],
                                                  snapshots)
        self.assertEqual(self.output.read_bytes(), original_output)
        self.assertEqual(self.trash.read_bytes(), original_trash)


if __name__ == "__main__":
    unittest.main()
