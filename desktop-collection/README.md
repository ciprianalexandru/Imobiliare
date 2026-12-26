# desktop-collection

Windows Python desktop application combining collection and property review.
It uses the existing scripts and desktop browser in this
repository; keep their folders alongside this one.

## Setup

Requires Python 3.10+ and Microsoft Edge. From the repository root:

```powershell
py -3 -m venv desktop-collection\.venv
desktop-collection\.venv\Scripts\python.exe -m pip install -r desktop-collection\requirements.txt
desktop-collection\.venv\Scripts\python.exe desktop-collection\app.py
```

Alternatively, run `.\property_viewer.ps1` from the repository root to start the
collection app. Use **Open Link Viewer** to switch to the standalone viewer.

## Use

- Edit source URLs and use **Save URLs** to persist them in
  `Data_files\input.txt`. **Collect child links** also saves them,
  then extracts listing links from Imobiliare and Imoradar result pages and runs
  slug parsing. After confirmation it adds new IDs to
  `Data_files\child_links.xlsx`, skipping IDs already in that file,
  `Data_files\Important.xlsx` or `Data_files\Trash.xlsx`. Existing rows and
  their details are preserved. A failed search-result page load stops extraction
  before updating the workbook. Collection may take a long time.
- Collection reads one substring per line from `Data_files\filter_city.txt`
  (blank lines and `#` comments are ignored). Matching is case-insensitive,
  ignores accents, and checks decoded child URLs only. New
  matches are saved to Trash instead of the collected workbook; existing
  Important and Trash IDs are left alone. An empty filter file disables the
  filter; a missing file is an error. Listing pages and descriptions are not
  opened for this filter.
  If another link for the same ID matches the filter, that ID goes to Trash.
  Close Excel and other property apps before collecting.
  The two workbook replacements cannot be atomic across a crash; if interrupted,
  inspect Trash and the collected workbook before retrying.
- Use the **Source URLs** toggle to collapse or expand the URL editor without
  discarding edits.
- **Extract descriptions** runs the existing optional description extractor on
  the collected workbook. It requires an existing `Description` column and the
  Playwright Chromium browser. Install that browser with:

  ```powershell
  desktop-collection\.venv\Scripts\python.exe -m playwright install chromium
  ```

  The extractor skips imobiliare.ro, and may write error or CAPTCHA messages
  where extraction fails.
- Browse collected, Important, or Trash workbooks; navigate and inspect links in
  the embedded browser, copy links, or jump to a spreadsheet row. The existing
  viewer also supports opening other files. **Open Link Viewer** switches to the
  standalone link viewer and closes the collection app after it starts. Both apps
  need their setup virtual environments for switching.
  Collection and property controls share one row; scroll horizontally when the
  window is too narrow to show them all.
  **Important** and **Trash** move a collected item immediately, without a
  confirmation popup. **Delete** asks for confirmation before moving the selected
  collected or Important item to Trash. Moves preserve the entire row by matching
  headers.
- Close workbooks in Excel before collection or moves. Wait for operations to
  finish before closing the app. Do not run other collection/viewer instances or
  edit the same workbooks concurrently. Moves stage both files, but a crash
  between writes can leave a copy in both: inspect both before retrying. A stale
  `.desktop-link-viewer.move.lock` must only be removed after checking the files.
- The **Collection output** toggle collapses or expands the log without
  discarding its messages. The log displays errors and scraper output.
  Third-party websites may block automated or embedded browsers. The system
  browser button is available for viewing, not for automated scraping.

The app and collection communicate with third-party websites when explicitly
requested. See `desktop-link-viewer\README.md` for browser
safety and limitations, and `ReadData\SETUP_INSTRUCTIONS.md` for collection.

Run the isolated tests from the repository root:

```powershell
desktop-collection\.venv\Scripts\python.exe -m unittest discover -s desktop-collection\tests -v
```
