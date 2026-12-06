# Property collection and desktop viewer

Run commands from the project root.

## Setup

The parsing workflow requires Python 3, Microsoft Edge and the dependencies in
`ReadData\requirements.txt`. Set up both desktop environments using the
instructions in `desktop-collection\README.md` and `desktop-link-viewer\README.md`.

## Collect and parse listings

Put one search URL per line in `Data_files\input.txt`. Put excluded location
substrings, one per line, in `Data_files\filter_city.txt`. Filtering checks
decoded child URLs, ignoring case and accents; an empty file disables filtering.
Matches are moved to Trash. Existing child, Important and Trash IDs are skipped.

Close Excel and other property apps before running:

```powershell
.\property_viewer.ps1 -Parse
```

The workflow in `ReadData\parsing` extracts and parses child links into
`Data_files\child_links.xlsx`, preserving existing rows. A missing
filter file, invalid exclusion workbook or failed search page stops collection.
If the collected sheet is completely empty, its headers are initialized when
collection saves results; a nonempty sheet without the required headers is rejected.
If interrupted during workbook replacement, inspect Trash and the collected
workbook before retrying.

Optional description extraction uses
`py -3 ReadData\collection\extract_descriptions_v2.py`; it requires an existing
`Description` column in `child_links.xlsx`.

To remove already-saved IDs from the existing collected workbook, close Excel
and the desktop apps, back up the workbook if needed, and run:

```powershell
py -3 ReadData\collection\remove_saved_child_links.py
```

The cleanup requires all three workbooks and leaves Important and Trash
unchanged. ID formulas must be replaced with values first.

## Run the desktop apps

```powershell
.\property_viewer.ps1
```

This opens the desktop collection app and desktop link viewer without starting
collection. Close each desktop app separately. See their README files for
features, requirements and troubleshooting.

## Files

- `Data_files\input.txt`: search URLs.
- `Data_files\filter_city.txt`: excluded URL substrings.
- `Data_files\child_links.xlsx`: collected listings.
- `Data_files\Important.xlsx` and `Data_files\Trash.xlsx`: categorized listings.
- `ReadData\parsing\child_link_parse_template`: parsing field configuration.
- `ReadData\collection`: shared scraping scripts and optional description extraction.
