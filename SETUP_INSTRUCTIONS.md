# Property Viewer Setup & Usage Instructions

## Current Status
✅ **Application is fully functional!**

Both servers are running and all features are working:
- Property Viewer HTML interface
- API Server for saving properties
- Save to Important.xlsx
- Save to Trash.xlsx

## What This App Does

The **Imobiliare Reader** application:

1. **Reads Links from Input** - Extracts child links from `input.txt`
2. **Parses Property IDs** - Extracts IDs from child links using the template in `child_link_parse_template.txt`
3. **Extracts Property Details** - Collects property information (city, region, rooms, description)
4. **Saves to Excel** - Outputs all data to `child_links.xlsx`
   - Extraction skips listings whose ID already exists in `Trash.xlsx`.
   - IDs are checked before writing the output. If Trash is missing, all
     extracted listings are eligible; an unreadable or invalid Trash file
     stops the export rather than ignoring exclusions.
   - Extraction still rewrites `child_links.xlsx`; it does not append.
5. **Provides HTML Viewer** - Interactive property viewer with:
   - Property navigation (Previous/Next)
   - Property details display
   - Child link loading in iframe
   - Save to Important list (creates `Important.xlsx`)
   - Save to Trash list (creates `Trash.xlsx`)

## Running the Application

Run commands from the project root.

### Workflow folders

- `collection`: scraping scripts, input, configuration, parsing templates,
  extraction tests and reports. Its separate `main.py` export writes
  `collection/proprietati.xlsx`.
- `viewer`: HTML pages, HTML generators, the save server, viewer tests,
  viewer documentation and `Important.xlsx`.
- Shared files remain in the root: `child_links.xlsx`, `Trash.xlsx`,
  `child_links_backup.xlsx`, `requirements.txt`, and cross-workflow guides.

### Collect and prepare listings

```powershell
python collection\extract_child_links.py
python collection\parse_child_links.py
python viewer\generate_html_viewer_v3.py
```

Input URLs are in `collection/input.txt`. The collection scripts and viewer
server resolve workbook locations independently of the terminal directory.
Optional description extraction uses
`python collection\extract_descriptions_v2.py`; its current implementation
requires an existing `Description` column in `child_links.xlsx`.

### Option 1: Using Python Scripts
```bash
# Terminal 1: Start the property saver API server
python viewer\property_saver_server.py

# Terminal 2: Start HTTP server for the viewer
python -m http.server 8080

# Then open in browser:
http://localhost:8080/viewer/property_viewer.html
```

### Workflow launchers

From PowerShell in the project root:

```powershell
.\collection\run.ps1
.\viewer\run.ps1
```

Run collection first when you want to extract new listings. It checks for
input URLs, extracts listings, parses details and regenerates the main HTML
viewer, stopping if a step fails. It does not run the optional description
extractor, which currently requires an existing `Description` column.

The viewer launcher starts any missing API and web services, verifies they
respond, and opens the browser. Keep its terminal open. Press Enter to stop
only the services it started; existing services are left running. New web
servers bind to loopback and serve only the viewer folder, at
`http://localhost:8080/property_viewer.html`. An existing server serving the
project root is also supported at `/viewer/property_viewer.html`.

Use `.\viewer\run.ps1 -NoBrowser` to start the services without opening a
browser. If your execution policy blocks scripts, use your organization's
approved method to run PowerShell scripts rather than weakening the policy.

## Features

### Property Viewer Interface (property_viewer.html)

**Navigation:**
- Use **Previous/Next** buttons to navigate through properties
- Use **Arrow Keys** (← →) for keyboard navigation
- **Go to Row** - Jump to a specific row number

**Actions:**
- **Star Important** - Save property to `Important.xlsx`
- **Trash Delete** - Save property to `Trash.xlsx`
- **Open in New Tab** - Open the property link in a new browser tab
- **Copy Link** - Copy the property URL to clipboard
- **Reload** - Reload the iframe view

### Sidebar Information
Shows all property details:
- Property Row number
- Property ID
- Property Type
- City
- Region
- Number of Rooms
- Description
- Child Link
- Status (Accessible/Blocked by CAPTCHA)

## Important Files

| File | Purpose |
|------|---------|
| `collection/input.txt` | Source links to scrape |
| `child_links.xlsx` | Main output with all properties |
| `viewer/Important.xlsx` | Properties marked as important |
| `Trash.xlsx` | Properties marked for deletion |
| `viewer/property_viewer.html` | Interactive viewer |
| `viewer/important_viewer.html` | Important properties viewer |
| `viewer/property_saver_server.py` | API server for saving |
| `collection/child_link_parse_template.txt` | Template for parsing property IDs |

## API Endpoints

The property saver server exposes:

### Health Check
```
GET http://localhost:5000/health
Response: {"status":"ok"}
```

### Save Property
```
POST http://localhost:5000/save
Content-Type: application/json

Body: {
  "filename": "Important.xlsx" | "Trash.xlsx",
  "child_link": "https://...",
  "id": "123456789"
}

Response: {"success": true, "message": "Saved to Important.xlsx"}
```

## Troubleshooting

### Buttons Appear Disabled
1. Make sure `property_saver_server.py` is running on port 5000
2. Try refreshing the browser page
3. Check browser console for error messages

### CORS Errors
The application is configured with proper CORS headers. If you still see CORS errors:
1. Ensure you're accessing the HTML via `http://localhost:8080` (not `file://`)
2. Restart both servers

### Properties Not Saving
1. Check that `property_saver_server.py` is running
2. Verify the port 5000 is not blocked by firewall
3. Check the browser console for detailed error messages

## Configuration

### Port Numbers
- **API Server**: 5000 (edit `API_URL` in HTML if changed)
- **HTTP Server**: 8080 (can be changed with `python -m http.server <PORT>`)

### Modify API URL
If running server on different host/port, update this line in `property_viewer.html`:
```javascript
const API_URL = 'http://localhost:5000'; // Change this URL
```

## Author Notes
✅ All features are tested and working correctly
✅ CORS is properly configured
✅ Both save to Important.xlsx and Trash.xlsx work
✅ Error handling is in place for failed saves
