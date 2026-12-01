"""Generate HTML viewer with Important/Trash save buttons"""
import json
import openpyxl
from pathlib import Path

def load_child_links_from_excel():
    """Load child links data from Excel file"""
    excel_file = Path(__file__).resolve().parent.parent / 'ReadData' / 'child_links.xlsx'
    wb = openpyxl.load_workbook(excel_file)
    ws = wb.active
    
    properties = []
    
    # Skip header row (row 1)
    for row_idx in range(2, ws.max_row + 1):
        parent_link = ws.cell(row_idx, 1).value
        child_link = ws.cell(row_idx, 2).value
        prop_id = ws.cell(row_idx, 3).value
        prop_type = ws.cell(row_idx, 4).value
        city = ws.cell(row_idx, 5).value
        region = ws.cell(row_idx, 6).value
        rooms = ws.cell(row_idx, 7).value
        description = ws.cell(row_idx, 8).value
        
        properties.append({
            'id': prop_id,
            'parent_link': parent_link,
            'child_link': child_link,
            'type': prop_type,
            'city': city,
            'region': region if region else 'N/A',
            'rooms': rooms,
            'description': description if description else 'N/A',
            'row': row_idx
        })
    
    return properties

def generate_html(properties):
    """Generate HTML viewer with save buttons"""
    
    # Convert properties to JSON for JavaScript
    properties_json = json.dumps(properties)
    
    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Property Viewer - Child Links Navigator</title>
    <style>
        * {{
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }}
        
        body {{
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: #f5f5f5;
            color: #333;
            overflow: hidden;
        }}
        
        .app-container {{
            display: flex;
            height: 100vh;
        }}
        
        /* Sidebar */
        .sidebar {{
            width: 350px;
            background: white;
            border-right: 2px solid #e0e0e0;
            overflow-y: auto;
            box-shadow: 2px 0 10px rgba(0, 0, 0, 0.1);
            display: flex;
            flex-direction: column;
        }}
        
        .sidebar-header {{
            padding: 20px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            flex-shrink: 0;
        }}
        
        .sidebar-header h1 {{
            font-size: 1.5em;
            margin-bottom: 5px;
        }}
        
        .sidebar-header p {{
            font-size: 0.9em;
            opacity: 0.9;
        }}

        .sidebar-header nav a {{
            display: inline-block;
            margin-top: 12px;
            padding: 8px 12px;
            border-radius: 4px;
            background: white;
            color: #25205e;
        }}

        .sidebar-header nav a:focus-visible {{
            outline: 3px solid #171717;
            outline-offset: 3px;
        }}
        
        .sidebar-content {{
            flex: 1;
            overflow-y: auto;
            padding: 20px;
        }}
        
        .property-info {{
            display: grid;
            gap: 12px;
            margin-bottom: 20px;
        }}
        
        .info-item {{
            display: grid;
            grid-template-columns: 100px 1fr;
            gap: 10px;
        }}
        
        .info-label {{
            font-weight: bold;
            color: #667eea;
            font-size: 0.9em;
        }}
        
        .info-value {{
            color: #555;
            word-break: break-word;
            font-size: 0.9em;
        }}
        
        .description-box {{
            background: #f9f9f9;
            padding: 12px;
            border-radius: 6px;
            margin-bottom: 15px;
            border-left: 4px solid #667eea;
        }}
        
        .description-box h4 {{
            color: #667eea;
            margin-bottom: 8px;
            font-size: 0.95em;
        }}
        
        .description-text {{
            font-size: 0.85em;
            line-height: 1.5;
            color: #666;
        }}
        
        .status-badge {{
            display: inline-block;
            padding: 4px 10px;
            border-radius: 4px;
            font-size: 0.8em;
            font-weight: bold;
            margin-top: 8px;
        }}
        
        .status-badge.accessible {{
            background: #4caf50;
            color: white;
        }}
        
        .status-badge.blocked {{
            background: #ff9800;
            color: white;
        }}
        
        .link-info {{
            font-family: 'Courier New', monospace;
            font-size: 0.75em;
            color: #0066cc;
            word-break: break-all;
            background: #f0f0f0;
            padding: 8px;
            border-radius: 4px;
            margin: 10px 0;
        }}
        
        .action-buttons {{
            display: grid;
            grid-template-columns: repeat(2, calc(50% - 40px));
            gap: 8px;
            margin-bottom: 15px;
        }}
        
        .btn {{
            padding: 5px 10px;
            border: none;
            border-radius: 4px;
            cursor: pointer;
            font-weight: bold;
            font-size: 0.9em;
            transition: all 0.3s ease;
        }}
        
        .btn-primary {{
            background: #667eea;
            color: white;
        }}
        
        .btn-primary:hover {{
            background: #764ba2;
        }}
        
        .btn-secondary {{
            background: #f5f5f5;
            color: #333;
            border: 1px solid #ddd;
        }}
        
        .btn-secondary:hover {{
            background: #e0e0e0;
        }}
        
        .btn-important {{
            background: #4caf50;
            color: white;
        }}
        
        .btn-important:hover {{
            background: #45a049;
        }}
        
        .btn-important:disabled {{
            background: #ccc;
            cursor: not-allowed;
        }}
        
        .btn-trash {{
            background: #f44336;
            color: white;
        }}
        
        .btn-trash:hover {{
            background: #da190b;
        }}
        
        .btn-trash:disabled {{
            background: #ccc;
            cursor: not-allowed;
        }}
        
        .save-buttons-section {{
            padding: 15px;
            background: #f9f9f9;
            border-radius: 6px;
            margin-bottom: 15px;
            border: 2px solid #e0e0e0;
        }}
        
        .save-buttons-section h4 {{
            color: #333;
            margin-bottom: 10px;
            font-size: 0.9em;
        }}
        
        .save-buttons-section .btn-row {{
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 10px;
        }}
        
        .save-status {{
            margin-top: 10px;
            padding: 8px;
            border-radius: 4px;
            font-size: 0.85em;
            text-align: center;
            display: none;
        }}
        
        .save-status.success {{
            background: #c8e6c9;
            color: #2e7d32;
            display: block;
        }}
        
        .save-status.error {{
            background: #ffcdd2;
            color: #c62828;
            display: block;
        }}
        
        .sidebar-footer {{
            padding: 15px;
            border-top: 2px solid #e0e0e0;
            flex-shrink: 0;
            background: white;
        }}
        
        .nav-buttons {{
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 10px;
            margin-bottom: 15px;
        }}
        
        .nav-buttons button {{
            padding: 5px 10px;
            border: none;
            border-radius: 4px;
            cursor: pointer;
            font-weight: bold;
            color: white;
            transition: all 0.3s ease;
        }}
        
        .nav-buttons .prev {{
            background: #667eea;
        }}
        
        .nav-buttons .prev:hover:not(:disabled) {{
            background: #764ba2;
        }}
        
        .nav-buttons .next {{
            background: #667eea;
        }}
        
        .nav-buttons .next:hover:not(:disabled) {{
            background: #764ba2;
        }}
        
        .nav-buttons button:disabled {{
            opacity: 0.5;
            cursor: not-allowed;
        }}
        
        .counter {{
            text-align: center;
            font-weight: bold;
            color: #667eea;
            margin-bottom: 15px;
        }}
        
        .jump-input {{
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 8px;
            margin-bottom: 10px;
        }}
        
        .jump-input input {{
            padding: 8px;
            border: 1px solid #ddd;
            border-radius: 4px;
            font-size: 0.9em;
        }}
        
        .jump-input button {{
            padding: 8px;
            background: #667eea;
            color: white;
            border: none;
            border-radius: 4px;
            cursor: pointer;
            font-weight: bold;
        }}
        
        /* Main Content */
        .main-content {{
            flex: 1;
            display: flex;
            flex-direction: column;
            overflow: hidden;
        }}
        
        .content-header {{
            padding: 15px 20px;
            background: white;
            border-bottom: 2px solid #e0e0e0;
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-shrink: 0;
        }}
        
        .content-header h2 {{
            color: #333;
            font-size: 1.1em;
        }}
        
        .content-header-buttons {{
            display: flex;
            gap: 10px;
        }}
        
        .content-header-buttons button {{
            padding: 8px 15px;
            border: none;
            border-radius: 4px;
            cursor: pointer;
            font-weight: bold;
            font-size: 0.9em;
        }}
        
        .content-header-buttons .reload-btn {{
            background: #667eea;
            color: white;
        }}
        
        .content-header-buttons .reload-btn:hover {{
            background: #764ba2;
        }}
        
        .content-frame {{
            flex: 1;
            overflow: hidden;
            background: white;
        }}
        
        .content-frame iframe {{
            width: 100%;
            height: 100%;
            border: none;
        }}
        
        .content-frame.blocked {{
            display: flex;
            align-items: center;
            justify-content: center;
            flex-direction: column;
            gap: 20px;
            color: #999;
        }}
        
        .blocked-message {{
            text-align: center;
        }}
        
        .blocked-message h3 {{
            font-size: 1.5em;
            margin-bottom: 10px;
            color: #ff9800;
        }}
        
        .blocked-message p {{
            font-size: 1em;
            margin-bottom: 20px;
        }}
        
        .open-external {{
            padding: 12px 25px;
            background: #667eea;
            color: white;
            border: none;
            border-radius: 4px;
            cursor: pointer;
            font-weight: bold;
            font-size: 1em;
        }}
        
        .open-external:hover {{
            background: #764ba2;
        }}
        
        /* Scrollbar styling */
        ::-webkit-scrollbar {{
            width: 8px;
        }}
        
        ::-webkit-scrollbar-track {{
            background: #f1f1f1;
        }}
        
        ::-webkit-scrollbar-thumb {{
            background: #667eea;
            border-radius: 4px;
        }}
        
        ::-webkit-scrollbar-thumb:hover {{
            background: #764ba2;
        }}
    </style>
</head>
<body>
    <div class="app-container">
        <!-- Sidebar -->
        <div class="sidebar">
            <div class="sidebar-header">
                <h1>Property Viewer</h1>
                <p>Navigate properties and save to lists</p>
                <nav aria-label="Viewers">
                    <a href="important_viewer.html">View Important properties</a>
                </nav>
            </div>
            
            <div class="sidebar-content">
                <div class="property-info">
                    <div class="info-item">
                        <div class="info-label">Row:</div>
                        <div class="info-value" id="propRow">-</div>
                    </div>
                    
                    <div class="info-item">
                        <div class="info-label">ID:</div>
                        <div class="info-value" id="propId">-</div>
                    </div>
                    
                    <div class="info-item">
                        <div class="info-label">Type:</div>
                        <div class="info-value" id="propType">-</div>
                    </div>
                    
                    <div class="info-item">
                        <div class="info-label">City:</div>
                        <div class="info-value" id="propCity">-</div>
                    </div>
                    
                    <div class="info-item">
                        <div class="info-label">Region:</div>
                        <div class="info-value" id="propRegion">-</div>
                    </div>
                    
                    <div class="info-item">
                        <div class="info-label">Rooms:</div>
                        <div class="info-value" id="propRooms">-</div>
                    </div>
                </div>
                
                <div class="description-box">
                    <h4>Description</h4>
                    <div class="description-text" id="propDescription">-</div>
                    <div id="statusBadge"></div>
                </div>
                
                <div>
                    <label style="font-weight: bold; color: #667eea;">Child Link URL:</label>
                    <div class="link-info" id="childLinkDisplay">-</div>
                </div>
                
                <!-- SAVE BUTTONS SECTION -->
                <div class="save-buttons-section">
                    <h4>Save to List</h4>
                    <div class="btn-row">
                        <button class="btn btn-important" id="importantBtn" onclick="saveToImportant()">
                            Star Important
                        </button>
                        <button class="btn btn-trash" id="trashBtn" onclick="saveToTrash()">
                            Trash Delete
                        </button>
                    </div>
                    <div class="save-status" id="saveStatus"></div>
                </div>
                
                <div class="action-buttons">
                    <button class="btn btn-primary" onclick="openExternal()">Open in New Tab</button>
                    <button class="btn btn-secondary" onclick="copyLink()">Copy Link</button>
                </div>
            </div>
            
            <div class="sidebar-footer">
                <div class="counter">
                    <span id="currentIndex">1</span> / <span id="totalCount">0</span>
                </div>
                
                <div class="nav-buttons">
                    <button class="prev" id="prevBtn" onclick="previousProperty()">← Prev</button>
                    <button class="next" id="nextBtn" onclick="nextProperty()">Next →</button>
                </div>
                
                <div class="jump-input">
                    <input type="number" id="jumpInput" min="1" placeholder="Go to row...">
                    <button onclick="jumpToRow()">Go</button>
                </div>
            </div>
        </div>
        
        <!-- Main Content -->
        <div class="main-content">
            <div class="content-header">
                <h2 id="pageTitle">Property</h2>
                <div class="content-header-buttons">
                    <button class="reload-btn" onclick="reloadFrame()">Reload</button>
                </div>
            </div>
            
            <div class="content-frame" id="contentFrame">
                <iframe id="propertyFrame" title="Child Link View"></iframe>
            </div>
        </div>
    </div>
    
    <script>
        // Data
        const properties = {properties_json};
        let currentIndex = 0;
        let saveInProgress = false;
        const API_URL = 'http://localhost:5000';
        
        // Initialize
        function init() {{
            document.getElementById('totalCount').textContent = properties.length;
            if (properties.length) displayProperty(0);
            else showEmptyMessage();
            
            // Check if server is running
            checkServerStatus();
            
            // Keyboard navigation
            document.addEventListener('keydown', (e) => {{
                if (e.key === 'ArrowLeft') previousProperty();
                if (e.key === 'ArrowRight') nextProperty();
            }});
            
            // Enter key in jump input
            document.getElementById('jumpInput').addEventListener('keypress', (e) => {{
                if (e.key === 'Enter') jumpToRow();
            }});
        }}
        
        // Check server status
        function checkServerStatus() {{
            fetch(API_URL + '/health')
                .then(r => r.json())
                .then(d => {{
                    console.log('Server is running');
                }})
                .catch(e => {{
                    console.warn('Server not running. Save buttons will be disabled.');
                    document.getElementById('importantBtn').disabled = true;
                    document.getElementById('trashBtn').disabled = true;
                    showSaveStatus('Server not running. Start property_saver_server.py', 'error');
                }});
        }}
        
        // Display property
        function displayProperty(index) {{
            if (index < 0 || index >= properties.length) return;
            
            currentIndex = index;
            const prop = properties[index];
            
            // Update sidebar
            document.getElementById('propRow').textContent = prop.row;
            document.getElementById('propId').textContent = prop.id;
            document.getElementById('propType').textContent = prop.type || 'N/A';
            document.getElementById('propCity').textContent = prop.city || 'N/A';
            document.getElementById('propRegion').textContent = prop.region || 'N/A';
            document.getElementById('propRooms').textContent = prop.rooms || 'N/A';
            document.getElementById('propDescription').textContent = prop.description || 'No description available';
            
            // Status badge
            const isAccessible = prop.child_link.includes('imoradar24.ro');
            const badgeHtml = isAccessible 
                ? '<span class="status-badge accessible">Accessible</span>'
                : '<span class="status-badge blocked">Blocked by CAPTCHA</span>';
            document.getElementById('statusBadge').innerHTML = badgeHtml;
            
            // Update link display
            document.getElementById('childLinkDisplay').textContent = prop.child_link;
            
            // Update page title
            document.getElementById('pageTitle').textContent = 'Property #' + prop.row + ' - ' + (prop.city || 'Unknown');
            
            // Clear save status
            document.getElementById('saveStatus').className = 'save-status';
            
            // Load in iframe
            loadChildLink(prop.child_link);
            
            // Update counter
            document.getElementById('currentIndex').textContent = index + 1;
            
            // Update button states
            document.getElementById('prevBtn').disabled = index === 0;
            document.getElementById('nextBtn').disabled = index === properties.length - 1;
        }}
        
        // Load child link in iframe
        function loadChildLink(url) {{
            const contentFrame = document.getElementById('contentFrame');
            if (!document.getElementById('propertyFrame')) {{
                contentFrame.innerHTML = '<iframe id="propertyFrame" title="Child Link View"></iframe>';
            }}
            const frame = document.getElementById('propertyFrame');
            
            // Try to load the URL
            frame.src = '';
            contentFrame.classList.remove('blocked');
            
            // Some sites may block iframe loading
            frame.onload = function() {{
                console.log('Frame loaded successfully');
            }};
            
            frame.onerror = function() {{
                console.log('Frame failed to load - site may block embedding');
                showBlockedMessage(url);
            }};
            
            // Set the source
            frame.src = url;
            
            // Check if content loaded after 3 seconds
            setTimeout(() => {{
                if (!frame.isConnected || !properties[currentIndex] || properties[currentIndex].child_link !== url) return;
                try {{
                    const doc = frame.contentDocument || frame.contentWindow.document;
                    if (!doc || doc.body.innerHTML === '') {{
                        showBlockedMessage(url);
                    }}
                }} catch (e) {{
                    // Cross-origin - site blocked
                    showBlockedMessage(url);
                }}
            }}, 3000);
        }}
        
        // Show blocked message
        function showBlockedMessage(url) {{
            const contentFrame = document.getElementById('contentFrame');
            const frame = document.getElementById('propertyFrame');
            
            if (contentFrame.classList.contains('blocked')) return;
            
            contentFrame.classList.add('blocked');
            contentFrame.innerHTML = `
                <div class="blocked-message">
                    <h3>Cannot Load Site</h3>
                    <p>This site has CAPTCHA protection or blocks iframe embedding.</p>
                    <p>You can open it in a new browser window using the button below.</p>
                    <button class="open-external" onclick="openExternal()">Open in New Tab</button>
                </div>
            `;
        }}
        
        // Save to Important
        function saveToImportant() {{
            saveToExcel('Important.xlsx');
        }}
        
        // Save to Trash
        function saveToTrash() {{
            saveToExcel('Trash.xlsx');
        }}
        
        // Save to Excel via API
        function saveToExcel(filename) {{
            if (saveInProgress || !properties.length) return;
            const prop = properties[currentIndex];
            saveInProgress = true;
            document.getElementById('importantBtn').disabled = true;
            document.getElementById('trashBtn').disabled = true;
            
            fetch(API_URL + '/save', {{
                method: 'POST',
                headers: {{
                    'Content-Type': 'application/json',
                }},
                body: JSON.stringify({{
                    filename: filename,
                    child_link: prop.child_link,
                    id: prop.id
                }})
            }})
            .then(r => r.json())
            .then(data => {{
                if (data.success && data.removed) {{
                    const selectedProp = properties[currentIndex];
                    const removedIndex = properties.indexOf(prop);
                    const nextIndex = properties.slice(0, removedIndex).filter(item => String(item.id) !== String(prop.id)).length;
                    const remaining = properties.filter(item => String(item.id) !== String(prop.id));
                    properties.length = 0;
                    for (const item of remaining) properties.push(item);
                    properties.forEach((item, index) => {{ item.row = index + 2; }});
                    document.getElementById('totalCount').textContent = properties.length;
                    if (!properties.length) {{
                        showEmptyMessage();
                    }} else {{
                        currentIndex = String(selectedProp.id) === String(prop.id)
                            ? Math.min(nextIndex, properties.length - 1)
                            : properties.indexOf(selectedProp);
                        displayProperty(currentIndex);
                    }}
                    showSaveStatus('Moved to ' + filename + '!', 'success');
                }} else {{
                    showSaveStatus('Error: ' + (data.error || 'Saved to ' + filename + ', but not removed from child_links.xlsx. Regenerate the viewer before retrying.'), 'error');
                }}
            }})
            .catch(e => {{
                showSaveStatus('Failed to save: ' + e.message, 'error');
            }})
            .finally(() => {{
                saveInProgress = false;
                document.getElementById('importantBtn').disabled = !properties.length;
                document.getElementById('trashBtn').disabled = !properties.length;
            }});
        }}

        // Generated by GitHub Copilot - Nov-29-2026
        /** Clear the viewer and disable actions when no properties remain. */
        function showEmptyMessage() {{
            document.getElementById('currentIndex').textContent = '0';
            document.getElementById('pageTitle').textContent = 'All Done!';
            for (const id of ['propRow', 'propId', 'propType', 'propCity', 'propRegion', 'propRooms', 'propDescription', 'statusBadge', 'childLinkDisplay']) {{
                document.getElementById(id).textContent = '';
            }}
            document.getElementById('contentFrame').innerHTML = '<p>All properties have been moved to Important or Trash.</p>';
            for (const id of ['importantBtn', 'trashBtn', 'prevBtn', 'nextBtn', 'jumpInput']) {{
                document.getElementById(id).disabled = true;
            }}
            document.querySelectorAll('.action-buttons button, .content-header-buttons button, .jump-input button').forEach(button => {{ button.disabled = true; }});
        }}
        
        // Show save status
        function showSaveStatus(message, type) {{
            const status = document.getElementById('saveStatus');
            status.textContent = message;
            status.className = 'save-status ' + type;
            
            // Auto-hide after 3 seconds
            if (type === 'success') {{
                setTimeout(() => {{
                    status.className = 'save-status';
                }}, 3000);
            }}
        }}
        
        // Navigation
        function nextProperty() {{
            if (currentIndex < properties.length - 1) {{
                displayProperty(currentIndex + 1);
            }}
        }}
        
        function previousProperty() {{
            if (currentIndex > 0) {{
                displayProperty(currentIndex - 1);
            }}
        }}
        
        function jumpToRow() {{
            const input = document.getElementById('jumpInput');
            const row = parseInt(input.value);
            const index = row - 2;
            
            if (index >= 0 && index < properties.length) {{
                displayProperty(index);
                input.value = '';
            }} else {{
                alert('Please enter a row number between 2 and ' + (properties.length + 1));
            }}
        }}
        
        // Actions
        function openExternal() {{
            const url = properties[currentIndex].child_link;
            window.open(url, '_blank');
        }}
        
        function copyLink() {{
            const url = properties[currentIndex].child_link;
            navigator.clipboard.writeText(url).then(() => {{
                showSaveStatus('Link copied to clipboard!', 'success');
            }});
        }}
        
        function reloadFrame() {{
            const url = properties[currentIndex].child_link;
            const frame = document.getElementById('propertyFrame');
            frame.src = '';
            setTimeout(() => {{
                frame.src = url;
            }}, 100);
        }}
        
        // Start
        window.addEventListener('load', init);
    </script>
</body>
</html>
"""
    return html

def main():
    """Main function"""
    print("Loading properties from Excel...")
    properties = load_child_links_from_excel()
    print("Loaded " + str(len(properties)) + " properties")
    
    print("Generating HTML viewer with save buttons...")
    html = generate_html(properties)
    
    output_file = str(Path(__file__).with_name("property_viewer.html"))
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(html)
    
    print("\nHTML viewer generated: " + output_file)
    print("\nNew Features:")
    print("  - Important button - saves to Important.xlsx")
    print("  - Trash button - saves to Trash.xlsx")
    print("  - Each file contains ID and Child Link columns")
    print("\nNote: You MUST start the server for save buttons to work:")
    print("  1. Open another terminal/PowerShell")
    print("  2. From the project root run: python viewer\\property_saver_server.py")
    print("  3. The server will run on http://localhost:5000")
    print("\nTotal properties: " + str(len(properties)))

if __name__ == '__main__':
    main()
