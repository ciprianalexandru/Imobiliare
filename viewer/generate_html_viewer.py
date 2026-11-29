"""Generate an interactive HTML viewer for child links from Excel file"""
import json
import openpyxl
from pathlib import Path

def load_child_links_from_excel():
    """Load child links data from Excel file"""
    excel_file = Path(__file__).resolve().parent.parent / 'child_links.xlsx'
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
    """Generate interactive HTML viewer"""
    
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
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
            padding: 20px;
        }}
        
        .container {{
            max-width: 1400px;
            margin: 0 auto;
        }}
        
        .header {{
            text-align: center;
            color: white;
            margin-bottom: 30px;
        }}
        
        .header h1 {{
            font-size: 2.5em;
            margin-bottom: 10px;
            text-shadow: 2px 2px 4px rgba(0, 0, 0, 0.3);
        }}
        
        .header p {{
            font-size: 1.1em;
            opacity: 0.9;
        }}
        
        .viewer-container {{
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 20px;
            margin-bottom: 20px;
        }}
        
        @media (max-width: 1200px) {{
            .viewer-container {{
                grid-template-columns: 1fr;
            }}
        }}
        
        .details-panel {{
            background: white;
            border-radius: 12px;
            padding: 30px;
            box-shadow: 0 10px 40px rgba(0, 0, 0, 0.2);
            overflow-y: auto;
            max-height: 600px;
        }}
        
        .details-panel h2 {{
            color: #667eea;
            margin-bottom: 20px;
            font-size: 1.8em;
        }}
        
        .property-info {{
            display: grid;
            gap: 15px;
            margin-bottom: 25px;
        }}
        
        .info-item {{
            display: grid;
            grid-template-columns: 150px 1fr;
            gap: 15px;
            padding-bottom: 15px;
            border-bottom: 1px solid #e0e0e0;
        }}
        
        .info-item:last-of-type {{
            border-bottom: none;
        }}
        
        .info-label {{
            font-weight: bold;
            color: #667eea;
            font-size: 0.95em;
        }}
        
        .info-value {{
            color: #333;
            word-break: break-word;
        }}
        
        .description-section {{
            background: #f5f5f5;
            padding: 20px;
            border-radius: 8px;
            margin-top: 20px;
        }}
        
        .description-section h3 {{
            color: #667eea;
            margin-bottom: 10px;
            font-size: 1.1em;
        }}
        
        .description-text {{
            color: #555;
            line-height: 1.6;
            font-size: 0.95em;
        }}
        
        .link-button {{
            display: inline-block;
            margin-top: 15px;
            padding: 12px 25px;
            background: #667eea;
            color: white;
            text-decoration: none;
            border-radius: 6px;
            font-weight: bold;
            transition: all 0.3s ease;
        }}
        
        .link-button:hover {{
            background: #764ba2;
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(102, 126, 234, 0.4);
        }}
        
        .iframe-panel {{
            background: white;
            border-radius: 12px;
            overflow: hidden;
            box-shadow: 0 10px 40px rgba(0, 0, 0, 0.2);
            display: flex;
            flex-direction: column;
            height: 600px;
        }}
        
        .iframe-header {{
            padding: 20px;
            background: #f8f9fa;
            border-bottom: 1px solid #e0e0e0;
        }}
        
        .iframe-header p {{
            color: #666;
            font-size: 0.9em;
            margin: 0;
        }}
        
        .iframe-content {{
            flex: 1;
            overflow: hidden;
        }}
        
        .iframe-content iframe {{
            width: 100%;
            height: 100%;
            border: none;
        }}
        
        .link-info {{
            font-family: 'Courier New', monospace;
            font-size: 0.85em;
            color: #0066cc;
            word-break: break-all;
        }}
        
        .navigation {{
            display: flex;
            justify-content: center;
            gap: 15px;
            align-items: center;
            margin-top: 20px;
        }}
        
        .nav-button {{
            padding: 12px 30px;
            font-size: 1em;
            font-weight: bold;
            border: none;
            border-radius: 6px;
            cursor: pointer;
            transition: all 0.3s ease;
            color: white;
        }}
        
        .nav-button.prev {{
            background: #667eea;
        }}
        
        .nav-button.prev:hover:not(:disabled) {{
            background: #764ba2;
            transform: translateX(-2px);
        }}
        
        .nav-button.next {{
            background: #667eea;
        }}
        
        .nav-button.next:hover:not(:disabled) {{
            background: #764ba2;
            transform: translateX(2px);
        }}
        
        .nav-button:disabled {{
            opacity: 0.5;
            cursor: not-allowed;
        }}
        
        .counter {{
            font-weight: bold;
            color: white;
            font-size: 1.1em;
            min-width: 150px;
            text-align: center;
        }}
        
        .footer {{
            text-align: center;
            color: white;
            margin-top: 30px;
            font-size: 0.9em;
        }}
        
        .status-badge {{
            display: inline-block;
            padding: 4px 12px;
            border-radius: 20px;
            font-size: 0.85em;
            font-weight: bold;
            margin-top: 10px;
        }}
        
        .status-badge.accessible {{
            background: #4caf50;
            color: white;
        }}
        
        .status-badge.blocked {{
            background: #f44336;
            color: white;
        }}
        
        .jump-to {{
            display: flex;
            gap: 10px;
            align-items: center;
            margin-top: 20px;
            padding-top: 20px;
            border-top: 1px solid #e0e0e0;
        }}
        
        .jump-to input {{
            padding: 8px 12px;
            border: 1px solid #ddd;
            border-radius: 4px;
            font-size: 0.95em;
            width: 80px;
        }}
        
        .jump-to button {{
            padding: 8px 15px;
            background: #667eea;
            color: white;
            border: none;
            border-radius: 4px;
            cursor: pointer;
            font-weight: bold;
            transition: all 0.3s ease;
        }}
        
        .jump-to button:hover {{
            background: #764ba2;
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>🏠 Property Viewer</h1>
            <p>Navigate through child links with property details</p>
        </div>
        
        <div class="viewer-container">
            <!-- Details Panel -->
            <div class="details-panel">
                <h2 id="propertyTitle">Property #0</h2>
                
                <div class="property-info">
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
                
                <div class="description-section">
                    <h3>📝 Description</h3>
                    <div class="description-text" id="propDescription">No description available</div>
                </div>
                
                <div>
                    <a id="childLinkBtn" href="#" target="_blank" class="link-button">🔗 Open in New Tab</a>
                </div>
                
                <div class="jump-to">
                    <label for="jumpInput">Jump to row:</label>
                    <input type="number" id="jumpInput" min="1" placeholder="e.g., 15">
                    <button onclick="jumpToRow()">Go</button>
                </div>
            </div>
            
            <!-- iframe Panel -->
            <div class="iframe-panel">
                <div class="iframe-header">
                    <p>Child Link Preview (may not load due to CAPTCHA/security)</p>
                    <div class="link-info" id="childLinkDisplay">https://...</div>
                </div>
                <div class="iframe-content">
                    <iframe id="propertyFrame" src="about:blank" title="Property Preview"></iframe>
                </div>
            </div>
        </div>
        
        <!-- Navigation -->
        <div class="navigation">
            <button class="nav-button prev" id="prevBtn" onclick="previousProperty()">← Previous</button>
            <div class="counter">
                <span id="currentIndex">1</span> / <span id="totalCount">0</span>
            </div>
            <button class="nav-button next" id="nextBtn" onclick="nextProperty()">Next →</button>
        </div>
        
        <div class="footer">
            <p>Total Properties: <span id="totalProperties">0</span> | Use arrow keys (← →) or buttons to navigate</p>
        </div>
    </div>
    
    <script>
        // Data
        const properties = {properties_json};
        let currentIndex = 0;
        
        // Initialize
        function init() {{
            document.getElementById('totalCount').textContent = properties.length;
            document.getElementById('totalProperties').textContent = properties.length;
            displayProperty(0);
            
            // Keyboard navigation
            document.addEventListener('keydown', (e) => {{
                if (e.key === 'ArrowLeft') previousProperty();
                if (e.key === 'ArrowRight') nextProperty();
            }});
        }}
        
        // Display property
        function displayProperty(index) {{
            if (index < 0 || index >= properties.length) return;
            
            currentIndex = index;
            const prop = properties[index];
            
            // Update details
            document.getElementById('propertyTitle').textContent = `Property #${{prop.row}}`;
            document.getElementById('propId').textContent = prop.id;
            document.getElementById('propType').textContent = prop.type || 'N/A';
            document.getElementById('propCity').textContent = prop.city || 'N/A';
            document.getElementById('propRegion').textContent = prop.region || 'N/A';
            document.getElementById('propRooms').textContent = prop.rooms || 'N/A';
            
            // Description with status badge
            let descHtml = `<p>${{prop.description || 'No description available'}}</p>`;
            const isSite = prop.child_link.includes('imoradar24.ro');
            if (isSite) {{
                descHtml += '<span class="status-badge accessible">✓ Accessible</span>';
            }} else {{
                descHtml += '<span class="status-badge blocked">⚠ Blocked by CAPTCHA</span>';
            }}
            document.querySelector('.description-text').innerHTML = descHtml;
            
            // Update link
            document.getElementById('childLinkBtn').href = prop.child_link;
            document.getElementById('childLinkDisplay').textContent = prop.child_link;
            
            // Try to load in iframe
            document.getElementById('propertyFrame').src = prop.child_link;
            
            // Update counter
            document.getElementById('currentIndex').textContent = index + 1;
            
            // Update button states
            document.getElementById('prevBtn').disabled = index === 0;
            document.getElementById('nextBtn').disabled = index === properties.length - 1;
        }}
        
        // Navigation functions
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
            
            // Convert row number to index (row 2 = index 0, row 3 = index 1, etc.)
            const index = row - 2;
            
            if (index >= 0 && index < properties.length) {{
                displayProperty(index);
                input.value = '';
            }} else {{
                alert(`Please enter a row number between 2 and ${{properties.length + 1}}`);
            }}
        }}
        
        // Handle Enter key in jump input
        document.addEventListener('DOMContentLoaded', () => {{
            document.getElementById('jumpInput').addEventListener('keypress', (e) => {{
                if (e.key === 'Enter') jumpToRow();
            }});
        }});
        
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
    print(f"Loaded {len(properties)} properties")
    
    print("Generating HTML viewer...")
    html = generate_html(properties)
    
    output_file = str(Path(__file__).with_name("property_viewer.html"))
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(html)
    
    print("\nHTML viewer generated: " + output_file)
    print("\nTo use:")
    print("  1. Open '" + output_file + "' in your web browser")
    print("  2. Use Previous/Next buttons or arrow keys (<- ->) to navigate")
    print("  3. Click 'Open in New Tab' to view the property in a new window")
    print("  4. Jump to specific row using the 'Jump to row' input")
    print("\nTotal properties: " + str(len(properties)))

if __name__ == '__main__':
    main()
