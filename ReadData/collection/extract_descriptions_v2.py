"""Extract descriptions from child links using Playwright with better waiting strategy"""
import openpyxl
from pathlib import Path
from openpyxl.utils import get_column_letter
import time
from urllib.parse import urlparse
from playwright.sync_api import sync_playwright

def get_domain_from_url(url):
    """Extract domain from URL"""
    parsed = urlparse(url)
    return parsed.netloc

def extract_description_playwright(url):
    """Extract description using Playwright (handles CAPTCHA)"""
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            context = browser.new_context(
                user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
            )
            page = context.new_page()
            page.set_default_timeout(60000)
            
            # Navigate to the page
            page.goto(url, wait_until='domcontentloaded')
            
            # Wait for content - DataDome CAPTCHA may need time to load content
            # Try waiting for specific content indicators
            try:
                page.wait_for_selector('body', timeout=10000)
            except:
                pass
            
            # Additional wait for content to load
            time.sleep(3)
            
            # Get page content
            html = page.content()
            
            # Parse HTML
            from bs4 import BeautifulSoup
            soup = BeautifulSoup(html, 'html.parser')
            
            # Remove script and style elements
            for script in soup(["script", "style"]):
                script.decompose()
            
            # Get all text
            page_text = soup.get_text()
            
            # Look for the "Descriere" heading/title
            descriere_text = ""
            
            # Check if we still have CAPTCHA page
            if 'captcha' in page_text.lower() and len(page_text) < 1000:
                browser.close()
                return "CAPTCHA challenge - content blocked"
            
            # Try multiple selectors for Descriere section
            for selector in ['h1', 'h2', 'h3', 'h4', 'div', 'section']:
                elements = soup.find_all(selector)
                for i, elem in enumerate(elements):
                    elem_text = elem.get_text().strip()
                    if 'Descriere' in elem_text or 'descriere' in elem_text.lower():
                        # Found Descriere title, now get the next text content
                        next_elem = elem.find_next(['p', 'div', 'span'])
                        if next_elem:
                            descriere_text = next_elem.get_text(strip=True)
                            break
                if descriere_text:
                    break
            
            # If not found with above method, try text search
            if not descriere_text:
                if 'Descriere' in page_text:
                    idx = page_text.find('Descriere')
                    start = idx + len('Descriere')
                    raw_text = page_text[start:start+1200].strip()
                    # Clean up - remove excessive whitespace and special characters
                    descriere_text = ' '.join(raw_text.split())[:500]
            
            browser.close()
            return descriere_text if descriere_text else "No description section found"
            
    except Exception as e:
        error_msg = str(e)
        if 'timeout' in error_msg.lower():
            return "Timeout loading page"
        return f"Error: {error_msg[:60]}"

def main():
    """Main function to extract descriptions and add to Excel"""
    excel_file = Path(__file__).resolve().parent.parent.parent / 'Data_files' / 'child_links.xlsx'
    
    # Load workbook
    wb = openpyxl.load_workbook(excel_file)
    ws = wb.active
    
    # Get headers
    headers = []
    for cell in ws[1]:
        headers.append(cell.value)
    
    print(f"Current columns: {headers}")
    
    # Find Description column
    desc_col = None
    for idx, header in enumerate(headers, 1):
        if header == 'Description':
            desc_col = idx
            break
    
    if not desc_col:
        print("Error: 'Description' column not found!")
        return
    
    desc_col_letter = get_column_letter(desc_col)
    
    # Find the Child Link column
    child_link_col = None
    for idx, header in enumerate(headers, 1):
        if header == 'Child Link':
            child_link_col = idx
            break
    
    if not child_link_col:
        print("Error: 'Child Link' column not found!")
        return
    
    child_link_letter = get_column_letter(child_link_col)
    
    # Process each row (skip header)
    total_rows = ws.max_row
    print(f"\nProcessing {total_rows - 1} child links...")
    print("Note: imobiliare.ro uses CAPTCHA protection which may block access")
    print("Note: Focusing on accessible sites (imoradar24.ro)\n")
    
    successful = 0
    blocked = 0
    
    for row_idx in range(2, total_rows + 1):
        child_link = ws[f'{child_link_letter}{row_idx}'].value
        current_desc = ws[f'{desc_col_letter}{row_idx}'].value
        
        if not child_link:
            print(f"Row {row_idx}: Skipping (no child link)")
            continue
        
        domain = get_domain_from_url(child_link)
        
        # Skip imobiliare.ro - it has CAPTCHA protection
        if 'imobiliare.ro' in domain:
            print(f"Row {row_idx}/{total_rows - 1} [{domain}]: SKIP (CAPTCHA protected)")
            blocked += 1
            continue
        
        # Skip if already has a good description
        if current_desc and 'blocked' not in current_desc.lower() and 'error' not in current_desc.lower():
            print(f"Row {row_idx}/{total_rows - 1} [{domain}]: Already has description")
            continue
        
        print(f"Row {row_idx}/{total_rows - 1} [{domain}]: ", end="", flush=True)
        
        # Extract description
        description = extract_description_playwright(child_link)
        
        # Truncate if too long (Excel cell limit)
        if len(description) > 500:
            description = description[:497] + "..."
        
        # Set the description in the new column
        ws[f'{desc_col_letter}{row_idx}'] = description
        
        if 'Error' not in description and 'blocked' not in description.lower():
            successful += 1
        
        print(f"{description[:70]}{'...' if len(description) > 70 else ''}")
        
        # Rate limiting to avoid overwhelming the server
        time.sleep(0.5)
    
    # Save workbook
    wb.save(excel_file)
    print(f"\n{'='*100}")
    print(f"Saved updated file: {excel_file}")
    print(f"Total rows processed: {total_rows - 1}")
    print(f"Successfully extracted: {successful}")
    print(f"Blocked/skipped: {blocked}")
    print(f"{'='*100}")

if __name__ == '__main__':
    main()
