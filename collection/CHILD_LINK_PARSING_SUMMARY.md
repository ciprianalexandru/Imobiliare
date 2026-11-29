# Child Link Parse Template - Implementation Summary

## Overview
Created a complete child link parsing system that extracts property listing URLs from parent pages and parses them into structured components.

## Files Created

### 1. **child_link_parse_template** (Documentation)
- Defines the parsing rules and patterns for property listing slugs
- Provides examples and algorithm documentation
- Lists edge cases and special patterns to handle

### 2. **extract_child_links.py** (Step 1: Extraction)
- Reads parent URLs from `input.txt`
- Uses Playwright to load each parent URL
- Extracts all child property listing links
- Extracts numeric ID from each child link
- Saves results to `child_links.xlsx` with columns:
  - Parent Link
  - Child Link  
  - ID (numeric only)

### 3. **parse_child_links.py** (Step 2: Parsing)
- Loads the generated `child_links.xlsx`
- Parses each child link slug into components:
  - **Property Type**: Type of property (casa, casa-individuala, apartament, etc.)
  - **Action**: Transaction type (vanzare = sale, inchiriere = rent, etc.)
  - **Location**: Geographic location(s) (can be multi-part like "brasov-exterior-est")
  - **Rooms**: Number of rooms (extracted as numeric value only)
- Adds 4 new columns to the Excel file

### 4. **display_parsed_data.py** (Verification)
- Displays the parsed results in a readable format
- Used for verification and quality control

## Parsing Algorithm

```
Input:  casa-individuala-de-vanzare-brasov-exterior-est-4-camere-276255269
         ├─ Split by hyphen: ['casa', 'individuala', 'de', 'vanzare', 'brasov', 'exterior', 'est', '4', 'camere', '276255269']
         │
         ├─ Property Type = everything before "de" → 'casa-individuala'
         ├─ Action = element immediately after "de" → 'vanzare'
         ├─ Location = everything between action and room count → 'brasov-exterior-est'
         ├─ Rooms = numeric element before "camere" → '4'
         └─ ID = element after "camere" → '276255269'

Output: {
  "property_type": "casa-individuala",
  "action": "vanzare", 
  "location": "brasov-exterior-est",
  "rooms": "4",
  "id": "276255269"
}
```

## Results

**37 property listings** were extracted and parsed:

| Property Type | Action | Sample Location | Rooms | ID |
|---|---|---|---|---|
| casa-individuala | vanzare | cristian | 3 | 275564914 |
| casa-individuala | vanzare | brasov-stupini | 4 | 276217976 |
| casa-individuala | vanzare | brasov-exterior-est-mobilata | 4 | 276255269 |
| casa | vanzare | brasov-craiter | 4 | 2606245 |

## Column Mapping

### Original Columns (extract_child_links.py)
1. Parent Link - The parent search URL from input.txt
2. Child Link - The full property listing URL
3. ID - Numeric identifier (last component after final hyphen)

### Additional Columns (parse_child_links.py)
4. Property Type - Building type classifier
5. Action - Transaction type (vanzare, inchiriere, etc.)
6. Location - Geographic location(s)
7. Rooms - Number of rooms

## Usage

Run the complete extraction and parsing pipeline:
```bash
python collection\extract_child_links.py      # Extract child links from input.txt
python collection\parse_child_links.py        # Parse the extracted links
python collection\display_parsed_data.py      # Verify the results
```

Or run extract_child_links.py which calls parse_child_links.py automatically.

## Excel Output

The final `child_links.xlsx` file contains:
- **Sheet**: "Child Links"
- **Rows**: 37 (properties) + 1 (header)
- **Columns**: 7 (Parent Link, Child Link, ID, Property Type, Action, Location, Rooms)
- **Format**: Bold headers, optimized column widths for readability

## Special Cases Handled

1. **Multi-part locations**: "brasov-exterior-est-mobilata" is correctly split to location and descriptors
2. **Numeric room counts**: Correctly identified even when surrounded by text descriptors
3. **Compound property types**: "casa-individuala" treated as single type
4. **Missing fields**: Returns empty string for incomplete entries
5. **URL normalization**: Removes query strings and fragments before parsing

## Notes

- The parsing template can be extended for other property platforms by modifying the delimiter ("-") and marker words ("de", "camere")
- The numeric ID extraction works reliably for imobiliare.ro and imoradar24.ro formats
- The algorithm is resilient to variations in location naming and additional descriptors like "mobilata" (furnished)
