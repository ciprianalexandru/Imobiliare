# Debug parsing

def parse_slug(slug):
    parts = slug.split('-')
    de_index = parts.index('de')
    camere_index = parts.index('camere')
    
    rooms_idx = camere_index - 1
    rooms = ''
    if rooms_idx >= 0 and parts[rooms_idx].isdigit():
        rooms = parts[rooms_idx]
    
    location_start = de_index + 2
    location_end = rooms_idx if rooms else camere_index
    location_parts = []
    for idx in range(location_start, location_end):
        if idx < len(parts) and parts[idx] not in ('de', 'camere'):
            location_parts.append(parts[idx])
    location = '-'.join(location_parts) if location_parts else ''
    
    return {
        'rooms': rooms, 
        'location': location, 
        'location_start': location_start, 
        'location_end': location_end,
        'parts': parts
    }

slugs = [
    'casa-individuala-de-vanzare-cristian-3-camere-275564914',
    'casa-individuala-de-vanzare-brasov-exterior-est-4-camere-276255269',
    'casa-de-vanzare-brasov-craiter-4-camere-2606245',
]

for slug in slugs:
    print(f'\nSlug: {slug}')
    parts = slug.split('-')
    print(f'Parts: {parts}')
    
    result = parse_slug(slug)
    print(f'  camere at index: {result["parts"].index("camere")}')
    print(f'  Rooms (before camere): {result["rooms"]}')
    print(f'  Location start: {result["location_start"]}, end: {result["location_end"]}')
    print(f'  Range {result["location_start"]}:{result["location_end"]} = {result["parts"][result["location_start"]:result["location_end"]]}')
    print(f'  Location: {result["location"]}')
