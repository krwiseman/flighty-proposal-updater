import requests
import re
from bs4 import BeautifulSoup
from lxml import etree

# Airline slug mapping keyed by IATA code
AIRLINE_SLUGS = {
    "UA": "ua-united",
    "AA": "aa-american-airlines",
    "DL": "dl-delta",
    "WN": "wn-southwest-airlines",
    "LH": "lh-lufthansa",
    "BA": "ba-british-airways",
    # Add common fallbacks
    "CL": "lh-lufthansa",
}

# Aircraft ICAO mapping to seatmaps.com slugs
AIRCRAFT_SLUGS = {
    "B737": "boeing-737-700",
    "B738": "boeing-737-800",
    "738": "boeing-737-800",
    "B739": "boeing-737-900",
    "B37M": "boeing-737-max-8",
    "B38M": "boeing-737-max-8",
    "B39M": "boeing-737-max-9",
    "B752": "boeing-757-200",
    "B753": "boeing-757-300",
    "B763": "boeing-767-300er",
    "B764": "boeing-767-400er",
    "B772": "boeing-777-200er",
    "B77W": "boeing-777-300er",
    "B788": "boeing-787-8",
    "B789": "boeing-787-9",
    "B78X": "boeing-787-10",
    "A319": "airbus-a319",
    "A320": "airbus-a320",
    "A321": "airbus-a321",
    "A20N": "airbus-a321neo", # Or a320neo, fallback
    "A21N": "airbus-a321neo",
    "A332": "airbus-a330-200",
    "A333": "airbus-a330-300",
    "A339": "airbus-a330-900neo",
    "A359": "airbus-a350-900",
    "A35K": "airbus-a350-1000",
    "A388": "airbus-a380-800",
    "E170": "embraer-e170",
    "E175": "embraer-e175",
    "E190": "embraer-e190",
    "CRJ2": "bombardier-crj-200",
    "CRJ7": "bombardier-crj-700",
    "CRJ9": "bombardier-crj-900",
}

# Namespaces for document.xml parsing
NAMESPACES = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
}

def build_seatmap_url(airline_iata, aircraft_icao):
    """
    Constructs the base seatmaps.com URL from airline IATA and aircraft ICAO.
    """
    air_slug = AIRLINE_SLUGS.get(airline_iata.upper())
    airc_slug = AIRCRAFT_SLUGS.get(aircraft_icao.upper())
    
    if not air_slug or not airc_slug:
        return None
        
    # Standard format: https://www.seatmaps.com/airlines/{airline-slug}/{aircraft-slug}/
    # Note: URL can work with or without trailing slash, let's include it.
    return f"https://www.seatmaps.com/airlines/{air_slug}/{airc_slug}/"

def scrape_economy_seating_details(url):
    """
    Fetches the seatmaps.com URL and scrapes the Economy section details:
    Pitch, Width, Recline, and Configuration layout.
    """
    headers = {
        'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
    }
    
    resp = requests.get(url, headers=headers, timeout=15)
    if resp.status_code != 200:
        raise Exception(f"Failed to load seatmaps page: HTTP {resp.status_code}")
        
    soup = BeautifulSoup(resp.text, 'html.parser')
    
    # 1. Parse details (Pitch, Width, Recline) from the Economy accordion / info-block
    pitch_val, width_val, recline_val = None, None, None
    
    # Locate Economy dt/dd accordion blocks
    economy_dd = None
    for dt in soup.find_all('dt', class_='accordion-cabin-class-item'):
        title = dt.get_text().lower()
        if 'economy' in title and 'premium' not in title:
            economy_dd = dt.find_next_sibling('dd')
            break
            
    if economy_dd:
        # Find the seat-config block inside Economy section
        config_div = economy_dd.find('div', class_='seat-config')
        if config_div:
            for item in config_div.find_all('div', class_='seat-config__item'):
                label_elem = item.find(class_='item-label')
                val_elem = item.find(class_='item-value')
                if label_elem and val_elem:
                    lbl = label_elem.get_text().strip().lower()
                    val = val_elem.get_text().strip()
                    if 'pitch' in lbl:
                        pitch_val = val
                    elif 'width' in lbl:
                        width_val = val
                    elif 'recline' in lbl:
                        recline_val = val
                        
    # Fallback to general page-wide searches if accordion extraction missed something
    if not pitch_val or not width_val:
        # Search all seat-config divs and pick the last one (which is usually economy)
        config_divs = soup.find_all('div', class_='seat-config')
        if config_divs:
            last_config = config_divs[-1]
            for item in last_config.find_all('div', class_='seat-config__item'):
                label_elem = item.find(class_='item-label')
                val_elem = item.find(class_='item-value')
                if label_elem and val_elem:
                    lbl = label_elem.get_text().strip().lower()
                    val = val_elem.get_text().strip()
                    if 'pitch' in lbl:
                        pitch_val = val
                    elif 'width' in lbl:
                        width_val = val
                    elif 'recline' in lbl:
                        recline_val = val

    # 2. Extract configuration layout by fetching the seatmap iframe content
    layout_str = None
    # Locate data-plane-id from embed modal or preview elements
    plane_id_match = re.search(r'data-plane-id="([a-f0-9]+)"', resp.text)
    if plane_id_match:
        plane_id = plane_id_match.group(1)
        iframe_url = f"https://www.seatmaps.com/seatmaps/{plane_id}.html"
        
        iframe_resp = requests.get(iframe_url, headers=headers, timeout=15)
        if iframe_resp.status_code == 200:
            iframe_soup = BeautifulSoup(iframe_resp.text, 'html.parser')
            
            # Group economy seats by row number
            rows = {}
            for div in iframe_soup.find_all('div', class_='comp-plane_seat'):
                class_list = div.get('class', [])
                # Economy seats have 'E' class or 'E3-...' class
                is_economy = 'E' in class_list or any(c.startswith('E3') for c in class_list)
                if not is_economy:
                    continue
                    
                text = div.get_text().strip()
                m = re.match(r'^(\d+)([A-Z])$', text)
                if not m:
                    continue
                row_num = int(m.group(1))
                seat_letter = m.group(2)
                
                # Parse margin-left from style attribute to get horizontal positioning coordinate
                style = div.get('style', '')
                margin_match = re.search(r'margin-left:\s*(-?\d+)px', style)
                left_match = re.search(r'\bleft:\s*(-?\d+)px', style)
                
                x_offset = None
                if margin_match:
                    x_offset = int(margin_match.group(1))
                elif left_match:
                    x_offset = int(left_match.group(1))
                    
                if x_offset is not None:
                    rows.setdefault(row_num, []).append((seat_letter, x_offset))
                    
            if rows:
                # Find rows with the maximum number of seats in Economy
                max_seats = max(len(s) for s in rows.values())
                # Use a row that has this max number of seats
                representative_row = None
                for r_num, seats in sorted(rows.items()):
                    if len(seats) == max_seats:
                        representative_row = seats
                        break
                        
                if representative_row:
                    # Sort seats in the row by x_offset
                    seats_sorted = sorted(representative_row, key=lambda x: x[1])
                    # Compute gaps between adjacent seats
                    gaps = []
                    for i in range(len(seats_sorted) - 1):
                        gap = seats_sorted[i+1][1] - seats_sorted[i][1]
                        gaps.append(gap)
                        
                    if gaps:
                        min_gap = min(gaps)
                        # An aisle is defined where the gap is >= 1.5 * min_gap
                        sections = []
                        current_section_count = 1
                        for gap in gaps:
                            if gap >= 1.5 * min_gap:
                                sections.append(current_section_count)
                                current_section_count = 1
                            else:
                                current_section_count += 1
                        sections.append(current_section_count)
                        
                        layout_str = '-'.join(str(s) for s in sections)

    # 3. Format values exactly as required
    pitch = f"{pitch_val} pitch" if pitch_val else None
    width = f"{width_val} width" if width_val else None
    
    recline = None
    if recline_val:
        # Check if recline is in degrees or inches and format
        if '°' in recline_val or 'deg' in recline_val.lower():
            recline = f"{recline_val.strip()} recline"
        else:
            # Ensure it ends with " recline
            recline = f"{recline_val.strip()} recline"
            
    layout = f"{layout_str} configuration" if layout_str else None
    
    return {
        'pitch': pitch,
        'width': width,
        'recline': recline,
        'configuration': layout
    }

def update_hyperlink(doc, segment_index, url):
    """
    Finds the seating details paragraph for segment_index (e.g. paragraph containing 'seating details' and '{N_pitch}')
    and updates its hyperlink target inside the .docx relationships file to the new scraped URL.
    """
    target_p = None
    pitch_flag = f"{{{segment_index}_pitch}}"
    aircraft_flag = f"{{{segment_index}_aircraft}}"
    
    for p in doc.paragraphs:
        # We look specifically for the paragraph that describes seating details for the segment
        if "seating details" in p.text.lower() and (pitch_flag in p.text or aircraft_flag in p.text):
            target_p = p
            break
            
    if not target_p:
        # Try fallback: look for the bookmark 'N_pitch' or 'N_aircraft' in paragraphs containing 'seating details'
        for p in doc.paragraphs:
            if "seating details" in p.text.lower():
                for bm in p._p.xpath('.//w:bookmarkStart'):
                    name = bm.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}name')
                    if name in [f"{segment_index}_pitch", f"{segment_index}_aircraft"]:
                        target_p = p
                        break
            if target_p:
                break
                
    if not target_p:
        return False
        
    # 2. Find the w:hyperlink element inside this paragraph
    hl_elems = target_p._p.xpath('.//w:hyperlink')
    if not hl_elems:
        return False
        
    hl_elem = hl_elems[0]
    r_id = hl_elem.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
    if not r_id:
        return False
        
    # 3. Update the target of this relationship in the document's rels
    if r_id in doc.part.rels:
        doc.part.rels[r_id]._target = url
        return True
        
    return False
