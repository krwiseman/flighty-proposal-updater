import os
import sys
import shutil
from datetime import datetime, timedelta
import re
from docx import Document
from zoneinfo import ZoneInfo
from lxml import etree

import config
from bookmarks import (
    find_flags,
    get_next_bookmark_id,
    replace_flag_with_bookmark,
    read_bookmark,
    write_bookmark,
    NAMESPACES
)
from flighty import get_flight
from add_flight import add_flight
from seatmaps import build_seatmap_url, scrape_economy_seating_details, update_hyperlink

def insert_layover_bookmark(doc, target_p, bookmark_name, value, bookmark_id):
    """
    Inserts a new paragraph directly after target_p and wraps a new run in a bookmark.
    Copies paragraph formatting and run formatting (font name/size) from target_p.
    """
    p_elem = target_p._p
    new_p_elem = etree.Element('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p')
    p_elem.addnext(new_p_elem)
    
    # Copy paragraph properties (style, formatting) from target_p
    pPr = target_p._p.find('w:pPr', NAMESPACES)
    if pPr is not None:
        new_p_elem.append(etree.fromstring(etree.tostring(pPr)))
        
    # Copy run properties (font size/style) from the first run in target_p that has properties
    rPr = None
    for r in target_p._p.xpath('.//w:r'):
        curr_rPr = r.find('w:rPr', NAMESPACES)
        if curr_rPr is not None:
            rPr = curr_rPr
            break

    # 1. Bookmark Start
    bm_start = etree.Element('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}bookmarkStart')
    bm_start.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}id', str(bookmark_id))
    bm_start.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}name', bookmark_name)
    new_p_elem.append(bm_start)
    
    # 2. Run with text
    r_val = etree.Element('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r')
    if rPr is not None:
        r_val.append(etree.fromstring(etree.tostring(rPr)))
    t_val = etree.SubElement(r_val, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')
    t_val.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    t_val.text = value
    new_p_elem.append(r_val)
    
    # 3. Bookmark End
    bm_end = etree.Element('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}bookmarkEnd')
    bm_end.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}id', str(bookmark_id))
    new_p_elem.append(bm_end)
    
    return True

MONTH_MAP = {
    'jan': 1, 'feb': 2, 'mar': 3, 'apr': 4, 'may': 5, 'jun': 6,
    'jul': 7, 'aug': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dec': 12,
    'january': 1, 'february': 2, 'march': 3, 'april': 4, 'may': 5, 'june': 6,
    'july': 7, 'august': 8, 'september': 9, 'october': 10, 'november': 11, 'december': 12
}

def parse_input_date(date_str):
    """
    Parses an input date string into YYYY-MM-DD format in a locale-independent manner.
    Handles YYYY-MM-DD, YYYY/MM/DD, DDMMM, DD MMM, MMM DD, Month DD,
    and handles strings with day-of-week prefixes (e.g. 'Mon 15JUL').
    """
    ds = date_str.strip()
    
    # 1. Try ISO formats (YYYY-MM-DD or YYYY/MM/DD)
    match = re.match(r'^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$', ds)
    if match:
        return f"{int(match.group(1)):04d}-{int(match.group(2)):02d}-{int(match.group(3)):02d}"
        
    # Remove day of week prefixes like 'Mon ', 'Monday ', 'Tues '
    clean_ds = re.sub(r'^(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*\s+', '', ds, flags=re.I).strip()
    
    # Match patterns like '26APR', '26 APR', 'APR 26', 'April 26'
    # Pattern A: DD MMM or DD Month (e.g. 26APR, 26 APR, 26 April)
    match_a = re.match(r'^(\d{1,2})\s*([a-zA-Z]+)$', clean_ds)
    # Pattern B: MMM DD or Month DD (e.g. APR 26, April 26)
    match_b = re.match(r'^([a-zA-Z]+)\s*(\d{1,2})$', clean_ds)
    
    day = None
    month_name = None
    
    if match_a:
        day = int(match_a.group(1))
        month_name = match_a.group(2).lower()
    elif match_b:
        day = int(match_b.group(2))
        month_name = match_b.group(1).lower()
        
    if day is not None and month_name in MONTH_MAP:
        month = MONTH_MAP[month_name]
        today = datetime.now()
        # Try current year
        year = today.year
        dt_this = datetime(year, month, day)
        # If the date is more than 30 days in the past, it's likely for next year
        if dt_this.date() < today.date() - timedelta(days=30):
            year += 1
        return f"{year:04d}-{month:02d}-{day:02d}"
        
    return None

class TeeLogger:
    def __init__(self, filepath):
        self.terminal = sys.stdout
        self.log = open(filepath, 'w', encoding='utf-8')
    def write(self, message):
        self.terminal.write(message)
        self.log.write(message)
        self.log.flush()
    def flush(self):
        self.terminal.flush()
        self.log.flush()
    def close(self):
        self.log.close()

def main():
    print("====================================================")
    print("Flighty to Word Document Updater starting...")
    print("====================================================")
    
    # Open native OS file picker or use command line arg
    if len(sys.argv) > 1 and os.path.exists(sys.argv[1]):
        doc_path = sys.argv[1]
        print(f"Using document from command line: {doc_path}")
    else:
        print("Opening file picker...")
        import subprocess
        script_dir = os.path.dirname(os.path.abspath(__file__))
        picker_script = os.path.join(script_dir, "file_picker.py")
        res = subprocess.run([sys.executable, picker_script], capture_output=True, text=True)
        if res.returncode == 0:
            doc_path = res.stdout.strip()
        else:
            doc_path = None
        
    if not doc_path:
        print("No document selected. Exiting.")
        sys.exit(0)
        
    # Redirect standard output and error to a log file in the same directory
    doc_dir = os.path.dirname(os.path.abspath(doc_path))
    log_path = os.path.join(doc_dir, "proposal_updater_log.txt")
    logger = TeeLogger(log_path)
    sys.stdout = logger
    sys.stderr = logger
    
    print(f"Log started on {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"Loading document: {doc_path}")
    doc = Document(doc_path)
    
    # 1. Discover all segments by scanning for input_N_flight bookmarks
    segments = []
    N = 1
    while True:
        flight_bookmark = f"input_{N}_flight"
        date_bookmark = f"input_{N}_date"
        
        flight_val = read_bookmark(doc, flight_bookmark)
        date_val = read_bookmark(doc, date_bookmark)
        
        # Stop scanning when we find no flight and no date bookmark for the next N
        if flight_val is None and date_val is None:
            break
            
        flight_clean = flight_val.strip() if flight_val else ""
        date_clean = date_val.strip() if date_val else ""
        
        # Check if flight number is incomplete (contains no digits) or placeholder
        is_incomplete = not re.search(r'\d+', flight_clean)
        
        if is_incomplete or flight_clean in ["UA", "UA 0000"]:
            # Word bookmark boundary issue fallback:
            # Find the paragraph containing the input_{N}_flight bookmark
            target_p = None
            for p in doc.paragraphs:
                for bm in p._p.xpath('.//w:bookmarkStart'):
                    name = bm.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}name')
                    if name == flight_bookmark:
                        target_p = p
                        break
                if target_p:
                    break
            
            if target_p:
                # Split paragraph by tab stops
                parts = [pt.strip() for pt in target_p.text.split('\t') if pt.strip()]
                if len(parts) >= 2:
                    date_clean = parts[0]
                    flight_clean = parts[1]
                    print(f"Segment {N}: Reconstructed flight '{flight_clean}' and date '{date_clean}' from tab-separated layout.")
                    
        if flight_clean and date_clean:
            segments.append({
                'index': N,
                'flight_raw': flight_clean,
                'date_raw': date_clean
            })
        N += 1
        
    if not segments:
        print("No flight segments discovered in the document.")
        sys.exit(0)
        
    print(f"Discovered {len(segments)} segment(s) to process.")
    
    db_path = config.FLIGHTY_DB_PATH
    
    # Create a list of warnings or logs
    warnings_list = []
    
    # Keep track of next bookmark ID to assign
    next_bm_id = get_next_bookmark_id(doc)
    
    # 2. Process each segment
    all_processed_data = {}
    for seg in segments:
        idx = seg['index']
        flight_raw = seg['flight_raw']
        date_raw = seg['date_raw']
        
        print(f"\n--- Processing Segment {idx}: {flight_raw} on {date_raw} ---")
        
        # Check for placeholder values
        if flight_raw == 'UA 0000' or '01JAN' in date_raw:
            print(f"Skipping placeholder segment {idx}.")
            continue
            
        parsed_date = parse_input_date(date_raw)
        if not parsed_date:
            print(f"Error: Could not parse date format '{date_raw}' for segment {idx}")
            warnings_list.append(f"Segment {idx}: Invalid date format '{date_raw}'")
            continue
            
        print(f"Parsed Date: {parsed_date}")
        
        # Check if flight already exists in database
        flight_data = get_flight(flight_raw, parsed_date, db_path)
        if not flight_data:
            sys.__stdout__.write(f"\n✈️ Flight {flight_raw} not found in database. To add it to the 'Flighty Sync' calendar, we need the airport codes.\n")
            
            while True:
                sys.__stdout__.write(f"Enter departure airport code (3 letters, e.g. SFO): ")
                sys.__stdout__.flush()
                dep_airport = sys.__stdin__.readline().strip().upper()
                if re.match(r'^[A-Z]{3}$', dep_airport):
                    break
                sys.__stdout__.write("Invalid code. Please enter a 3-letter IATA airport code.\n")
                sys.__stdout__.flush()
                
            while True:
                sys.__stdout__.write(f"Enter arrival airport code (3 letters, e.g. LAX): ")
                sys.__stdout__.flush()
                arr_airport = sys.__stdin__.readline().strip().upper()
                if re.match(r'^[A-Z]{3}$', arr_airport):
                    break
                sys.__stdout__.write("Invalid code. Please enter a 3-letter IATA airport code.\n")
                sys.__stdout__.flush()
            
            success = add_flight(flight_raw, parsed_date, dep_airport, arr_airport)
            if success:
                # Prompt the user in the terminal
                while True:
                    sys.__stdout__.write(f"\n👉 Please confirm: Has Flighty synced from calendar and imported {flight_raw} on {parsed_date}?\nPress Enter/Return to check database, type 'r' to restart Flighty again, or type 's' to skip this flight: ")
                    sys.__stdout__.flush()
                    ans = sys.__stdin__.readline().strip().lower()
                    if ans in ('s', 'skip'):
                        print(f"Skipping lookup for {flight_raw}.")
                        break
                    elif ans in ('r', 'restart'):
                        print("Restarting Flighty to trigger calendar import...")
                        import subprocess
                        import time
                        subprocess.run(["osascript", "-e", 'tell application "Flighty" to quit'], capture_output=True)
                        time.sleep(1.0)
                        subprocess.run(["open", "-a", "Flighty"], capture_output=True)
                        continue
                    
                    flight_data = get_flight(flight_raw, parsed_date, db_path)
                    if flight_data:
                        print(f"Flight {flight_raw} found in database!")
                        break
                    sys.__stdout__.write(f"Flight {flight_raw} still not found in database. Please check that Flighty has completed its calendar sync and try again.\n")
                    sys.__stdout__.flush()
                    
        if not flight_data:
            print(f"Warning: Could not retrieve data for flight {flight_raw} on {parsed_date}.")
            warnings_list.append(f"Segment {idx}: Flight data not found/ready for {flight_raw}")
            # If flight data is completely missing, we will wrap existing flags in bookmarks with their raw text
            flight_data = {}
            
        # Get Economy Seating details
        seating_details = {}
        if flight_data.get('raw_airline') and flight_data.get('raw_icao'):
            airline = flight_data['raw_airline']
            icao = flight_data['raw_icao']
            seatmap_url = build_seatmap_url(airline, icao)
            
            if seatmap_url:
                print(f"Building seatmap URL: {seatmap_url}")
                try:
                    scraped = scrape_economy_seating_details(seatmap_url)
                    seating_details = scraped
                    print("Scraped economy seating details successfully.")
                    
                    # Update the pre-existing hyperlink in paragraph
                    hl_updated = update_hyperlink(doc, idx, seatmap_url)
                    if hl_updated:
                        print(f"Updated seatmap hyperlink for segment {idx}.")
                    else:
                        print(f"Warning: Pre-existing hyperlink for segment {idx} not found in document.")
                except Exception as e:
                    print(f"Warning: Failed to scrape seatmap details: {e}")
                    warnings_list.append(f"Segment {idx}: Seatmap scraping failed for {seatmap_url}")
            else:
                print(f"Warning: Could not build seatmap URL for airline {airline} / aircraft {icao}")
                warnings_list.append(f"Segment {idx}: Seatmap URL mapping missing for {airline}/{icao}")
                
        # Merge flight data and seating details into a single update dict
        update_dict = {**flight_data, **seating_details}
        all_processed_data[idx] = update_dict
        
        # 3. Update the document: scan and replace flags or update existing bookmarks
        # Find all flags in document paragraphs
        doc_flags = find_flags(doc)
        
        # Identify flags that belong to this segment
        seg_flags = [f for f in doc_flags if f[3] == idx]
        
        # A list of all standard output fields for a segment
        fields_to_process = [
            'depart', 'arrive', 'dep_time', 'arr_time', 'dep_term', 'arr_term',
            'duration', 'distance', 'timezone_change', 'aircraft', 'meal',
            'pitch', 'width', 'recline', 'configuration'
        ]
        
        for field in fields_to_process:
            bookmark_name = f"{idx}_{field}"
            flag_text = f"{{{idx}_{field}}}"
            
            # Value to write
            val = update_dict.get(field)
            
            # Check if bookmark already exists
            existing_val = read_bookmark(doc, bookmark_name)
            
            if existing_val is not None:
                # Bookmark already exists, update it in-place
                if val is not None:
                    write_bookmark(doc, bookmark_name, str(val))
                else:
                    # Keep the existing text inside the bookmark (do not overwrite with empty)
                    pass
            else:
                # Bookmark doesn't exist, search for raw flag and replace it
                # Find all matching flags in the paragraphs for this field
                matched_flags = []
                for pf, raw, clean, seg_idx in seg_flags:
                    if clean == bookmark_name:
                        matched_flags.append((pf, raw))
                        
                for p_idx, (paragraph_elem, raw_flag) in enumerate(matched_flags):
                    # Standard bookmark name for first occurrence, unique suffixed name for subsequent ones
                    bm_name_to_use = bookmark_name if p_idx == 0 else f"{bookmark_name}_{p_idx+1}"
                    if val is not None:
                        replace_flag_with_bookmark(paragraph_elem._p, raw_flag, bm_name_to_use, str(val), next_bm_id)
                    else:
                        # Fallback behavior: keep the raw flag text but wrap it in a bookmark
                        replace_flag_with_bookmark(paragraph_elem._p, raw_flag, bm_name_to_use, raw_flag, next_bm_id)
                    next_bm_id += 1
                    
    # 3.5 Calculate layovers between consecutive segments on the same day
    for i in range(len(segments) - 1):
        seg = segments[i]
        next_seg = segments[i + 1]
        
        idx = seg['index']
        next_idx = next_seg['index']
        
        data = all_processed_data.get(idx)
        next_data = all_processed_data.get(next_idx)
        
        if data and next_data and 'arr_ts' in data and 'dep_ts' in next_data:
            arr_ts = data['arr_ts']
            dep_ts = next_data['dep_ts']
            arr_tz = data.get('arr_tz') or 'UTC'
            dep_tz = next_data.get('dep_tz') or 'UTC'
            
            try:
                arr_date = datetime.fromtimestamp(arr_ts, tz=ZoneInfo(arr_tz)).date()
                dep_date = datetime.fromtimestamp(dep_ts, tz=ZoneInfo(dep_tz)).date()
                
                if arr_date == dep_date:
                    layover_secs = dep_ts - arr_ts
                    if layover_secs > 0:
                        lay_hours = layover_secs // 3600
                        lay_mins = (layover_secs % 3600) // 60
                        layover_text = f"layover {lay_hours}h{lay_mins}m"
                        
                        bookmark_name = f"{idx}-{next_idx}_layover"
                        existing_val = read_bookmark(doc, bookmark_name)
                        
                        if existing_val is not None:
                            # Update existing bookmark (supports highlight on change)
                            write_bookmark(doc, bookmark_name, layover_text, highlight_if_changed=True)
                            print(f"Updated layover bookmark '{bookmark_name}' to '{layover_text}'.")
                        else:
                            # Find the paragraph for N_distance to insert after
                            target_p = None
                            target_p_idx = -1
                            dist_bookmark = f"{idx}_distance"
                            
                            for p_idx, p in enumerate(doc.paragraphs):
                                has_bm = False
                                for bm in p._p.xpath('.//w:bookmarkStart'):
                                    name = bm.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}name')
                                    if name == dist_bookmark:
                                        has_bm = True
                                        break
                                if has_bm or f"{{{idx}_distance}}" in p.text:
                                    target_p = p
                                    target_p_idx = p_idx
                                    break
                                    
                            if target_p:
                                insert_layover_bookmark(doc, target_p, bookmark_name, layover_text, next_bm_id)
                                next_bm_id += 1
                                print(f"Inserted new layover '{layover_text}' with bookmark '{bookmark_name}' after segment {idx} distance.")
                            else:
                                print(f"Warning: Could not find distance paragraph for segment {idx} to insert layover.")
            except Exception as e:
                print(f"Warning: Error calculating layover between segment {idx} and {next_idx}: {e}")

    # Save the updated document to a new file (non-destructive)
    base, ext = os.path.splitext(doc_path)
    now_str = datetime.now().strftime('%Y-%m-%d %H-%M')
    output_path = f"{base} updated {now_str}{ext}"
    print(f"\nSaving updated document to: {output_path}")
    doc.save(output_path)
    
    # 4. Print summary
    print("\n====================================================")
    print("PROPOSAL UPDATER SUMMARY:")
    print("====================================================")
    print(f"Segments processed: {len(segments)}")
    for seg in segments:
        if seg['flight_raw'] != 'UA 0000':
            print(f"  Segment {seg['index']}: {seg['flight_raw']} on {seg['date_raw']} - PROCESSED")
        else:
            print(f"  Segment {seg['index']}: Placeholder - SKIPPED")
            
    if warnings_list:
        print("\nWarnings:")
        for w in warnings_list:
            print(f"  - {w}")
    else:
        print("\nNo warnings. Success!")
    print("====================================================")
    
    # Restore stdout/stderr and close logger
    if isinstance(sys.stdout, TeeLogger):
        logger_to_close = sys.stdout
        sys.stdout = sys.__stdout__
        sys.stderr = sys.__stderr__
        logger_to_close.close()

if __name__ == '__main__':
    main()
