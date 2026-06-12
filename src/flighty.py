import sqlite3
import re
import sys
import json
import subprocess
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

# Default DB path, can be overridden
FLIGHTY_DB_PATH = "/Users/Kevin/Library/Containers/com.flightyapp.flighty/Data/Documents/MainFlightyDatabase.db"

# Aircraft name mapping for common shorthands to full clean names
AIRCRAFT_NAME_MAP = {
    "B737": "Boeing 737-700",
    "B738": "Boeing 737-800",
    "738": "Boeing 737-800",
    "B739": "Boeing 737-900",
    "B37M": "Boeing 737-MAX 8",
    "B38M": "Boeing 737-MAX 8",
    "B39M": "Boeing 737-MAX 9",
    "B752": "Boeing 757-200",
    "B753": "Boeing 757-300",
    "B763": "Boeing 767-300ER",
    "B764": "Boeing 767-400ER",
    "B772": "Boeing 777-200ER",
    "B77W": "Boeing 777-300ER",
    "B788": "Boeing 787-8",
    "B789": "Boeing 787-9",
    "B78X": "Boeing 787-10",
    "A319": "Airbus A319",
    "A320": "Airbus A320",
    "A321": "Airbus A321",
    "A20N": "Airbus A320neo",
    "A21N": "Airbus A321neo",
    "A332": "Airbus A330-200",
    "A333": "Airbus A330-300",
    "A339": "Airbus A330-900neo",
    "A359": "Airbus A350-900",
    "A35K": "Airbus A350-1000",
    "A388": "Airbus A380-800",
    "E170": "Embraer E170",
    "E175": "Embraer E175",
    "E190": "Embraer E190",
    "CRJ2": "Bombardier CRJ-200",
    "CRJ7": "Bombardier CRJ-700",
    "CRJ9": "Bombardier CRJ-900",
}

def parse_flight_code(flight_code):
    """
    Parses a flight code like 'UA194' or 'UA 194' into ('UA', '194').
    """
    match = re.match(r'^([a-zA-Z]{2,3})\s*(\d+)$', flight_code.strip())
    if match:
        return match.group(1).upper(), match.group(2)
    return None, None

def format_time_12h(dt):
    """
    Formats a datetime object to 12h format like '12:30pm' or '8:15am'.
    """
    time_str = dt.strftime('%I:%M%p').lower()
    # Strip leading zero from hour if any
    if time_str.startswith('0'):
        time_str = time_str[1:]
    return time_str

def get_timezone_offset_hours(tz_name, timestamp):
    """
    Returns the timezone offset in hours at a given unix timestamp.
    """
    try:
        dt = datetime.fromtimestamp(timestamp, tz=ZoneInfo(tz_name))
        return dt.utcoffset().total_seconds() / 3600.0
    except Exception:
        return 0.0

def make_serializable(row):
    d = dict(row)
    clean = {}
    for k, v in d.items():
        if isinstance(v, bytes):
            clean[k] = v.hex()
        else:
            clean[k] = v
    return clean

def query_db_direct(db_path, airline_iata, flight_num, date_str):
    """
    Directly queries the SQLite database. This is executed in a separate short-lived subprocess
    to prevent file descriptor locks from being held in the main program during user prompt wait times.
    """
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()
    
    # We query all flights with matching airline and flight number.
    # Note that flight number in the DB might not have leading zeros, so we strip them
    # but query using the stripped integer or string.
    flight_num_stripped = str(int(flight_num))
    
    query = """
        SELECT 
            F.*,
            Dep.iata as dep_iata, Dep.name as dep_name, Dep.timeZoneIdentifier as dep_tz,
            Arr.iata as arr_iata, Arr.name as arr_name, Arr.timeZoneIdentifier as arr_tz,
            Air.iata as airline_iata, Air.name as airline_name
        FROM Flight F
        LEFT JOIN Airport Dep ON F.departureAirportId = Dep.id
        LEFT JOIN Airport Arr ON F.scheduledArrivalAirportId = Arr.id
        LEFT JOIN Airline Air ON F.airlineId = Air.id
        WHERE (Air.iata = ? OR F.airlineId = ?) AND (F.number = ? OR F.number = ?)
    """
    cursor.execute(query, (airline_iata, airline_iata, flight_num, flight_num_stripped))
    rows = cursor.fetchall()
    
    matching_flight = None
    target_date = datetime.strptime(date_str, '%Y-%m-%d').date()
    
    for row in rows:
        dep_timestamp = row['lastKnownDepartureDate']
        dep_tz = row['dep_tz'] or 'UTC'
        
        # Convert timestamp to local date of the departure airport
        try:
            dt_utc = datetime.fromtimestamp(dep_timestamp, tz=ZoneInfo('UTC'))
            dt_local = dt_utc.astimezone(ZoneInfo(dep_tz))
            local_date = dt_local.date()
            if local_date == target_date:
                matching_flight = make_serializable(row)
                break
        except Exception:
            continue
            
    conn.close()
    return matching_flight

def get_flight_from_db(db_path, airline_iata, flight_num, date_str):
    """
    Queries the SQLite database for a flight using a subprocess to prevent database locking.
    """
    import os
    script_path = os.path.abspath(__file__)
    try:
        # Run this script itself with the --query CLI arguments
        cmd = [sys.executable, script_path, "--query", db_path, airline_iata, flight_num, date_str]
        res = subprocess.run(cmd, capture_output=True, text=True)
        if res.returncode == 0 and res.stdout.strip():
            # If standard output has content, load the JSON
            return json.loads(res.stdout.strip())
    except Exception as e:
        sys.stderr.write(f"Error querying DB via subprocess: {e}\n")
    return None

def format_terminal(term):
    """
    Formats the terminal string (e.g. '1' -> 'Terminal 1', 'Main' -> 'Main Terminal')
    """
    if not term:
        return None
    term_clean = term.strip()
    if term_clean.lower() in ['main', 'central']:
        return f"{term_clean.capitalize()} Terminal"
    if 'terminal' in term_clean.lower():
        return term_clean
    return f"Terminal {term_clean}"

def get_flight(flight_number_raw, date_str, db_path=None):
    """
    Retrieves and formats flight details from the Flighty DB.
    Returns a dictionary of fields or None if the flight isn't found.
    """
    if db_path is None:
        db_path = FLIGHTY_DB_PATH
        
    airline_iata, flight_num = parse_flight_code(flight_number_raw)
    if not airline_iata or not flight_num:
        return None
        
    row = get_flight_from_db(db_path, airline_iata, flight_num, date_str)
    if not row:
        return None
        
    # Get local departure and arrival datetimes
    dep_ts = row['lastKnownDepartureDate']
    arr_ts = row['lastKnownArrivalDate']
    dep_tz = row['dep_tz'] or 'UTC'
    arr_tz = row['arr_tz'] or 'UTC'
    
    dt_dep_local = datetime.fromtimestamp(dep_ts, tz=ZoneInfo('UTC')).astimezone(ZoneInfo(dep_tz))
    dt_arr_local = datetime.fromtimestamp(arr_ts, tz=ZoneInfo('UTC')).astimezone(ZoneInfo(arr_tz))
    
    # 1. Date formatting (e.g. 'Mon 15JUL')
    # Use localized departure time for the date representation
    # Month is in uppercase (e.g. JUL)
    date_formatted = dt_dep_local.strftime('%a %d%b').upper()
    
    # 2. Time formatting (e.g. '12:30pm')
    dep_time = format_time_12h(dt_dep_local)
    
    # Next day arrival logic
    arr_time = format_time_12h(dt_arr_local)
    if dt_arr_local.date() > dt_dep_local.date():
        arr_date_prefix = dt_arr_local.strftime('%d%b').upper()
        arr_time = f"{arr_date_prefix} {arr_time}"
        
    # 3. Terminals
    dep_term = format_terminal(row['departureTerminal'])
    arr_term = format_terminal(row['arrivalTerminal'])
    
    # 4. Duration
    duration_secs = arr_ts - dep_ts
    dur_hours = duration_secs // 3600
    dur_mins = (duration_secs % 3600) // 60
    h_word = "hour" if dur_hours == 1 else "hours"
    m_word = "minute" if dur_mins == 1 else "minutes"
    duration_str = f"{dur_hours} {h_word} {dur_mins} {m_word}"
    
    # 5. Distance (Convert km to miles)
    dist_km = row['distance']
    dist_mi = round(dist_km * 0.621371)
    distance_str = f"{dist_mi:,} miles"
    
    # 6. Timezone change text
    dep_offset = get_timezone_offset_hours(dep_tz, dep_ts)
    arr_offset = get_timezone_offset_hours(arr_tz, arr_ts)
    offset_diff = arr_offset - dep_offset
    
    if offset_diff == 0:
        tz_change = "no timezone change"
    elif offset_diff > 0:
        hr_word = "hour" if int(offset_diff) == 1 else "hours"
        tz_change = f"set watches ahead {int(offset_diff)} {hr_word}"
    else:
        hr_word = "hour" if int(abs(offset_diff)) == 1 else "hours"
        tz_change = f"set watches back {int(abs(offset_diff))} {hr_word}"
        
    # 7. Aircraft complete name
    icao = row['equipmentIcao'] or ''
    plane_name = row['equipmentPlaneName'] or row['equipmentModelName'] or ''
    
    aircraft_name = AIRCRAFT_NAME_MAP.get(icao.upper()) or AIRCRAFT_NAME_MAP.get(row['equipmentIata'])
    if not aircraft_name:
        if plane_name:
            aircraft_name = plane_name
        else:
            aircraft_name = icao
            
    # 8. Meal service estimate (rule-based since it is not in the DB)
    # Shorter flights (under 300 mi) -> Refreshments
    # Transcontinental / Long haul (over 2300 mi) -> Meal
    # In between -> Food for purchase
    if dist_mi < 300:
        meal_info = "Refreshments"
    elif dist_mi > 2300:
        meal_info = "Meal"
    else:
        meal_info = "Food for purchase"
        
    return {
        'depart': row['dep_iata'],
        'arrive': row['arr_iata'],
        'dep_time': dep_time,
        'arr_time': arr_time,
        'dep_term': dep_term,
        'arr_term': arr_term,
        'duration': duration_str,
        'distance': distance_str,
        'timezone_change': tz_change,
        'aircraft': aircraft_name,
        'meal': meal_info,
        'raw_airline': airline_iata,
        'raw_icao': icao,
        'dep_ts': dep_ts,
        'arr_ts': arr_ts,
        'dep_tz': dep_tz,
        'arr_tz': arr_tz
    }

def flight_is_ready(flight_number_raw, date_str, db_path=None):
    """
    Checks if a flight is successfully imported and has key data filled out.
    """
    flight = get_flight(flight_number_raw, date_str, db_path)
    if flight and flight['dep_time'] and flight['aircraft']:
        return True
    return False

if __name__ == "__main__":
    # Support querying the DB from a subprocess
    if len(sys.argv) > 5 and sys.argv[1] == "--query":
        db_path = sys.argv[2]
        airline_iata = sys.argv[3]
        flight_num = sys.argv[4]
        date_str = sys.argv[5]
        
        res = query_db_direct(db_path, airline_iata, flight_num, date_str)
        if res:
            print(json.dumps(res))
        sys.exit(0)
