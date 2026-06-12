import subprocess
from flighty import parse_flight_code

def add_flight(flight_code, date_str, dep_airport="", arr_airport=""):
    """
    Creates an event in the macOS "Flighty Sync" calendar for the given flight, date, and airports.
    Returns True if successful, False otherwise.
    """
    # Parse and clean flight code
    airline, number = parse_flight_code(flight_code)
    if airline and number:
        clean_flight_code = f"{airline}{number}"
    else:
        clean_flight_code = flight_code.strip()

    # Parse date_str (YYYY-MM-DD)
    try:
        parts = date_str.split('-')
        year = int(parts[0])
        month = int(parts[1])
        day = int(parts[2])
    except Exception as e:
        print(f"Error parsing date {date_str}: {e}")
        return False

    # Build event title (summary) and location
    summary_parts = [clean_flight_code]
    location_parts = []
    
    dep_airport = dep_airport.strip().upper()
    arr_airport = arr_airport.strip().upper()
    
    if dep_airport:
        location_parts.append(dep_airport)
        if arr_airport:
            summary_parts.append(f"{dep_airport}-{arr_airport}")
            location_parts.append(arr_airport)
        else:
            summary_parts.append(dep_airport)
    
    summary = " ".join(summary_parts)
    location = " to ".join(location_parts) if location_parts else ""

    # AppleScript months are names, so we map month number to name
    months = ["January", "February", "March", "April", "May", "June", 
              "July", "August", "September", "October", "November", "December"]
    month_name = months[month - 1]
    
    # AppleScript to delete old events and create the event with a 2-hour duration in "Flighty Sync" calendar
    applescript = f"""
    tell application "Calendar"
        try
            set targetCal to first calendar whose name is "Flighty Sync"
            set eventDate to (current date)
            set year of eventDate to {year}
            set month of eventDate to {month_name}
            set day of eventDate to {day}
            set hours of eventDate to 12
            set minutes of eventDate to 0
            set seconds of eventDate to 0
            
            set startDate to eventDate
            set endDate to eventDate + (2 * hours)
            
            tell targetCal
                -- Delete any pre-existing events for this flight code on the same day to avoid duplicates
                set dayStart to eventDate
                set dayEnd to eventDate + (1 * days)
                set oldEvents to (every event whose start date is greater than or equal to dayStart and start date is less than dayEnd and summary contains "{clean_flight_code}")
                repeat with ev in oldEvents
                    delete ev
                end repeat
                
                make new event with properties {{summary:"{summary}", location:"{location}", start date:startDate, end date:endDate}}
            end tell
            quit
            return "OK"
        on error errMsg
            return errMsg
        end try
    end tell
    """
    
    print(f"Creating calendar event for '{summary}' on {date_str} in 'Flighty Sync'...")
    res = subprocess.run(["osascript", "-e", applescript], capture_output=True, text=True)
    
    # Force CalendarAgent to restart to immediately release EventKit/Calendar locks
    subprocess.run(["killall", "CalendarAgent"], capture_output=True)
    
    if res.returncode == 0 and res.stdout.strip() == "OK":
        print("Calendar event created successfully!")
        
        # Quit and restart Flighty to trigger immediate calendar sync on startup
        print("Restarting Flighty to trigger calendar import...")
        subprocess.run(["osascript", "-e", 'tell application "Flighty" to quit'], capture_output=True)
        import time
        time.sleep(1.0)
        subprocess.run(["open", "-a", "Flighty"], capture_output=True)
        
        return True
    else:
        error_msg = res.stdout.strip() if res.returncode == 0 else res.stderr.strip()
        print(f"Error creating calendar event: {error_msg}")
        return False

