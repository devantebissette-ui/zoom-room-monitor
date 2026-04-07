import os
import requests
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv
import time

# --- LOCAL CONFIGURATION ---
load_dotenv()
ACCOUNT_ID = os.getenv("ZOOM_ACCOUNT_ID")
CLIENT_ID = os.getenv("ZOOM_CLIENT_ID")
CLIENT_SECRET = os.getenv("ZOOM_CLIENT_SECRET")

# === PATH CONFIGURATION ===
# Grabs the folder path from the .env file. If it doesn't exist, it defaults to a local "reports" folder.
OUTPUT_FOLDER = os.getenv("OUTPUT_FOLDER", "reports")

if not os.path.exists(OUTPUT_FOLDER):
    print(f"WARNING: Output folder '{OUTPUT_FOLDER}' does not exist. Attempting to create it...")
    try:
        os.makedirs(OUTPUT_FOLDER)
        print(f"SUCCESS: Created folder '{OUTPUT_FOLDER}'")
    except Exception as e:
        print(f"FATAL: Could not create folder on G: drive. Check if Google Drive is running. Error: {e}")
        OUTPUT_FOLDER = os.path.dirname(os.path.realpath(__file__))
        print(f"Fallback: Saving to local script folder: {OUTPUT_FOLDER}")

# Base API URL
BASE_URL = "https://api.zoom.us/v2"

# === MODE SETTINGS ===
MODE = "region" 
# Example pilot rooms for targeted testing
PILOT_ROOMS = ["HQ-NY-Boardroom", "HQ-NY-Room2", "HQ-LA-Conference"]
# Example region codes to filter by
TARGET_REGIONS = ["NY", "LA", "DA", "PA", "SF", "VAN", "PAR", "SEL", "SIN", "TYO"] 

# --- EXCLUSION LIST ---
# Terms to ignore (e.g., test rooms, phone booths)
EXCLUDED_TERMS = ["Phone Booth", "Test", "Do Not Use"]

# ------------- EXCEL EXPORT FUNCTION -------------

def export_to_excel(df, status_flag):
    """
    Exports the Excel report AND a status flag text file.
    status_flag should be 'CLEAN' or 'ALERT'
    """
    report_timestamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    output_filename = f"Offline_Rooms_Report_{report_timestamp}.xlsx"
    output_filepath = os.path.join(OUTPUT_FOLDER, output_filename)
    latest_filepath = os.path.join(OUTPUT_FOLDER, "Offline_Rooms_Report_Latest.xlsx")
    status_filepath = os.path.join(OUTPUT_FOLDER, "status_flag.txt")
    
    print(f"Saving report to: {output_filepath}")

    try:
        # 1. Save Excel Files
        with pd.ExcelWriter(output_filepath, engine='xlsxwriter') as writer:
            df.to_excel(writer, sheet_name="Offline_Rooms", index=False)
            format_excel(writer, df)
            
        with pd.ExcelWriter(latest_filepath, engine='xlsxwriter') as writer:
            df.to_excel(writer, sheet_name="Offline_Rooms", index=False)
            format_excel(writer, df)

        # 2. Save Status Flag (Crucial for Google Script)
        with open(status_filepath, "w") as f:
            f.write(status_flag)
                
        print(f"SUCCESS: Report saved. Status set to: {status_flag} ✅")

    except Exception as e:
        print(f"FATAL: Error writing files: {e}")

def format_excel(writer, df):
    """Helper to apply conditional formatting."""
    workbook = writer.book
    worksheet = writer.sheets['Offline_Rooms']

    # Formats
    format_red = workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006'})
    format_green = workbook.add_format({'bg_color': '#C6EFCE', 'font_color': '#006100'})
    
    health_col_idx = df.columns.get_loc("Health Status")
    health_col_letter = chr(ord('A') + health_col_idx) 
    row_count = len(df) + 1

    # Red for OFFLINE/CRITICAL, Green for ALL OK
    worksheet.conditional_format(f'{health_col_letter}2:{health_col_letter}{row_count}', 
                                 {'type': 'cell', 'criteria': 'equal to', 'value': '"OFFLINE"', 'format': format_red})
    worksheet.conditional_format(f'{health_col_letter}2:{health_col_letter}{row_count}', 
                                 {'type': 'cell', 'criteria': 'equal to', 'value': '"CRITICAL"', 'format': format_red})
    worksheet.conditional_format(f'{health_col_letter}2:{health_col_letter}{row_count}', 
                                 {'type': 'cell', 'criteria': 'equal to', 'value': '"ALL OK"', 'format': format_green})

    for i, col in enumerate(df.columns):
        width = max(len(col) + 2, (df[col].astype(str).str.len().max() or 0))
        worksheet.set_column(i, i, min(width, 40)) 

# ------------- ZOOM API FUNCTIONS -------------

def get_token():
    if not all([ACCOUNT_ID, CLIENT_ID, CLIENT_SECRET]):
        print("FATAL: Missing env variables.")
        return None
    token_url = "https://zoom.us/oauth/token"
    auth_credentials = (CLIENT_ID, CLIENT_SECRET)
    data_payload = {"grant_type": "account_credentials", "account_id": ACCOUNT_ID}
    try:
        resp = requests.post(token_url, auth=auth_credentials, data=data_payload, timeout=10)
        resp.raise_for_status()
        return resp.json().get("access_token")
    except Exception as e:
        print(f"FATAL: Token retrieval failed: {e}")
        return None

def fetch_devices(access_token):
    print("Fetching metrics...")
    rooms_data = [] 
    url = f"{BASE_URL}/metrics/zoomrooms" 
    headers = {"Authorization": f"Bearer {access_token}"}
    params = {"page_size": 300, "type": "zoomroom"} 
    while True:
        try:
            r = requests.get(url, headers=headers, params=params, timeout=30)
            if r.status_code == 429:
                time.sleep(2); continue
            r.raise_for_status()
            j = r.json()
            rooms_data.extend(j.get("zoom_rooms", []))
            if not j.get("next_page_token"): break
            params["next_page_token"] = j.get("next_page_token")
        except Exception as e:
            print(f"Error fetching metrics: {e}"); break
    return rooms_data

def get_room_details(access_token, room_id):
    url = f"{BASE_URL}/rooms/{room_id}/devices"
    headers = {"Authorization": f"Bearer {access_token}"}
    try:
        r = requests.get(url, headers=headers, params={"device_type": -1}, timeout=10)
        if r.status_code == 429: return None
        r.raise_for_status()
        data = r.json()
        if "devices" in data:
            for d in data["devices"]:
                if d.get("device_type") == "Zoom Rooms Computer": return d
            if data["devices"]: return data["devices"][0]
    except: pass
    return None 

# ------------- PROCESS -------------

def devices_to_rows(token, rooms):
    rows = []
    current_mode = MODE.lower()
    target_regions_lower = [r.lower() for r in TARGET_REGIONS]
    excluded_lower = [term.lower() for term in EXCLUDED_TERMS]
    
    print(f"\n--- PROCESSING ROOMS (Mode: {current_mode}) ---")
    
    for r in rooms:
        name = r.get("room_name", "UNKNOWN")
        loc = r.get("location", "Unknown")
        
        # Safe lower casing
        name_lower = name.lower() if name else ""
        loc_lower = loc.lower() if loc else ""
        
        # 1. EXCLUSION LOGIC
        if any(term in name_lower for term in excluded_lower):
            print(f"Skipping '{name}': Excluded Term found.")
            continue

        # 2. REGION/PILOT LOGIC
        # UPDATED: Checks BOTH Room Name AND Location for the Region string
        if current_mode == "region":
            match_found = False
            for reg in target_regions_lower:
                if reg in name_lower or reg in loc_lower:
                    match_found = True
                    break
            
            if not match_found:
                # print(f"Skipping '{name}': Not in Target Region.") # Uncomment if too noisy
                continue

        elif current_mode == "pilot":
            if name not in PILOT_ROOMS: continue

        # 3. STATUS LOGIC
        health = r.get("health", "N/A").upper()
        
        # UPDATED FILTER: Accepts 'OFFLINE' OR 'CRITICAL'
        # Zoom often flags offline rooms as 'CRITICAL' in the health field.
        if health not in ["OFFLINE", "CRITICAL"]:
            # print(f"Skipping '{name}': Status is {health}") # Uncomment if too noisy
            continue

        print(f"⚠️  KEEPING: {name} | Status: {health} | Loc: {loc}")

        hid = r.get("id")
        details = get_room_details(token, hid) if hid else None
        
        rows.append({
            "Room Name": name, "Location": loc,
            "Device Type": details.get("device_type", "Zoom Room Computer") if details else "Zoom Room Computer",
            "OS Type": details.get("device_system", "Unknown") if details else "Unknown",
            "Zoom Room App Version": details.get("app_version", "N/A") if details else "N/A",
            "Firmware Version": details.get("firmware_version", "N/A") if details else "N/A",
            "Last Seen Time (UTC)": r.get("last_start_time", "N/A"),
            "Health Status": health
        })
    return rows

# ------------- MAIN -------------

def main():
    print(f"Starting Local Automation... Output to: {OUTPUT_FOLDER}")
    token = get_token()
    if not token: return
    devices = fetch_devices(token)
    if not devices: return
        
    rows = devices_to_rows(token, devices)
    
    cols_order = ["Room Name", "Location", "Device Type", "OS Type", "Zoom Room App Version", "Firmware Version", "Last Seen Time (UTC)", "Health Status"]
    
    status_flag = "ALERT" 

    if not rows:
        print("\n--- REPORT RESULT ---")
        print("No OFFLINE/CRITICAL rooms found. Generating 'All Clear' report.")
        status_flag = "CLEAN" 
        df = pd.DataFrame([{
            "Room Name": "ALL ROOMS ONLINE", "Location": "-", "Device Type": "-", "OS Type": "-", 
            "Zoom Room App Version": "-", "Firmware Version": "-", 
            "Last Seen Time (UTC)": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "Health Status": "ALL OK"
        }])
    else:
        print(f"\n--- REPORT RESULT ---")
        print(f"Found {len(rows)} problematic rooms.")
        df = pd.DataFrame(rows)

    df = df[cols_order]
    export_to_excel(df, status_flag)

if __name__ == "__main__":
    main()