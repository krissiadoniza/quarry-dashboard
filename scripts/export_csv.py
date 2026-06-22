"""
Export quarry data to CSV files for easy import into Google Sheets.

Run this script, then import each CSV into the corresponding Google Sheet tab:
- Hauling.csv → Hauling tab
- BTB.csv → BTB tab  
- PRCC.csv → PRCC tab
- Volume.csv → Volume tab
- Plant.csv → Plant tab
"""

import json
import csv
import os

DATA_FILE = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(__file__))), 'dashboard-data.json')
OUTPUT_DIR = os.path.join(os.path.dirname(__file__), 'csv')

def export():
    if not os.path.exists(DATA_FILE):
        print(f"Error: {DATA_FILE} not found. Run extract_data.py first.")
        return
    
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    
    with open(DATA_FILE) as f:
        data = json.load(f)
    
    # Hauling
    with open(os.path.join(OUTPUT_DIR, 'Hauling.csv'), 'w', newline='') as f:
        w = csv.writer(f)
        w.writerow(['Date', 'Trucks', 'Trucks Running', 'Screen Trips', 'Boulder Trips', 'Backfill Trips', 'Total Trips'])
        for h in data['hauling']:
            w.writerow([h['date'], h['trucks'], h['trucksRunning'], h['screenTrips'], h['boulderTrips'], h['backfillTrips'], h['totalTrips']])
    print(f"  Hauling.csv: {len(data['hauling'])} rows")
    
    # BTB
    with open(os.path.join(OUTPUT_DIR, 'BTB.csv'), 'w', newline='') as f:
        w = csv.writer(f)
        w.writerow(['Date', 'Plate No', 'DR Number', 'QTY'])
        for b in data['btbDeliveries']:
            w.writerow([b['date'], b['plateNo'], b['drNumber'], b['qty']])
    print(f"  BTB.csv: {len(data['btbDeliveries'])} rows")
    
    # PRCC
    with open(os.path.join(OUTPUT_DIR, 'PRCC.csv'), 'w', newline='') as f:
        w = csv.writer(f)
        w.writerow(['Date', 'Trucks', 'MT'])
        for p in data['prccDeliveries']:
            w.writerow([p['date'], p['trucks'], p['mt']])
    print(f"  PRCC.csv: {len(data['prccDeliveries'])} rows")
    
    # Volume
    with open(os.path.join(OUTPUT_DIR, 'Volume.csv'), 'w', newline='') as f:
        w = csv.writer(f)
        w.writerow(['Type', 'Month', 'Volume'])
        for b in data['volumeMonitoring']['boulders']:
            w.writerow(['Boulders', b['month'], b['volume']])
        for s in data['volumeMonitoring']['screenLimestone']:
            w.writerow(['Screen Limestone', s['month'], s['volume']])
    print(f"  Volume.csv: {len(data['volumeMonitoring']['boulders']) + len(data['volumeMonitoring']['screenLimestone'])} rows")
    
    # Plant
    with open(os.path.join(OUTPUT_DIR, 'Plant.csv'), 'w', newline='') as f:
        w = csv.writer(f)
        w.writerow(['Date', 'PO#', 'Trucks', 'MT'])
        for p in data['plantDeliveries']:
            w.writerow([p['date'], p['po'], p['trucks'], p['mt']])
    print(f"  Plant.csv: {len(data['plantDeliveries'])} rows")
    
    print(f"\nCSV files exported to: {OUTPUT_DIR}")
    print("\nImport these into Google Sheets:")
    print("  1. Create a new Google Sheet")
    print("  2. For each CSV: File > Import > Upload > Select the CSV")
    print("  3. Import location: Replace current sheet / Insert new sheet")
    print("  4. Name each tab: Hauling, BTB, PRCC, Volume, Plant")

if __name__ == '__main__':
    export()
