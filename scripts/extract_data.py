import openpyxl
import json
from datetime import datetime, timedelta
from collections import defaultdict

def excel_date_to_str(serial):
    if isinstance(serial, datetime):
        return serial.strftime('%Y-%m-%d')
    if isinstance(serial, (int, float)) and serial > 40000:
        d = datetime(1899, 12, 30) + timedelta(days=int(serial))
        return d.strftime('%Y-%m-%d')
    if isinstance(serial, str):
        for fmt in ['%m/%d/%Y', '%m/%d/%y', '%Y-%m-%d']:
            try:
                return datetime.strptime(serial.strip(), fmt).strftime('%Y-%m-%d')
            except:
                pass
    return None

def safe_int(v):
    if isinstance(v, (int, float)):
        return int(v)
    return 0

def safe_float(v):
    if isinstance(v, (int, float)):
        return float(v)
    return 0.0

# ===== FILE 1: Quarry Hauling Monitoring =====
wb1 = openpyxl.load_workbook('Quarry hauling monitoring new.xlsx', data_only=True)
ws1 = wb1['Quarry Hauling Monitoring']

hauling_data = {}
for row in range(5, 130):
    # Left side: col B=date, C=trucks, D=trucksRunning, F=screen, G=boulders, H=backfill, I=total
    date_val = ws1.cell(row, 2).value
    date_str = excel_date_to_str(date_val)
    if date_str:
        total = ws1.cell(row, 9).value
        if isinstance(total, (int, float)) and total > 0:
            hauling_data[date_str] = {
                'date': date_str,
                'trucks': safe_int(ws1.cell(row, 3).value),
                'trucksRunning': safe_int(ws1.cell(row, 4).value),
                'screenTrips': safe_int(ws1.cell(row, 6).value),
                'boulderTrips': safe_int(ws1.cell(row, 7).value),
                'backfillTrips': safe_int(ws1.cell(row, 8).value),
                'totalTrips': safe_int(total)
            }
    
    # Right side: col K=date, L=trucks, M=trucksRunning, O=screen, P=boulders, Q=backfill, R=total
    date_val2 = ws1.cell(row, 11).value
    date_str2 = excel_date_to_str(date_val2)
    if date_str2 and date_str2 not in hauling_data:
        total2 = ws1.cell(row, 18).value
        if isinstance(total2, (int, float)) and total2 > 0:
            hauling_data[date_str2] = {
                'date': date_str2,
                'trucks': safe_int(ws1.cell(row, 12).value),
                'trucksRunning': safe_int(ws1.cell(row, 13).value),
                'screenTrips': safe_int(ws1.cell(row, 15).value),
                'boulderTrips': safe_int(ws1.cell(row, 16).value),
                'backfillTrips': safe_int(ws1.cell(row, 17).value),
                'totalTrips': safe_int(total2)
            }

hauling = sorted(hauling_data.values(), key=lambda x: x['date'])
print(f"Hauling records: {len(hauling)}")

# ===== FILE 2: BTB Data (Port/Boulder deliveries) =====
wb2 = openpyxl.load_workbook('1 YEAR PERMIT (5).xlsx', data_only=True)
btb_sheets = [
    ('BTB November', 2025, 11), ('BTB DECEMBER', 2025, 12),
    ('BTB JANUARY', 2026, 1), ('BTB FEBRUARY', 2026, 2),
    ('BTB MARCH', 2026, 3), ('BTB APRIL', 2026, 4),
    ('BTB MAY', 2026, 5), ('BTB JUNE', 2026, 6), ('BTB JULY', 2026, 7)
]

btb_deliveries = []
for sheet_name, year, month in btb_sheets:
    if sheet_name not in wb2.sheetnames:
        continue
    ws = wb2[sheet_name]
    for row in ws.iter_rows(min_row=1, values_only=False):
        date_val = row[1].value if len(row) > 1 else None
        plate = row[2].value if len(row) > 2 else None
        dr = row[3].value if len(row) > 3 else None
        qty = row[4].value if len(row) > 4 else None
        
        if not plate or not dr:
            continue
        if isinstance(plate, str) and ('PLATE' in plate.upper() or 'DATE' in plate.upper()):
            continue
        
        date_str = None
        if isinstance(date_val, (int, float)) and 1 <= date_val <= 31:
            try:
                dt = datetime(year, month, int(date_val))
                date_str = dt.strftime('%Y-%m-%d')
            except ValueError:
                continue
        elif isinstance(date_val, (int, float)) and date_val > 40000:
            date_str = excel_date_to_str(date_val)
        elif isinstance(date_val, datetime):
            date_str = date_val.strftime('%Y-%m-%d')
        elif isinstance(date_val, str):
            date_str = excel_date_to_str(date_val)
        
        if not date_str:
            continue
        
        btb_deliveries.append({
            'date': date_str,
            'plateNo': str(plate).strip(),
            'drNumber': str(dr).strip(),
            'qty': int(qty) if isinstance(qty, (int, float)) else 20
        })

port_by_date = defaultdict(lambda: {'deliveries': 0, 'totalQty': 0})
for d in btb_deliveries:
    port_by_date[d['date']]['deliveries'] += 1
    port_by_date[d['date']]['totalQty'] += d['qty']
port_deliveries = [{'date': k, 'deliveries': v['deliveries'], 'totalQty': v['totalQty']} 
                   for k, v in sorted(port_by_date.items())]
print(f"BTB records: {len(btb_deliveries)}, Port dates: {len(port_deliveries)}")

# ===== FILE 3: RECLAIM Monitoring =====
wb3 = openpyxl.load_workbook('RECLAIM_Monitoring_updatedAutoRecoveredAutoRecovered_2(AutoRecovered).xlsx', data_only=True)

# PRCC from INTERNAL MONITORING FOR PRCC (better data)
ws_prcc = wb3['INTERNAL MONITORING FOR PRCC']
prcc_data = defaultdict(lambda: {'trucks': 0, 'mt': 0.0})
for row in ws_prcc.iter_rows(min_row=3, values_only=False):
    date_val = row[2].value if len(row) > 2 else None  # col C = DATE
    trucks = row[3].value if len(row) > 3 else None      # col D = # Trucks
    mt = row[4].value if len(row) > 4 else None           # col E = MT
    
    date_str = excel_date_to_str(date_val)
    if date_str and isinstance(trucks, (int, float)):
        prcc_data[date_str]['trucks'] += int(trucks)
        prcc_data[date_str]['mt'] += safe_float(mt)

# Also add from Accounting Monitoring
ws_acct = wb3['Accounting Monitoring']
for row in ws_acct.iter_rows(min_row=10, values_only=False):
    date_val = row[4].value if len(row) > 4 else None  # col E = Date
    trucks = row[5].value if len(row) > 5 else None     # col F = # truck
    mt = row[6].value if len(row) > 6 else None         # col G = MT
    
    date_str = excel_date_to_str(date_val)
    if date_str and isinstance(trucks, (int, float)):
        prcc_data[date_str]['trucks'] += int(trucks)
        prcc_data[date_str]['mt'] += safe_float(mt)

prcc_deliveries = [{'date': k, 'trucks': v['trucks'], 'mt': round(v['mt'], 2)} 
                   for k, v in sorted(prcc_data.items())]
print(f"PRCC delivery dates: {len(prcc_deliveries)}")

# Screen & Pier from Sheet2
ws_s2 = wb3['Sheet2']
screen_deliveries = []
current_date = None
screen_trips = 0
pier_trips = 0

for row in ws_s2.iter_rows(min_row=1, values_only=False):
    date_val = row[0].value if len(row) > 0 else None
    
    # Date header row (datetime or serial)
    if isinstance(date_val, datetime):
        if current_date and (screen_trips > 0 or pier_trips > 0):
            screen_deliveries.append({
                'date': current_date,
                'screenTrips': screen_trips,
                'pierTrips': pier_trips,
                'totalTrips': screen_trips + pier_trips
            })
        current_date = date_val.strftime('%Y-%m-%d')
        screen_trips = 0
        pier_trips = 0
        continue
    
    if isinstance(date_val, (int, float)) and date_val > 40000:
        if current_date and (screen_trips > 0 or pier_trips > 0):
            screen_deliveries.append({
                'date': current_date,
                'screenTrips': screen_trips,
                'pierTrips': pier_trips,
                'totalTrips': screen_trips + pier_trips
            })
        current_date = excel_date_to_str(date_val)
        screen_trips = 0
        pier_trips = 0
        continue
    
    # Summary row: col E=Screen, col F=Pier
    s = row[4].value if len(row) > 4 else None
    p = row[5].value if len(row) > 5 else None
    if isinstance(s, (int, float)) and isinstance(p, (int, float)) and (s > 0 or p > 0):
        screen_trips = int(s)
        pier_trips = int(p)

if current_date and (screen_trips > 0 or pier_trips > 0):
    screen_deliveries.append({
        'date': current_date,
        'screenTrips': screen_trips,
        'pierTrips': pier_trips,
        'totalTrips': screen_trips + pier_trips
    })

print(f"Screen delivery dates: {len(screen_deliveries)}")

# Volume Monitoring
ws_vol = wb2['Volume Monitoring']
vol_boulders = []
vol_screen = []
in_boulders = False
in_screen = False

for i, row in enumerate(ws_vol.iter_rows(min_row=1, values_only=False), 1):
    header = str(row[3].value or '')
    if 'BOULDERS' in header.upper():
        in_boulders = True
        in_screen = False
        continue
    if 'SCREEN' in header.upper():
        in_boulders = False
        in_screen = True
        continue
    
    month = row[3].value
    volume = row[4].value
    if isinstance(month, str) and isinstance(volume, (int, float)) and volume > 0:
        if in_boulders:
            vol_boulders.append({'month': month, 'volume': volume})
        elif in_screen:
            vol_screen.append({'month': month, 'volume': volume})

volume_monitoring = {'boulders': vol_boulders, 'screenLimestone': vol_screen}
print(f"Volume boulders: {len(vol_boulders)}, screen: {len(vol_screen)}")

# Plant deliveries
ws_plant = wb3['Plant 2 and Plant 1']
plant_deliveries = []
for row in ws_plant.iter_rows(min_row=1, values_only=False):
    po = row[1].value if len(row) > 1 else None
    date_val = row[2].value if len(row) > 2 else None
    trucks = row[3].value if len(row) > 3 else None
    mt = row[4].value if len(row) > 4 else None
    
    date_str = excel_date_to_str(date_val)
    if date_str and isinstance(trucks, (int, float)):
        plant_deliveries.append({
            'date': date_str,
            'po': str(po) if po else '',
            'trucks': int(trucks),
            'mt': safe_float(mt)
        })

print(f"Plant deliveries: {len(plant_deliveries)}")

# ===== OUTPUT =====
output = {
    'hauling': hauling,
    'portDeliveries': port_deliveries,
    'btbDeliveries': btb_deliveries,
    'prccDeliveries': prcc_deliveries,
    'screenDeliveries': screen_deliveries,
    'volumeMonitoring': volume_monitoring,
    'plantDeliveries': plant_deliveries
}

with open('dashboard-data.json', 'w') as f:
    json.dump(output, f, indent=2)

print(f"\nData written to dashboard-data.json")
print(f"Summary: Hauling={len(hauling)}, Port={len(port_deliveries)}, BTB={len(btb_deliveries)}, PRCC={len(prcc_deliveries)}, Screen={len(screen_deliveries)}, Plant={len(plant_deliveries)}")
