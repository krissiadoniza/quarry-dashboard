import json
import os

DASHBOARD_FILE = os.path.join(os.path.dirname(__file__), 'index.html')
DATA_FILE = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'Quarry', 'dashboard-data.json')

def build():
    if not os.path.exists(DATA_FILE):
        print(f"Error: {DATA_FILE} not found. Run extract_data.py first.")
        return
    
    with open(DATA_FILE) as f:
        data = json.load(f)
    
    with open(DASHBOARD_FILE, 'r') as f:
        html = f.read()
    
    minified = json.dumps(data, separators=(',', ':'))
    
    # Replace existing data
    start = html.find('const DATA = ') + len('const DATA = ')
    end = html.find(';\n\nlet charts', start)
    html = html[:start] + minified + html[end:]
    
    with open(DASHBOARD_FILE, 'w') as f:
        f.write(html)
    
    print(f"Dashboard rebuilt!")
    print(f"  Data: {len(minified):,} bytes")
    print(f"  HTML: {len(html):,} bytes")
    print(f"  Hauling records: {len(data['hauling'])}")
    print(f"  Port delivery dates: {len(data['portDeliveries'])}")
    print(f"  PRCC delivery dates: {len(data['prccDeliveries'])}")

if __name__ == '__main__':
    build()
