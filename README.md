# Quarry Operations Dashboard

A real-time dashboard for monitoring **Mabuhay Filcement Inc.** quarry operations including hauling trips, screen limestone deliveries, port (BTB) deliveries, and PRCC backfill monitoring.

## Features

- **Daily Total Trips** — Line chart showing screen + boulder + backfill trips per day
- **Weekly Trips** — Stacked bar chart aggregating trips by week
- **Daily Screen Limestone Trips** — Dedicated screen delivery tracking
- **Port Deliveries (BTB)** — Boulder deliveries to Mabuhay Filcement with quantity tracking
- **Monthly Volume Monitoring** — Boulders vs Screen Limestone volume comparison
- **PRCC/Backfill Deliveries** — Metric tons and truck count to PRCC
- **Trip Composition** — Stacked area chart showing screen/boulder/backfill breakdown
- **Date Range Filter** — Filter all charts by custom date range
- **KPI Cards** — Key metrics at a glance

## Live Dashboard

**[View Dashboard](https://YOUR_USERNAME.github.io/quarry-dashboard/)**

## Data Sources

The dashboard reads from 3 Excel monitoring files:

| File | Content |
|------|---------|
| `Quarry hauling monitoring new.xlsx` | Daily hauling trips (screen, boulders, backfill) |
| `1 YEAR PERMIT (5).xlsx` | BTB deliveries to port, volume monitoring |
| `RECLAIM_Monitoring_*.xlsx` | PRCC deliveries, plant deliveries, per-truck data |

## Updating Data

1. Place updated Excel files in the `Quarry/` folder
2. Run the extraction script:
   ```
   py extract_data.py
   ```
3. Re-embed data into dashboard:
   ```
   py build.py
   ```
4. Commit and push to update the live dashboard

## Local Development

Simply open `index.html` in a browser — no server required. All data is embedded in the HTML file.

## Tech Stack

- **Chart.js 4** — Interactive charts with time-series support
- **Vanilla JS** — Zero framework dependencies
- **GitHub Pages** — Free static hosting

## License

Internal use — Mabuhay Filcement Inc.
