# AVM Shipment Monitoring Dashboard

A portable Schneider Electric shipment and VT monitoring dashboard built with HTML, CSS, vanilla JavaScript, and Python 3. No frontend framework, Node.js, or backend framework is required.

## Open the dashboard

- **Directly:** double-click `index.html`. The imported shipment data works without a server.
- **Local server:** double-click `start_dashboard_server.bat`, then open `http://localhost:8080`.

The launcher binds only to `127.0.0.1` (loopback), so other devices on the network cannot connect. The server launcher uses the folder containing the project, including when its path contains spaces. Stop the server with Ctrl+C. Opening `index.html` directly does not start a network server.

## GitHub Actions

`.github/workflows/dashboard-checks.yml` runs Python syntax and embedded-data checks on pushes and pull requests.

## Public demo data and privacy

This repository copy contains synthetic demonstration records only. The real workbook records are kept in the local dashboard and are not included in this repository. Do not commit a locally imported `index.html` or a generated `data.json`; importing the real workbook replaces the embedded sample data with operational shipment information.

## Import shipment data

Use Python 3 to import the AVM workbook (`.xlsx`) or a compatible `.xlsb` workbook:

```text
py update_dashboard.py "C:\Users\you\Downloads\AVM LOGSHEET 2026_v2.xlsx"
```

The `.xlsx` import reads the exact `AVM - Aegistek, STL, FLEX` sheet using Python's standard library and includes Aegistek Thailand, STL TECHNOLOGY CO., LTD., and Flex Power System Technologies Limited. It maps shipment, destination, ETD/ATD/ETA/ATA, VT, work-week, and consignee fields. Other shipper tabs and records are not included in this initial dashboard dataset. `.xlsb` imports continue to use the exact worksheet name `SAMSUNG MONITORING 2026` and install `pyxlsb` automatically when it is missing.

If no path is supplied, the script prompts for one and pauses before closing. The import converts Excel serial dates to ISO dates, updates only the `const EMBEDDED_DATA` array in `index.html`, and also writes an optional `data.json` backup. The embedded array is the portable primary source, so the dashboard continues to work when `index.html` is opened directly.

The checked-in dashboard contains synthetic demonstration data. You can import the AVM workbook locally to replace it, but do not commit or publish those imported real records.

## Dashboard features

- Live visitor-local clock, responsive shipment register, sortable columns, search across shipment fields, combined status/week/consignee/destination/date filters, and pagination.
- Urgent VT classification requires a pending shipment with a valid ETA from today through eight calendar days ahead. Past dates and already transacted shipments are not urgent.
- Urgent banner, notification dropdown, KPI shortcuts, visible pending/transacted statuses, and missing-value handling.
- External web fonts are not required; system-font fallbacks are used. The header loads `se-logo.png` beside `index.html`, and the port illustration is a local project asset.

## Project files

- `index.html` — standalone dashboard and embedded shipment data.
- `update_dashboard.py` — `.xlsb` importer and optional JSON exporter.
- `.github/workflows/dashboard-checks.yml` — local GitHub Actions validation workflow.
- `start_dashboard_server.bat` — loopback-only local HTTP server launcher.
- `se-logo.png` — local Schneider Electric-inspired brand mark.
- `Images/port-illustration.svg` — local dashboard illustration.
- `data.json` — optional import backup; not required for direct file operation.
