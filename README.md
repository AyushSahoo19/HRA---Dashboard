# Haul Road Gradient Analysis — Standalone Web App

A fully independent local web application for analyzing Komatsu haul truck telemetry files (`.csv`, `.xlsx`, `.xls`) and generating color-coded KML and Steep Red Segment reports with one click.

## Quick Start

### Option 1: Double-Click Launcher (Windows)
Double-click **`start_webapp.bat`** — this starts the local backend server and opens `http://127.0.0.1:5050` in your browser automatically.

### Option 2: Run from Terminal
```bash
pip install -r requirements.txt
python app.py
```
Then open **http://127.0.0.1:5050** in your browser.

## Expected Input Columns
Upload any `.csv`, `.xlsx`, or `.xls` telemetry file containing:
- `Time` (e.g., `2026-12-22 09:50:27`)
- `GPS_Latitude` (NMEA `DDMM.MMMM` such as `N2200.7872` or decimal degrees)
- `GPS_Longitude` (NMEA `DDDMM.MMMM` such as `E08526.5653` or decimal degrees)
- `GPS_Altitude` (metres)
- `Gradient_deg` (onboard inclinometer angle in degrees)

## Generated Outputs
After clicking **Run Gradient Analysis**, the app automatically detects the date from the telemetry file and generates:
1. **`Steep Red Segments(<date>).csv`** — Table of all Steep Red paths (`> 1:10` / `> 5.71°` / `> 10%`) of length `>= 24 m` labeled `S1 - S2`, `S3 - S4`, etc.
2. **`Steep Red Segments Marked(<date>).kml`** — Full color-coded haul road path with simple `S1`, `S2`, `S3`, `S4`... endpoint pins on all Steep Red paths `>= 24 m`.
3. **`Segment Paths Color Coded(<date>).kml`** — Complete color-coded segmented haul road path (`Green < 3.58°`, `Yellow 3.58°–5.71°`, `Red > 5.71°`).
4. Optional bonus downloads: styled Excel workbook (`Steep Red Segments(<date>).xlsx`) and a 3-file ZIP bundle.
