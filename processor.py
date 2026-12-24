"""
processor.py
============
Self-contained Haul Road Gradient Analysis engine for the standalone web app.
Supports uploaded telemetry files in CSV (.csv) or Excel (.xlsx / .xls) format.

Outputs (named with the inferred dataset date, e.g. 22-12-2026):
  1. Steep Red Segments(<date>).csv
  2. Steep Red Segments Marked(<date>).kml
  3. Segment Paths Color Coded(<date>).kml
  (+ optional styled Excel workbook: Steep Red Segments(<date>).xlsx)

Gradient Thresholds:
  - Green  (< 1:16 | < 3.58 deg | <= 6.25%)
  - Yellow (1:16 to 1:10 | 3.58 deg to 5.71 deg | 6.25% to 10.0%)
  - Red    (> 1:10 | > 5.71 deg | > 10.0%)
"""

import csv
import math
import os
import re
import zipfile
from datetime import datetime
from pyproj import Transformer
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────────────────────────────────────
# Configuration
# ─────────────────────────────────────────────────────────────────────────────
DEFAULT_MIN_RED_LENGTH_M = 24.0
DEG_YELLOW_THRESHOLD     = 3.58    # 1:16 (6.25%)
DEG_RED_THRESHOLD        = 5.71    # 1:10 (10.0%)

# Elevation-based KIM parameters (for secondary sheet in Excel workbook)
MIN_STEP_DISTANCE_M      = 5.0
MAX_DISTANCE_GAP_M       = 150.0
MAX_TIME_GAP_SECONDS     = 180
SMOOTHING_WINDOW_SIZE    = 3
CLIMB_GRADIENT_THRESHOLD = 0.02
UTM_ZONE                 = 45

_TO_UTM = Transformer.from_crs("EPSG:4326", f"EPSG:{32600 + UTM_ZONE}", always_xy=True)


# ─────────────────────────────────────────────────────────────────────────────
# Parsing Helpers
# ─────────────────────────────────────────────────────────────────────────────
def parse_coordinate(coord_val) -> float | None:
    """Parse NMEA coordinate (e.g. N2200.7872 / E08526.5653) or decimal degrees."""
    if coord_val is None or (isinstance(coord_val, float) and math.isnan(coord_val)):
        return None
    s = str(coord_val).strip()
    if not s:
        return None

    # Already numeric decimal degrees?
    try:
        val = float(s)
        if -180.0 <= val <= 180.0:
            return val
    except ValueError:
        pass

    # NMEA DDMM.MMMM / DDDMM.MMMM format with N/S/E/W prefix
    if len(s) < 4:
        return None
    direction = s[0].upper()
    if direction not in ("N", "S", "E", "W"):
        return None
    value_str = s[1:]
    dot_index = value_str.find(".")
    if dot_index < 2:
        return None
    try:
        degrees = float(value_str[:dot_index - 2])
        minutes = float(value_str[dot_index - 2:])
        dec = degrees + (minutes / 60.0)
        return -dec if direction in ("S", "W") else dec
    except ValueError:
        return None


def parse_clean_float(val) -> float | None:
    """Clean NMEA string artifacts (e.g. '700.$GPGGA') and return float."""
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    clean = str(val).strip().split("$")[0].strip()
    if not clean:
        return None
    try:
        return float(clean)
    except ValueError:
        return None


def parse_timestamp(val) -> datetime | None:
    """Parse timestamp string or Excel/pandas datetime object."""
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    if isinstance(val, datetime):
        return val
    if hasattr(val, "to_pydatetime"):
        try:
            return val.to_pydatetime()
        except Exception:
            pass
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return None
    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M:%S.%f",
        "%d-%m-%Y %H:%M:%S",
        "%d/%m/%Y %H:%M:%S",
        "%m/%d/%Y %H:%M:%S",
        "%Y/%m/%d %H:%M:%S",
    ):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    try:
        dt = pd.to_datetime(s, errors="coerce")
        if pd.notna(dt):
            return dt.to_pydatetime()
    except Exception:
        pass
    return None


def infer_shift(dt: datetime) -> str:
    h = dt.hour
    if 6 <= h < 14:
        return "Shift 1 (06:00–14:00)"
    elif 14 <= h < 22:
        return "Shift 2 (14:00–22:00)"
    return "Shift 3 (22:00–06:00)"


def haversine(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    R = 6371000.0
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lon2 - lon1)
    a = (
        math.sin(dphi / 2) ** 2
        + math.cos(phi1) * math.cos(phi2) * math.sin(dlambda / 2) ** 2
    )
    return 2 * R * math.atan2(math.sqrt(a), math.sqrt(1 - a))


def _dist_utm(n1: float, e1: float, n2: float, e2: float) -> float:
    return math.hypot(n2 - n1, e2 - e1)


def get_inclinometer_category(grad_deg: float) -> tuple[str, str]:
    g = abs(grad_deg)
    if g < DEG_YELLOW_THRESHOLD:
        return "Green", "#greenLine"
    elif g <= DEG_RED_THRESHOLD:
        return "Yellow", "#yellowLine"
    return "Red", "#redLine"


# ─────────────────────────────────────────────────────────────────────────────
# 1. Load Telemetry File (.csv, .xlsx, .xls)
# ─────────────────────────────────────────────────────────────────────────────
def _read_rows(file_path: str) -> tuple[list[dict], list[str]]:
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".csv":
        rows = []
        with open(file_path, "r", encoding="utf-8", errors="replace") as f:
            reader = csv.DictReader(f)
            headers = list(reader.fieldnames or [])
            for row in reader:
                rows.append(row)
        return rows, headers
    elif ext in (".xlsx", ".xls"):
        df = pd.read_excel(file_path, dtype=object)
        headers = [str(c).strip() for c in df.columns]
        df.columns = headers
        return df.to_dict(orient="records"), headers
    else:
        raise ValueError(f"Unsupported file format '{ext}'. Please upload a .csv, .xlsx, or .xls file.")


def load_telemetry_points(file_path: str) -> tuple[list[dict], dict]:
    raw_rows, headers = _read_rows(file_path)

    required_cols = {"GPS_Latitude", "GPS_Longitude", "Gradient_deg"}
    missing = required_cols - set(headers)
    if missing:
        raise ValueError(
            f"Missing required column(s): {', '.join(sorted(missing))}. "
            f"Expected haul truck telemetry format with Time, GPS_Latitude, GPS_Longitude, GPS_Altitude, and Gradient_deg."
        )

    points = []
    skipped = 0
    nmea_artifacts = 0
    glitch_rows = 0

    for i, row in enumerate(raw_rows):
        lat = parse_coordinate(row.get("GPS_Latitude"))
        lon = parse_coordinate(row.get("GPS_Longitude"))
        if lat is None or lon is None:
            skipped += 1
            continue

        alt_raw = str(row.get("GPS_Altitude") or "")
        if "$" in alt_raw:
            nmea_artifacts += 1
        z = parse_clean_float(alt_raw)
        if z is None:
            z = 0.0

        grad_deg = parse_clean_float(row.get("Gradient_deg"))
        if grad_deg is None:
            grad_deg = 0.0
        if abs(grad_deg) > 45.0:
            glitch_rows += 1

        speed_kmh = parse_clean_float(row.get("GPS_Speed")) or 0.0
        ts = parse_timestamp(row.get("Time"))
        time_str = ts.strftime("%Y-%m-%d %H:%M:%S") if ts else str(row.get("Time") or "").strip()

        e, n = _TO_UTM.transform(lon, lat)
        color, style = get_inclinometer_category(grad_deg)

        points.append({
            "idx":      i,
            "ts":       ts,
            "time":     time_str,
            "lat":      lat,
            "lon":      lon,
            "e":        round(e, 3),
            "n":        round(n, 3),
            "z":        z,
            "grad_deg": grad_deg,
            "speed":    speed_kmh,
            "color":    color,
            "style":    style,
        })

    if len(points) < 2:
        raise ValueError("Not enough valid GPS points found in the uploaded file to perform gradient analysis.")

    valid_ts = [p["ts"] for p in points if p["ts"] is not None]
    if valid_ts:
        start_dt = min(valid_ts)
        end_dt = max(valid_ts)
        date_str = start_dt.strftime("%d-%m-%Y")
        shift_str = infer_shift(start_dt)
        time_window = f"{start_dt.strftime('%Y-%m-%d %H:%M:%S')} to {end_dt.strftime('%H:%M:%S')}"
    else:
        date_str = datetime.now().strftime("%d-%m-%Y")
        shift_str = "Unknown"
        time_window = "N/A"

    alts = [p["z"] for p in points]
    speeds = [p["speed"] for p in points if 0.0 <= p["speed"] < 150.0]

    meta = {
        "total_rows":     len(raw_rows),
        "valid_points":   len(points),
        "skipped_rows":   skipped,
        "nmea_artifacts": nmea_artifacts,
        "glitch_rows":    glitch_rows,
        "date_str":       date_str,
        "shift":          shift_str,
        "time_window":    time_window,
        "alt_min":        round(min(alts), 1) if alts else 0.0,
        "alt_max":        round(max(alts), 1) if alts else 0.0,
        "alt_mean":       round(sum(alts) / len(alts), 1) if alts else 0.0,
        "speed_mean":     round(sum(speeds) / len(speeds), 2) if speeds else 0.0,
        "green_pts":      sum(1 for p in points if p["color"] == "Green"),
        "yellow_pts":     sum(1 for p in points if p["color"] == "Yellow"),
        "red_pts":        sum(1 for p in points if p["color"] == "Red"),
    }
    return points, meta


# ─────────────────────────────────────────────────────────────────────────────
# 2. Segmentation Logic (Inclinometer & Elevation)
# ─────────────────────────────────────────────────────────────────────────────
def extract_inclinometer_segments(points: list[dict], min_red_length_m: float) -> tuple[list, list]:
    all_segments = []
    cur = [points[0]]
    for p in points[1:]:
        if p["color"] == cur[-1]["color"]:
            cur.append(p)
        else:
            all_segments.append(cur)
            cur = [p]
    all_segments.append(cur)

    red_24m = []
    seg_counter = 1
    for seg in all_segments:
        if seg[0]["color"] != "Red":
            continue

        dist_m = sum(
            haversine(seg[j]["lat"], seg[j]["lon"], seg[j + 1]["lat"], seg[j + 1]["lon"])
            for j in range(len(seg) - 1)
        )
        if dist_m < min_red_length_m:
            continue

        start_marker = f"S{2 * seg_counter - 1}"
        end_marker   = f"S{2 * seg_counter}"
        interval_str = f"{start_marker} - {end_marker}"

        grads           = [p["grad_deg"] for p in seg]
        avg_grad_signed = sum(grads) / len(grads)
        avg_grad_abs    = sum(abs(g) for g in grads) / len(grads)

        tan_val   = math.tan(math.radians(avg_grad_abs))
        ratio_val = (1.0 / tan_val) if tan_val > 1e-6 else 0.0
        pct_val   = tan_val * 100.0

        red_24m.append({
            "sno":             seg_counter,
            "interval":        interval_str,
            "start_marker":    start_marker,
            "end_marker":      end_marker,
            "distance_m":      round(dist_m, 2),
            "grad_ratio":      f"1:{ratio_val:.2f}",
            "grad_deg_abs":    round(avg_grad_abs, 2),
            "grad_deg_signed": round(avg_grad_signed, 2),
            "grad_percent":    round(pct_val, 2),
            "start_time":      seg[0]["time"],
            "end_time":        seg[-1]["time"],
            "start_pt":        seg[0],
            "end_pt":          seg[-1],
            "points":          seg,
        })
        seg_counter += 1

    return all_segments, red_24m


def extract_elevation_red_24m(points: list[dict], min_red_length_m: float) -> list:
    if not points:
        return []

    moving = [points[0]]
    for p in points[1:]:
        if _dist_utm(moving[-1]["n"], moving[-1]["e"], p["n"], p["e"]) >= MIN_STEP_DISTANCE_M:
            moving.append(p)

    paths, cur_path = [], []
    for p in moving:
        if not cur_path:
            cur_path.append(p)
            continue
        prev = cur_path[-1]
        d = _dist_utm(prev["n"], prev["e"], p["n"], p["e"])
        dt = (p["ts"] - prev["ts"]).total_seconds() if (p["ts"] and prev["ts"]) else 0.0
        if d > MAX_DISTANCE_GAP_M or (dt > MAX_TIME_GAP_SECONDS and dt < 86400):
            if len(cur_path) > 1:
                paths.append(cur_path)
            cur_path = [p]
        else:
            cur_path.append(p)
    if len(cur_path) > 1:
        paths.append(cur_path)

    red_24m = []
    seg_counter = 1

    for raw_path in paths:
        smoothed, win = [], []
        for p in raw_path:
            win.append(p["z"])
            if len(win) > SMOOTHING_WINDOW_SIZE:
                win.pop(0)
            q = p.copy()
            q["z_s"] = sum(win) / len(win)
            smoothed.append(q)

        if len(smoothed) < 2:
            continue
        segs = []
        cur = {"type": "UNKNOWN", "points": [smoothed[0]]}
        for i in range(1, len(smoothed)):
            p1, p2 = smoothed[i - 1], smoothed[i]
            d = _dist_utm(p1["n"], p1["e"], p2["n"], p2["e"])
            dz = abs(p2["z_s"] - p1["z_s"])
            g = dz / d if d > 0 else 0.0
            st = "ELEVATION" if g > CLIMB_GRADIENT_THRESHOLD else "PLAN"
            if cur["type"] == "UNKNOWN":
                cur["type"] = st
            if st != cur["type"]:
                segs.append(cur)
                cur = {"type": st, "points": [p1, p2]}
            else:
                cur["points"].append(p2)
        segs.append(cur)

        for seg in segs:
            if seg["type"] != "ELEVATION":
                continue
            pts = seg["points"]
            if len(pts) < 2:
                continue
            total_dist = sum(
                _dist_utm(pts[k - 1]["n"], pts[k - 1]["e"], pts[k]["n"], pts[k]["e"])
                for k in range(1, len(pts))
            )
            total_dz = sum(abs(pts[k]["z_s"] - pts[k - 1]["z_s"]) for k in range(1, len(pts)))
            avg_grad = total_dz / total_dist if total_dist > 0 else 0.0

            if avg_grad <= 0.10 or total_dist < min_red_length_m:
                continue

            start_marker = f"S{2 * seg_counter - 1}"
            end_marker   = f"S{2 * seg_counter}"
            interval_str = f"{start_marker} - {end_marker}"

            deg_val   = math.degrees(math.atan(avg_grad))
            ratio_val = 1.0 / avg_grad if avg_grad > 0 else 0.0
            pct_val   = avg_grad * 100.0
            net_dz    = pts[-1]["z_s"] - pts[0]["z_s"]

            red_24m.append({
                "sno":             seg_counter,
                "interval":        interval_str,
                "start_marker":    start_marker,
                "end_marker":      end_marker,
                "distance_m":      round(total_dist, 2),
                "grad_ratio":      f"1:{ratio_val:.2f}",
                "grad_deg_abs":    round(deg_val, 2),
                "grad_deg_signed": round(deg_val if net_dz >= 0 else -deg_val, 2),
                "grad_percent":    round(pct_val, 2),
                "start_time":      pts[0]["time"],
                "end_time":        pts[-1]["time"],
                "start_pt":        pts[0],
                "end_pt":          pts[-1],
                "points":          pts,
            })
            seg_counter += 1

    return red_24m


# ─────────────────────────────────────────────────────────────────────────────
# 3. KML Writers
# ─────────────────────────────────────────────────────────────────────────────
KML_STYLE_BLOCK = """    <Style id="greenLine">
      <LineStyle>
        <color>ff00ff00</color>
        <width>4</width>
      </LineStyle>
    </Style>
    <Style id="yellowLine">
      <LineStyle>
        <color>ff00ffff</color>
        <width>4</width>
      </LineStyle>
    </Style>
    <Style id="redLine">
      <LineStyle>
        <color>ff0000ff</color>
        <width>4</width>
      </LineStyle>
    </Style>
"""


def write_segment_paths_color_coded_kml(all_segments: list, out_path: str, date_str: str):
    """Generates Segment Paths Color Coded(<date>).kml (matching segmented_path_color_coded.kml)."""
    with open(out_path, "w", encoding="utf-8") as kml_out:
        kml_out.write(f"""<?xml version="1.0" encoding="UTF-8"?>
<kml xmlns="http://www.opengis.net/kml/2.2">
  <Document>
    <name>Segment Paths Color Coded ({date_str})</name>
{KML_STYLE_BLOCK}
""")
        for i, seg in enumerate(all_segments):
            start_label  = f"S{i + 1}"
            end_label    = f"S{i + 2}"
            segment_name = f"{start_label} to {end_label}"
            color        = seg[0]["color"]
            style        = seg[0]["style"]
            start_p, end_p = seg[0], seg[-1]

            grads    = [p["grad_deg"] for p in seg]
            avg_grad = sum(grads) / len(grads)
            dist = sum(
                haversine(seg[j]["lat"], seg[j]["lon"], seg[j + 1]["lat"], seg[j + 1]["lon"])
                for j in range(len(seg) - 1)
            )
            abs_avg = abs(avg_grad)
            tan_val = math.tan(math.radians(abs_avg))
            avg_ratio_str = f"1:{(1.0 / tan_val):.2f}" if abs_avg > 0.01 and tan_val > 1e-6 else "Flat"
            avg_percent = tan_val * 100.0

            kml_coords = []
            if i > 0:
                prev_end = all_segments[i - 1][-1]
                kml_coords.append(f"{prev_end['lon']},{prev_end['lat']},0")
            kml_coords.extend([f"{p['lon']},{p['lat']},0" for p in seg])
            coords_str = "\n".join(kml_coords)

            description = (
                f"Segment: {segment_name} ({color})<br/>"
                f"Time: {start_p['time']} – {end_p['time']}<br/>"
                f"Distance: {dist:.1f} m<br/>"
                f"Avg Gradient: {avg_grad:.2f}° ({avg_ratio_str} | {avg_percent:.1f}%)"
            )

            kml_out.write(f"""    <Placemark>
      <name>{segment_name} ({color})</name>
      <description><![CDATA[{description}]]></description>
      <styleUrl>{style}</styleUrl>
      <LineString>
        <tessellate>1</tessellate>
        <coordinates>
{coords_str}
        </coordinates>
      </LineString>
    </Placemark>
""")
        kml_out.write("  </Document>\n</kml>\n")


def write_steep_red_marked_kml(all_segments: list, inc_red_24m: list, out_path: str, date_str: str):
    """Generates Steep Red Segments Marked(<date>).kml (matching Steep_Red_Segments_24m_Marked.kml)."""
    red_lookup = {r["start_pt"]["idx"]: r for r in inc_red_24m}

    with open(out_path, "w", encoding="utf-8") as f:
        f.write(f"""<?xml version="1.0" encoding="UTF-8"?>
<kml xmlns="http://www.opengis.net/kml/2.2">
  <Document>
    <name>Steep Red Segments Marked ({date_str})</name>
{KML_STYLE_BLOCK}
""")
        for i, seg in enumerate(all_segments):
            col = seg[0]["color"]
            style_id = seg[0]["style"]
            kml_coords = []
            if i > 0:
                prev_end = all_segments[i - 1][-1]
                kml_coords.append(f"{prev_end['lon']},{prev_end['lat']},0")
            kml_coords.extend([f"{p['lon']},{p['lat']},0" for p in seg])
            if len(kml_coords) < 2:
                continue
            coords_str = "\n          ".join(kml_coords)

            matched_red = red_lookup.get(seg[0]["idx"])
            if matched_red:
                s = matched_red
                desc = (
                    f"Segment: {s['interval']}<br/>"
                    f"Distance: {s['distance_m']:.2f} m<br/>"
                    f"Gradient (Ratio): {s['grad_ratio']}<br/>"
                    f"Gradient (Degree): {s['grad_deg_abs']:.2f}° (Signed: {s['grad_deg_signed']:.2f}°)<br/>"
                    f"Gradient (%): {s['grad_percent']:.2f}%<br/>"
                    f"Time: {s['start_time']} - {s['end_time']}"
                )
                f.write(f"""    <Placemark>
      <name>{s['interval']}</name>
      <description><![CDATA[{desc}]]></description>
      <styleUrl>#redLine</styleUrl>
      <LineString>
        <tessellate>1</tessellate>
        <coordinates>
          {coords_str}
        </coordinates>
      </LineString>
    </Placemark>
    <Placemark>
      <name>{s['start_marker']}</name>
      <Point>
        <coordinates>{s['start_pt']['lon']},{s['start_pt']['lat']},0</coordinates>
      </Point>
    </Placemark>
    <Placemark>
      <name>{s['end_marker']}</name>
      <Point>
        <coordinates>{s['end_pt']['lon']},{s['end_pt']['lat']},0</coordinates>
      </Point>
    </Placemark>\n""")
            else:
                f.write(f"""    <Placemark>
      <name>Path ({col})</name>
      <styleUrl>{style_id}</styleUrl>
      <LineString>
        <tessellate>1</tessellate>
        <coordinates>
          {coords_str}
        </coordinates>
      </LineString>
    </Placemark>\n""")

        f.write("  </Document>\n</kml>\n")


# ─────────────────────────────────────────────────────────────────────────────
# 4. CSV & Excel Report Writers
# ─────────────────────────────────────────────────────────────────────────────
SUMMARY_HEADERS = [
    "S.No.",
    "Segment Interval",
    "Distance (m)",
    "Gradient (Ratio)",
    "Gradient (Degree)",
    "Signed Angle (°)",
    "Gradient (%)",
    "Start Time",
    "End Time",
    "Start Coordinates (Lat, Lon)",
    "End Coordinates (Lat, Lon)",
]


def _segments_to_summary_rows(seg_list: list) -> list[dict]:
    rows = []
    for s in seg_list:
        p0, p1 = s["start_pt"], s["end_pt"]
        rows.append({
            "S.No.":                        s["sno"],
            "Segment Interval":             s["interval"],
            "Distance (m)":                 s["distance_m"],
            "Gradient (Ratio)":             s["grad_ratio"],
            "Gradient (Degree)":            f"{s['grad_deg_abs']:.2f}°",
            "Signed Angle (°)":             f"{s['grad_deg_signed']:.2f}°",
            "Gradient (%)":                 f"{s['grad_percent']:.2f}%",
            "Start Time":                   s["start_time"],
            "End Time":                     s["end_time"],
            "Start Coordinates (Lat, Lon)": f"{p0['lat']:.6f}, {p0['lon']:.6f}",
            "End Coordinates (Lat, Lon)":   f"{p1['lat']:.6f}, {p1['lon']:.6f}",
        })
    return rows


def _populate_sheet(ws, rows: list[dict]):
    header_fill = PatternFill("solid", fgColor="C00000")
    alt_fill    = PatternFill("solid", fgColor="FFF0F0")
    white_fill  = PatternFill("solid", fgColor="FFFFFF")
    header_font = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
    bold_font   = Font(bold=True, color="000000", name="Calibri", size=10)
    cell_font   = Font(name="Calibri", size=10)
    center      = Alignment(horizontal="center", vertical="center")
    border      = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"),  bottom=Side(style="thin"),
    )

    ws.append(SUMMARY_HEADERS)
    for col_idx in range(1, len(SUMMARY_HEADERS) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = center
        c.border = border
    ws.row_dimensions[1].height = 24

    for r_idx, row in enumerate(rows, start=2):
        fill = alt_fill if r_idx % 2 == 0 else white_fill
        for c_idx, key in enumerate(SUMMARY_HEADERS, start=1):
            c = ws.cell(row=r_idx, column=c_idx, value=row[key])
            c.fill = fill
            c.font = bold_font if key in ("Segment Interval", "Distance (m)", "Gradient (Ratio)", "Gradient (Degree)") else cell_font
            c.alignment = center
            c.border = border
        ws.row_dimensions[r_idx].height = 20

    for col_idx, h in enumerate(SUMMARY_HEADERS, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = max([len(h)] + [len(str(r[h])) for r in rows]) if rows else len(h)
        ws.column_dimensions[col_letter].width = min(max_len + 5, 38)

    ws.freeze_panes = "A2"


def write_reports(inc_red_24m: list, elev_red_24m: list, csv_path: str, xlsx_path: str) -> list[dict]:
    inc_rows  = _segments_to_summary_rows(inc_red_24m)
    elev_rows = _segments_to_summary_rows(elev_red_24m)

    # 1. Primary CSV output: Steep Red Segments(<date>).csv
    df = pd.DataFrame(inc_rows, columns=SUMMARY_HEADERS)
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")

    # 2. Bonus styled Excel workbook: Steep Red Segments(<date>).xlsx
    wb = Workbook()
    ws_inc = wb.active
    ws_inc.title = "Inclinometer_Red_24m_Plus"
    _populate_sheet(ws_inc, inc_rows)

    ws_elev = wb.create_sheet("Elevation_Red_24m_Plus")
    _populate_sheet(ws_elev, elev_rows)

    wb.save(xlsx_path)
    return inc_rows


# ─────────────────────────────────────────────────────────────────────────────
# 5. Main Entry Point Called by Flask Backend
# ─────────────────────────────────────────────────────────────────────────────
def process_telemetry_file(
    input_path: str,
    output_dir: str,
    min_red_length_m: float = DEFAULT_MIN_RED_LENGTH_M,
) -> dict:
    """
    Runs the complete gradient analysis pipeline on an uploaded CSV or Excel file.
    Returns metadata, preview rows, and exact output filenames.
    """
    os.makedirs(output_dir, exist_ok=True)

    points, meta = load_telemetry_points(input_path)
    date_str = meta["date_str"]
    safe_date = re.sub(r"[^0-9A-Za-z._-]", "-", date_str)

    all_inc_segments, inc_red_24m = extract_inclinometer_segments(points, min_red_length_m)
    elev_red_24m = extract_elevation_red_24m(points, min_red_length_m)

    # Exact requested output filenames
    csv_filename        = f"Steep Red Segments({safe_date}).csv"
    marked_kml_filename = f"Steep Red Segments Marked({safe_date}).kml"
    coded_kml_filename  = f"Segment Paths Color Coded({safe_date}).kml"
    xlsx_filename       = f"Steep Red Segments({safe_date}).xlsx"
    zip_filename        = f"Haul Road Gradient Outputs({safe_date}).zip"

    csv_path        = os.path.join(output_dir, csv_filename)
    marked_kml_path = os.path.join(output_dir, marked_kml_filename)
    coded_kml_path  = os.path.join(output_dir, coded_kml_filename)
    xlsx_path       = os.path.join(output_dir, xlsx_filename)
    zip_path        = os.path.join(output_dir, zip_filename)

    summary_rows = write_reports(inc_red_24m, elev_red_24m, csv_path, xlsx_path)
    write_steep_red_marked_kml(all_inc_segments, inc_red_24m, marked_kml_path, safe_date)
    write_segment_paths_color_coded_kml(all_inc_segments, coded_kml_path, safe_date)

    # Bundle the 3 primary outputs into a convenient ZIP archive
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(csv_path, arcname=csv_filename)
        zf.write(marked_kml_path, arcname=marked_kml_filename)
        zf.write(coded_kml_path, arcname=coded_kml_filename)

    total_red_dist = round(sum(s["distance_m"] for s in inc_red_24m), 2)
    max_deg = max((s["grad_deg_abs"] for s in inc_red_24m), default=0.0)
    steepest_ratio = (
        min(inc_red_24m, key=lambda s: float(s["grad_ratio"].split(":")[1]))["grad_ratio"]
        if inc_red_24m else "N/A"
    )

    # Exact KML polylines for interactive Google Map plotting
    red_lookup = {r["start_pt"]["idx"]: r for r in inc_red_24m}
    kml_segments = []
    for i, seg in enumerate(all_inc_segments):
        coords = []
        if i > 0:
            prev_end = all_inc_segments[i - 1][-1]
            coords.append([round(prev_end["lat"], 6), round(prev_end["lon"], 6)])
        coords.extend([[round(p["lat"], 6), round(p["lon"], 6)] for p in seg])
        if len(coords) < 2:
            continue
        matched = red_lookup.get(seg[0]["idx"])
        entry = {
            "color": seg[0]["color"],
            "coords": coords,
        }
        if matched:
            entry["is_red_24m"] = True
            entry["interval"]   = matched["interval"]
            entry["distance_m"] = matched["distance_m"]
            entry["grad_ratio"] = matched["grad_ratio"]
            entry["grad_deg"]   = matched["grad_deg_abs"]
            entry["start_time"] = matched["start_time"]
            entry["end_time"]   = matched["end_time"]
        kml_segments.append(entry)

    # Lightweight downsampled route preview (<= 900 points) for capsule chart
    step = max(1, len(points) // 900)
    track_preview = [
        {
            "lat": round(p["lat"], 6),
            "lon": round(p["lon"], 6),
            "color": p["color"],
            "alt": round(p["z"], 1),
            "grad": round(p["grad_deg"], 1),
        }
        for p in points[::step]
    ]
    markers_preview = [
        {
            "interval": s["interval"],
            "start_marker": s["start_marker"],
            "end_marker": s["end_marker"],
            "start_lat": round(s["start_pt"]["lat"], 6),
            "start_lon": round(s["start_pt"]["lon"], 6),
            "end_lat": round(s["end_pt"]["lat"], 6),
            "end_lon": round(s["end_pt"]["lon"], 6),
            "distance_m": s["distance_m"],
            "grad_ratio": s["grad_ratio"],
            "grad_deg": s["grad_deg_abs"],
            "start_time": s["start_time"],
            "end_time": s["end_time"],
            "coords": [[round(p["lat"], 6), round(p["lon"], 6)] for p in s["points"]],
        }
        for s in inc_red_24m
    ]

    return {
        "meta": {
            **meta,
            "total_color_segments":  len(all_inc_segments),
            "steep_red_count":       len(inc_red_24m),
            "elevation_red_count":   len(elev_red_24m),
            "total_steep_red_dist":  total_red_dist,
            "max_steep_deg":         max_deg,
            "steepest_ratio":        steepest_ratio,
            "min_red_length_m":      min_red_length_m,
        },
        "files": {
            "steep_red_csv":        csv_filename,
            "steep_red_marked_kml": marked_kml_filename,
            "color_coded_kml":      coded_kml_filename,
            "steep_red_xlsx":       xlsx_filename,
            "bundle_zip":           zip_filename,
        },
        "segments": summary_rows,
        "track_preview": track_preview,
        "markers_preview": markers_preview,
        "kml_segments": kml_segments,
    }
