"""
undulations_report.py
=====================
Official 16:9 PowerPoint (.pptx) and Landscape PDF (.pdf) Report Generator
matching the exact corporate HAUL ROAD UNDULATION REPORT format:

  - Top Banner: Centered "HAUL ROAD UNDULATION REPORT" in Corporate Blue (#0077C8)
  - Sub-Header: Formula banner between thin blue rules:
      * Bias Survey Data :- The difference in suspension pressures between the totals of each side. i.e. (FR + RR) - (FL + RL).
      * Rack Survey Data :- The difference between suspension pressures diagonally across the centre of the truck, i.e. (FR + RL) - (FL + RR).
  - Slide 1: Bias Satellite Overview Map (Blue/Green/Red KML + red B1..Bn markers + horizontal Indicators/Pressure Range legend)
  - Slide 2+: Side-by-Side 2-Column Bias Survey Data Tables (Point Name in #DDEBF7, Lat, Lon, bold red Bias Value (kPa))
  - Slide 3: Rack Satellite Overview Map (Blue/Green/Red KML + red R1..Rn markers + horizontal Indicators/Pressure Range legend)
  - Slide 4+: Side-by-Side 2-Column Rack Survey Data Tables (Point Name in #DDEBF7, Lat, Lon, bold red Rack Value (kPa))
  - Footer: Thin blue rule + italic "kPa:- Kilo Pascal (unit of pressure)" + slide counter
"""

from __future__ import annotations

import io
import math
import os
import time
from concurrent.futures import ThreadPoolExecutor
from typing import Dict, List, Optional, Tuple

import requests
from PIL import Image, ImageDraw, ImageFont

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls

from reportlab.lib.units import inch
from reportlab.lib import colors as rl_colors
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.lib.utils import ImageReader

from .undulations_engine import AnalysisResult, HighPressurePoint, LOW_PRESSURE_CUTOFF

# ─────────────────────────────────────────────────────────────────────────────
# Official Palette
# ─────────────────────────────────────────────────────────────────────────────
CORP_BLUE_HEX    = "0077C8"
TABLE_HEADER_HEX = "4472C4"
POINT_COL_HEX    = "DDEBF7"
TABLE_BORDER_HEX = "5B9BD5"
CRIMSON_HEX      = "FF0000"
DARK_INK_HEX     = "111827"
MUTED_HEX        = "64748B"

RGB_CORP_BLUE    = RGBColor(0x00, 0x77, 0xC8)
RGB_TABLE_HDR    = RGBColor(0x44, 0x72, 0xC4)
RGB_POINT_BG     = RGBColor(0xDD, 0xEB, 0xF7)
RGB_WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
RGB_BLACK        = RGBColor(0x11, 0x18, 0x27)
RGB_RED          = RGBColor(0xFF, 0x00, 0x00)
RGB_MUTED        = RGBColor(0x64, 0x74, 0x8B)
RGB_SUB_BLUE     = RGBColor(0x44, 0x72, 0xC4)

BIAS_FORMULA_PREFIX = "Bias Survey Data :- "
BIAS_FORMULA_BODY   = "The difference in suspension pressures between the totals of each side. i.e. "
BIAS_FORMULA_EQ     = "(FR + RR) - (FL + RL)."

RACK_FORMULA_PREFIX = "Rack Survey Data :- "
RACK_FORMULA_BODY   = "The difference between suspension pressures diagonally across the centre of the truck, i.e. "
RACK_FORMULA_EQ     = "(FR + RL) - (FL + RR)."

TILE_SIZE = 256
GOOGLE_TILE_URLS = [
    "https://mt0.google.com/vt/lyrs=y&x={x}&y={y}&z={z}",
    "https://mt1.google.com/vt/lyrs=y&x={x}&y={y}&z={z}",
    "https://mt2.google.com/vt/lyrs=y&x={x}&y={y}&z={z}",
    "https://mt3.google.com/vt/lyrs=y&x={x}&y={y}&z={z}",
]
ESRI_TILE_URL = "https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}"

_HTTP_SESSION = requests.Session()
_HTTP_SESSION.headers.update({
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
    "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
    "Referer": "https://www.google.com/",
})


def _load_font(size: int, bold: bool = False):
    candidates = (
        [
            "C:/Windows/Fonts/calibrib.ttf",
            "C:/Windows/Fonts/arialbd.ttf",
            "C:/Windows/Fonts/segoeuib.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
        ]
        if bold else
        [
            "C:/Windows/Fonts/calibri.ttf",
            "C:/Windows/Fonts/arial.ttf",
            "C:/Windows/Fonts/segoeui.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        ]
    )
    for fp in candidates:
        if os.path.isfile(fp):
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                pass
    return ImageFont.load_default()


def _fmt_kpa(val: float) -> str:
    """Format kPa value cleanly like the official table (e.g. -15.2, 17, 20.9)."""
    rounded = round(float(val), 1)
    if rounded.is_integer():
        return str(int(rounded))
    return f"{rounded:.1f}"


def _fmt_coord(val: float) -> str:
    return f"{float(val):.5f}".rstrip("0").rstrip(".")


def _fmt_thresh(val: float) -> str:
    return str(int(val)) if float(val).is_integer() else f"{val:g}"


# ─────────────────────────────────────────────────────────────────────────────
# Satellite Tile Stitcher (Google Satellite Hybrid + Esri World Imagery fallback)
# ─────────────────────────────────────────────────────────────────────────────
def _latlon_to_world_px(lat: float, lon: float, zoom: int) -> Tuple[float, float]:
    lat_c = max(-85.05112878, min(85.05112878, lat))
    siny = math.sin(math.radians(lat_c))
    n = 2.0 ** zoom
    x = ((lon + 180.0) / 360.0) * n * TILE_SIZE
    y = (0.5 - math.log((1.0 + siny) / (1.0 - siny)) / (4.0 * math.pi)) * n * TILE_SIZE
    return x, y


def _compute_exact_zoom(
    min_lat: float, max_lat: float, min_lon: float, max_lon: float,
    width: int, height: int, fill_ratio: float = 0.88, max_z: float = 17.6
) -> float:
    x1, y1 = _latlon_to_world_px(max_lat, min_lon, 0)
    x2, y2 = _latlon_to_world_px(min_lat, max_lon, 0)
    dx = max(abs(x2 - x1), 1e-9)
    dy = max(abs(y2 - y1), 1e-9)
    zx = math.log2((width * fill_ratio) / dx)
    zy = math.log2((height * fill_ratio) / dy)
    return max(10.0, min(max_z, min(zx, zy)))


def _make_fallback_tile() -> Image.Image:
    tile = Image.new("RGB", (TILE_SIZE, TILE_SIZE), (54, 42, 38))
    d = ImageDraw.Draw(tile)
    for k in range(0, TILE_SIZE, 32):
        d.line([(k, 0), (k, TILE_SIZE)], fill=(68, 54, 48), width=1)
        d.line([(0, k), (TILE_SIZE, k)], fill=(68, 54, 48), width=1)
    return tile


def _fetch_tile(z: int, tx: int, ty: int, cache: dict) -> Image.Image:
    key = (z, tx, ty)
    if key in cache:
        return cache[key]

    start_idx = (tx + ty) % len(GOOGLE_TILE_URLS)
    for attempt in range(2):
        url = GOOGLE_TILE_URLS[(start_idx + attempt) % len(GOOGLE_TILE_URLS)].format(x=tx, y=ty, z=z)
        try:
            resp = _HTTP_SESSION.get(url, timeout=8)
            if resp.status_code == 200 and resp.content and resp.headers.get("Content-Type", "").startswith("image"):
                img = Image.open(io.BytesIO(resp.content)).convert("RGB")
                cache[key] = img
                return img
        except Exception:
            pass
        if attempt == 0:
            time.sleep(0.12)

    esri_z = min(z, 18)
    scale_diff = z - esri_z
    ex, ey = tx >> scale_diff, ty >> scale_diff
    try:
        resp = _HTTP_SESSION.get(ESRI_TILE_URL.format(z=esri_z, y=ey, x=ex), timeout=10)
        if resp.status_code == 200 and resp.content and resp.headers.get("Content-Type", "").startswith("image"):
            img = Image.open(io.BytesIO(resp.content)).convert("RGB")
            if scale_diff > 0:
                sub = 2 ** scale_diff
                sub_w = TILE_SIZE // sub
                sx = (tx % sub) * sub_w
                sy = (ty % sub) * sub_w
                img = img.crop((sx, sy, sx + sub_w, sy + sub_w)).resize((TILE_SIZE, TILE_SIZE), Image.Resampling.LANCZOS)
            cache[key] = img
            return img
    except Exception:
        pass

    return _make_fallback_tile()


def _draw_red_dot_legend(img: Image.Image, metric_label: str, threshold_kpa: float):
    """Draw a clean bottom-right Red Dot indicator legend box."""
    draw = ImageDraw.Draw(img)
    w, h = img.size
    t_str = _fmt_thresh(threshold_kpa)

    col_w = [148, 220]
    total_w = sum(col_w)
    row_h = 40
    total_h = row_h * 2
    x0 = w - total_w - 8
    y0 = h - total_h - 8
    x1 = x0 + total_w
    y1 = y0 + total_h

    draw.rectangle([x0, y0, x1, y1], fill=(255, 255, 255), outline=(20, 20, 20), width=2)
    draw.line([(x0, y0 + row_h), (x1, y0 + row_h)], fill=(20, 20, 20), width=2)
    draw.line([(x0 + col_w[0], y0), (x0 + col_w[0], y1)], fill=(20, 20, 20), width=2)

    f_hdr = _load_font(17, bold=True)
    f_val = _load_font(18, bold=True)

    # Row 1: Indicator + Red Dot
    draw.text((x0 + 26, y0 + 10), "Indicator", fill=(15, 15, 15), font=f_hdr)
    dot_cx = x0 + col_w[0] + col_w[1] // 2
    dot_cy = y0 + row_h // 2
    r = 9
    draw.ellipse([dot_cx - r, dot_cy - r, dot_cx + r, dot_cy + r], fill=(240, 20, 20), outline=(25, 25, 25), width=2)

    # Row 2: Pressure Range + >T kPa
    draw.text((x0 + 14, y0 + row_h + 10), "Pressure Range", fill=(15, 15, 15), font=f_hdr)
    txt = f"{metric_label} > {t_str} kPa"
    bbox = draw.textbbox((0, 0), txt, font=f_val)
    tw = bbox[2] - bbox[0]
    draw.text((x0 + col_w[0] + (col_w[1] - tw) // 2, y0 + row_h + 9), txt, fill=(255, 0, 0), font=f_val)


def _draw_red_spot(draw: ImageDraw.ImageDraw, px: float, py: float, label: str, occupied: list):
    r = 8
    # Red circle marker with dark outline (exact Google Earth pal2/icon18 look)
    draw.ellipse([px - r + 1, py - r + 1, px + r + 1, py + r + 1], fill=(0, 0, 0))
    draw.ellipse([px - r, py - r, px + r, py + r], fill=(240, 20, 20), outline=(25, 25, 25), width=2)

    font = _load_font(18, bold=True)
    lw = len(label) * 11
    lh = 19
    candidates = [
        (px + r + 5, py - lh // 2),
        (px - r - lw - 5, py - lh // 2),
        (px - lw // 2, py - r - lh - 3),
        (px - lw // 2, py + r + 4),
    ]
    tx, ty = candidates[0]
    for cx, cy in candidates:
        box = (cx - 2, cy - 2, cx + lw + 2, cy + lh + 2)
        if not any(
            not (box[2] < ob[0] or box[0] > ob[2] or box[3] < ob[1] or box[1] > ob[3])
            for ob in occupied
        ):
            tx, ty = cx, cy
            occupied.append(box)
            break
    else:
        return  # Keep dense clusters legible

    for ox in (-2, -1, 0, 1, 2):
        for oy in (-2, -1, 0, 1, 2):
            if ox == 0 and oy == 0:
                continue
            draw.text((tx + ox, ty + oy), label, fill=(10, 10, 10), font=font)
    draw.text((tx, ty), label, fill=(255, 255, 255), font=font)


def render_undulation_overview(
    route_segments: List[dict],
    points: List[HighPressurePoint],
    metric_key: str,
    threshold_kpa: float,
    width: int,
    height: int,
    tile_cache: dict,
    bounds: Optional[Dict[str, float]] = None,
) -> Image.Image:
    if not bounds:
        return _make_fallback_tile().resize((width, height))

    min_lat, max_lat = bounds["min_lat"], bounds["max_lat"]
    min_lon, max_lon = bounds["min_lon"], bounds["max_lon"]
    exact_zoom = _compute_exact_zoom(min_lat, max_lat, min_lon, max_lon, width, height, fill_ratio=0.90, max_z=17.6)

    tile_zoom = min(18, max(12, int(math.ceil(exact_zoom))))
    scale_factor = 2.0 ** (exact_zoom - tile_zoom)
    raw_w = int(math.ceil(width / scale_factor))
    raw_h = int(math.ceil(height / scale_factor))

    c_lat = (min_lat + max_lat) / 2.0
    c_lon = (min_lon + max_lon) / 2.0
    cx, cy = _latlon_to_world_px(c_lat, c_lon, tile_zoom)

    top_left_x = cx - raw_w / 2.0
    top_left_y = cy - raw_h / 2.0

    tx_min = int(math.floor(top_left_x / TILE_SIZE))
    tx_max = int(math.floor((top_left_x + raw_w) / TILE_SIZE))
    ty_min = int(math.floor(top_left_y / TILE_SIZE))
    ty_max = int(math.floor((top_left_y + raw_h) / TILE_SIZE))

    needed = [(tile_zoom, tx, ty) for tx in range(tx_min, tx_max + 1) for ty in range(ty_min, ty_max + 1)]
    missing = [k for k in needed if k not in tile_cache]
    if missing:
        with ThreadPoolExecutor(max_workers=4) as pool:
            list(pool.map(lambda k: _fetch_tile(k[0], k[1], k[2], tile_cache), missing))

    stitched = Image.new("RGB", (raw_w, raw_h), (40, 34, 30))
    for _, tx, ty in needed:
        tile = tile_cache.get((tile_zoom, tx, ty)) or _fetch_tile(tile_zoom, tx, ty, tile_cache)
        stitched.paste(tile, (int(round(tx * TILE_SIZE - top_left_x)), int(round(ty * TILE_SIZE - top_left_y))))

    canvas = stitched.resize((width, height), Image.Resampling.LANCZOS) if (raw_w != width or raw_h != height) else stitched
    draw = ImageDraw.Draw(canvas)

    def to_px(lat: float, lon: float) -> Tuple[float, float]:
        wx, wy = _latlon_to_world_px(lat, lon, tile_zoom)
        return ((wx - top_left_x) * scale_factor, (wy - top_left_y) * scale_factor)

    # Draw a very subtle semi-transparent violet path showing the dumper's travelled route
    if route_segments:
        overlay = Image.new("RGBA", (width, height), (0, 0, 0, 0))
        odraw = ImageDraw.Draw(overlay)
        for seg in route_segments:
            p1 = to_px(seg["lat1"], seg["lon1"])
            p2 = to_px(seg["lat2"], seg["lon2"])
            odraw.line([p1, p2], fill=(139, 92, 246, 75), width=3)
        canvas = Image.alpha_composite(canvas.convert("RGBA"), overlay).convert("RGB")
        draw = ImageDraw.Draw(canvas)

    # Plot red dots at the exact Rack / Bias undulation locations on top
    occupied: list = []
    for p in sorted(points, key=lambda pt: pt.abs_value, reverse=True):
        px, py = to_px(p.latitude, p.longitude)
        if 0 <= px <= width and 0 <= py <= height:
            _draw_red_spot(draw, px, py, p.point_name, occupied)

    _draw_red_dot_legend(canvas, metric_key.capitalize(), threshold_kpa)
    return canvas


def _pil_to_jpeg_bytes(img: Image.Image) -> io.BytesIO:
    buf = io.BytesIO()
    img.convert("RGB").save(buf, format="JPEG", quality=88, optimize=True)
    buf.seek(0)
    return buf


# ─────────────────────────────────────────────────────────────────────────────
# PPTX Helpers (Exact Official Chrome & Side-by-Side 2-Column Tables)
# ─────────────────────────────────────────────────────────────────────────────
def _set_cell_border(cell, color_hex: str = TABLE_BORDER_HEX, width_emu: str = "6350"):
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        ln = parse_xml(
            f'<a:{edge} {nsdecls("a")} w="{width_emu}" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{color_hex}"/></a:solidFill>'
            f'</a:{edge}>'
        )
        tcPr.append(ln)


def _add_official_chrome(slide, survey_kind: str, label_str: str, slide_num: int, total_slides: int):
    # Top centered Corporate Blue Banner
    banner = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.25), Inches(0.10), Inches(12.83), Inches(0.50))
    banner.fill.solid()
    banner.fill.fore_color.rgb = RGB_CORP_BLUE
    banner.line.fill.background()

    tf = banner.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.text = "HAUL ROAD UNDULATION REPORT"
    p.font.name = "Calibri"
    p.font.size = Pt(21)
    p.font.bold = True
    p.font.color.rgb = RGB_WHITE

    # Thin blue rule above sub-header
    r_top = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.25), Inches(0.68), Inches(12.83), Inches(0.015))
    r_top.fill.solid(); r_top.fill.fore_color.rgb = RGB_SUB_BLUE; r_top.line.fill.background()

    # Sub-header with Bias / Rack definition & formula
    sub_box = slide.shapes.add_textbox(Inches(0.32), Inches(0.74), Inches(12.68), Inches(0.42))
    stf = sub_box.text_frame
    stf.word_wrap = True
    stf.vertical_anchor = MSO_ANCHOR.MIDDLE
    sp = stf.paragraphs[0]

    prefix = BIAS_FORMULA_PREFIX if survey_kind == "Bias" else RACK_FORMULA_PREFIX
    body   = BIAS_FORMULA_BODY   if survey_kind == "Bias" else RACK_FORMULA_BODY
    eq     = BIAS_FORMULA_EQ     if survey_kind == "Bias" else RACK_FORMULA_EQ

    r1 = sp.add_run(); r1.text = prefix; r1.font.name = "Calibri"; r1.font.size = Pt(15); r1.font.bold = True; r1.font.color.rgb = RGB_SUB_BLUE
    r2 = sp.add_run(); r2.text = body;   r2.font.name = "Calibri"; r2.font.size = Pt(14); r2.font.color.rgb = RGB_BLACK
    r3 = sp.add_run(); r3.text = eq;     r3.font.name = "Calibri"; r3.font.size = Pt(14); r3.font.bold = True; r3.font.color.rgb = RGB_BLACK

    # Thin blue rule below sub-header
    r_bot = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.25), Inches(1.20), Inches(12.83), Inches(0.015))
    r_bot.fill.solid(); r_bot.fill.fore_color.rgb = RGB_SUB_BLUE; r_bot.line.fill.background()

    # Bottom footer rule + kPa note
    f_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.25), Inches(7.06), Inches(12.83), Inches(0.02))
    f_line.fill.solid(); f_line.fill.fore_color.rgb = RGB_CORP_BLUE; f_line.line.fill.background()

    f_box = slide.shapes.add_textbox(Inches(0.25), Inches(7.10), Inches(10.5), Inches(0.30))
    fp = f_box.text_frame.paragraphs[0]
    fp.text = f"kPa:- Kilo Pascal (unit of pressure)   |   Dataset: {label_str}"
    fp.font.name = "Calibri"; fp.font.size = Pt(9.5); fp.font.italic = True; fp.font.color.rgb = RGB_MUTED

    n_box = slide.shapes.add_textbox(Inches(11.6), Inches(7.10), Inches(1.48), Inches(0.30))
    np = n_box.text_frame.paragraphs[0]
    np.alignment = PP_ALIGN.RIGHT
    np.text = f"{slide_num} / {total_slides}"
    np.font.name = "Calibri"; np.font.size = Pt(10); np.font.bold = True; np.font.color.rgb = RGB_CORP_BLUE


def _add_pptx_half_table(slide, rows: List[HighPressurePoint], value_header: str, left_in: float, width_in: float):
    if not rows:
        return
    headers = ["Point Name", "Latitude", "Longitude", value_header]
    col_w = [1.35, 1.48, 1.48, width_in - 4.31]
    n_rows = len(rows) + 1
    row_h = min(0.34, 5.55 / max(n_rows, 2))
    tbl = slide.shapes.add_table(n_rows, 4, Inches(left_in), Inches(1.32), Inches(width_in), Inches(row_h * n_rows)).table

    for ci, cw in enumerate(col_w):
        tbl.columns[ci].width = Inches(cw)

    # Header
    for ci, h_txt in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid(); cell.fill.fore_color.rgb = RGB_TABLE_HDR
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE; _set_cell_border(cell)
        p = cell.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        p.text = h_txt; p.font.name = "Calibri"; p.font.size = Pt(11.5); p.font.bold = True; p.font.color.rgb = RGB_WHITE

    # Rows
    for ri, pt in enumerate(rows, start=1):
        vals = [pt.point_name, _fmt_coord(pt.latitude), _fmt_coord(pt.longitude), _fmt_kpa(pt.value)]
        for ci, val in enumerate(vals):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGB_POINT_BG if ci == 0 else RGB_WHITE
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            _set_cell_border(cell)
            p = cell.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            p.text = val
            p.font.name = "Calibri"
            p.font.size = Pt(10.5)
            p.font.bold = ci in (0, 3)
            p.font.color.rgb = RGB_RED if ci == 3 else RGB_BLACK


# ─────────────────────────────────────────────────────────────────────────────
# PDF Helpers (Matching Official Chrome & Side-by-Side 2-Column Tables)
# ─────────────────────────────────────────────────────────────────────────────
def _pdf_official_chrome(c: rl_canvas.Canvas, page_w: float, page_h: float, survey_kind: str, label_str: str, page_num: int, total_pages: int):
    # Top centered blue banner
    c.setFillColor(rl_colors.HexColor(f"#{CORP_BLUE_HEX}"))
    c.rect(0.25 * inch, page_h - 0.60 * inch, page_w - 0.50 * inch, 0.50 * inch, stroke=0, fill=1)
    c.setFillColor(rl_colors.white)
    c.setFont("Helvetica-Bold", 19)
    c.drawCentredString(page_w / 2.0, page_h - 0.43 * inch, "HAUL ROAD UNDULATION REPORT")

    # Rules & sub-header
    c.setStrokeColor(rl_colors.HexColor(f"#{TABLE_HEADER_HEX}"))
    c.setLineWidth(0.9)
    c.line(0.25 * inch, page_h - 0.68 * inch, page_w - 0.25 * inch, page_h - 0.68 * inch)
    c.line(0.25 * inch, page_h - 1.20 * inch, page_w - 0.25 * inch, page_h - 1.20 * inch)

    prefix = BIAS_FORMULA_PREFIX if survey_kind == "Bias" else RACK_FORMULA_PREFIX
    body   = BIAS_FORMULA_BODY   if survey_kind == "Bias" else RACK_FORMULA_BODY
    eq     = BIAS_FORMULA_EQ     if survey_kind == "Bias" else RACK_FORMULA_EQ

    y_sub = page_h - 1.00 * inch
    x_cur = 0.34 * inch
    c.setFillColor(rl_colors.HexColor(f"#{TABLE_HEADER_HEX}")); c.setFont("Helvetica-Bold", 13)
    c.drawString(x_cur, y_sub, prefix)
    x_cur += c.stringWidth(prefix, "Helvetica-Bold", 13)
    c.setFillColor(rl_colors.HexColor(f"#{DARK_INK_HEX}")); c.setFont("Helvetica", 12)
    c.drawString(x_cur, y_sub, body)
    x_cur += c.stringWidth(body, "Helvetica", 12)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(x_cur, y_sub, eq)

    # Bottom footer
    c.setStrokeColor(rl_colors.HexColor(f"#{CORP_BLUE_HEX}")); c.setLineWidth(1.4)
    c.line(0.25 * inch, 0.42 * inch, page_w - 0.25 * inch, 0.42 * inch)
    c.setFillColor(rl_colors.HexColor(f"#{MUTED_HEX}")); c.setFont("Helvetica-Oblique", 8.8)
    c.drawString(0.25 * inch, 0.22 * inch, f"kPa:- Kilo Pascal (unit of pressure)   |   Dataset: {label_str}")
    c.setFillColor(rl_colors.HexColor(f"#{CORP_BLUE_HEX}")); c.setFont("Helvetica-Bold", 9.5)
    c.drawRightString(page_w - 0.25 * inch, 0.22 * inch, f"{page_num} / {total_pages}")


def _draw_pdf_half_table(c: rl_canvas.Canvas, page_h: float, rows: List[HighPressurePoint], value_header: str, left_in: float, width_in: float):
    if not rows:
        return
    headers = ["Point Name", "Latitude", "Longitude", value_header]
    col_w = [1.35, 1.48, 1.48, width_in - 4.31]
    y_top = page_h - 1.32 * inch
    hdr_h = 0.40 * inch
    row_h = min(0.30 * inch, (5.20 * inch) / max(len(rows), 1))

    c.setStrokeColor(rl_colors.HexColor(f"#{TABLE_BORDER_HEX}")); c.setLineWidth(0.7)
    x = left_in * inch
    for ci, h_txt in enumerate(headers):
        w = col_w[ci] * inch
        c.setFillColor(rl_colors.HexColor(f"#{TABLE_HEADER_HEX}")); c.rect(x, y_top - hdr_h, w, hdr_h, stroke=1, fill=1)
        c.setFillColor(rl_colors.white); c.setFont("Helvetica-Bold", 9.5)
        c.drawCentredString(x + w / 2, y_top - hdr_h / 2 - 3.2, h_txt)
        x += w

    for ri, pt in enumerate(rows):
        ry = y_top - hdr_h - (ri + 1) * row_h
        x = left_in * inch
        vals = [pt.point_name, _fmt_coord(pt.latitude), _fmt_coord(pt.longitude), _fmt_kpa(pt.value)]
        for ci, val in enumerate(vals):
            w = col_w[ci] * inch
            c.setFillColor(rl_colors.HexColor(f"#{POINT_COL_HEX}") if ci == 0 else rl_colors.white)
            c.rect(x, ry, w, row_h, stroke=1, fill=1)
            c.setFillColor(rl_colors.HexColor(f"#{CRIMSON_HEX}" if ci == 3 else f"#{DARK_INK_HEX}"))
            c.setFont("Helvetica-Bold" if ci in (0, 3) else "Helvetica", 9.2)
            c.drawCentredString(x + w / 2, ry + row_h / 2 - 3.0, val)
            x += w


# ─────────────────────────────────────────────────────────────────────────────
# Main Generator Entry Point
# ─────────────────────────────────────────────────────────────────────────────
def generate_undulations_reports(
    result: AnalysisResult,
    output_dir: str,
    threshold_key: Optional[str] = None,
) -> Dict[str, object]:
    """
    Generate official PowerPoint (.pptx) and Landscape PDF (.pdf) reports matching
    the uploaded HAUL ROAD UNDULATION REPORT layout (Bias Map -> Bias Table(s) ->
    Rack Map -> Rack Table(s)).
    """
    os.makedirs(output_dir, exist_ok=True)

    if threshold_key and threshold_key in result.thresholds:
        sel_key = threshold_key
    elif "16_1" in result.thresholds:
        sel_key = "16_1"
    else:
        sel_key = next(iter(result.thresholds.keys()))

    sel_out = result.thresholds[sel_key]
    t_val = sel_out.config.value
    label_str = result.dataset_label

    # Paginate into 36 points per slide (18 left + 18 right)
    per_slide = 36
    bias_chunks = [sel_out.bias_points[i:i + per_slide] for i in range(0, len(sel_out.bias_points), per_slide)] or [[]]
    rack_chunks = [sel_out.rack_points[i:i + per_slide] for i in range(0, len(sel_out.rack_points), per_slide)] or [[]]

    total_slides = 1 + len(bias_chunks) + 1 + len(rack_chunks)

    tile_cache: dict = {}
    bias_map = render_undulation_overview(
        result.route_segments, sel_out.bias_points, "bias", t_val,
        1600, 760, tile_cache, bounds=result.bounds,
    )
    rack_map = render_undulation_overview(
        result.route_segments, sel_out.rack_points, "rack", t_val,
        1600, 760, tile_cache, bounds=result.bounds,
    )

    safe_label = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in label_str)
    pptx_name = f"Haul Road Undulation Report({safe_label}_{sel_key}).pptx"
    pdf_name  = f"Haul Road Undulation Report({safe_label}_{sel_key}).pdf"
    pptx_path = os.path.join(output_dir, pptx_name)
    pdf_path  = os.path.join(output_dir, pdf_name)

    # ── 1. Build PPTX ────────────────────────────────────────────────────────
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    s_idx = 0

    # Slide 1: Bias Satellite Map
    s_idx += 1
    sb1 = prs.slides.add_slide(blank)
    _add_official_chrome(sb1, "Bias", label_str, s_idx, total_slides)
    sb1.shapes.add_picture(_pil_to_jpeg_bytes(bias_map), Inches(0.25), Inches(1.28), width=Inches(12.83), height=Inches(5.70))

    # Slide 2+: Bias Side-by-Side Tables
    for chunk in bias_chunks:
        s_idx += 1
        sbt = prs.slides.add_slide(blank)
        _add_official_chrome(sbt, "Bias", label_str, s_idx, total_slides)
        mid = math.ceil(len(chunk) / 2) if len(chunk) > 1 else len(chunk)
        left_rows, right_rows = chunk[:mid], chunk[mid:]
        _add_pptx_half_table(sbt, left_rows, "Bias Value (kPa)", left_in=0.65, width_in=5.80)
        if right_rows:
            _add_pptx_half_table(sbt, right_rows, "Bias Value (kPa)", left_in=6.88, width_in=5.80)

    # Slide N: Rack Satellite Map
    s_idx += 1
    sr1 = prs.slides.add_slide(blank)
    _add_official_chrome(sr1, "Rack", label_str, s_idx, total_slides)
    sr1.shapes.add_picture(_pil_to_jpeg_bytes(rack_map), Inches(0.25), Inches(1.28), width=Inches(12.83), height=Inches(5.70))

    # Slide N+1+: Rack Side-by-Side Tables
    for chunk in rack_chunks:
        s_idx += 1
        srt = prs.slides.add_slide(blank)
        _add_official_chrome(srt, "Rack", label_str, s_idx, total_slides)
        mid = math.ceil(len(chunk) / 2) if len(chunk) > 1 else len(chunk)
        left_rows, right_rows = chunk[:mid], chunk[mid:]
        _add_pptx_half_table(srt, left_rows, "Rack Value (kPa)", left_in=0.65, width_in=5.80)
        if right_rows:
            _add_pptx_half_table(srt, right_rows, "Rack Value (kPa)", left_in=6.88, width_in=5.80)

    prs.save(pptx_path)

    # ── 2. Build Matching Landscape PDF ──────────────────────────────────────
    page_w, page_h = 13.333 * inch, 7.5 * inch
    c = rl_canvas.Canvas(pdf_path, pagesize=(page_w, page_h))
    pnum = 0

    # Page 1: Bias Map
    pnum += 1
    _pdf_official_chrome(c, page_w, page_h, "Bias", label_str, pnum, total_slides)
    c.drawImage(ImageReader(_pil_to_jpeg_bytes(bias_map)), 0.25 * inch, 0.52 * inch, width=12.83 * inch, height=5.70 * inch)
    c.showPage()

    # Page 2+: Bias Side-by-Side Tables
    for chunk in bias_chunks:
        pnum += 1
        _pdf_official_chrome(c, page_w, page_h, "Bias", label_str, pnum, total_slides)
        mid = math.ceil(len(chunk) / 2) if len(chunk) > 1 else len(chunk)
        left_rows, right_rows = chunk[:mid], chunk[mid:]
        _draw_pdf_half_table(c, page_h, left_rows, "Bias Value (kPa)", left_in=0.65, width_in=5.80)
        if right_rows:
            _draw_pdf_half_table(c, page_h, right_rows, "Bias Value (kPa)", left_in=6.88, width_in=5.80)
        c.showPage()

    # Page N: Rack Map
    pnum += 1
    _pdf_official_chrome(c, page_w, page_h, "Rack", label_str, pnum, total_slides)
    c.drawImage(ImageReader(_pil_to_jpeg_bytes(rack_map)), 0.25 * inch, 0.52 * inch, width=12.83 * inch, height=5.70 * inch)
    c.showPage()

    # Page N+1+: Rack Side-by-Side Tables
    for chunk in rack_chunks:
        pnum += 1
        _pdf_official_chrome(c, page_w, page_h, "Rack", label_str, pnum, total_slides)
        mid = math.ceil(len(chunk) / 2) if len(chunk) > 1 else len(chunk)
        left_rows, right_rows = chunk[:mid], chunk[mid:]
        _draw_pdf_half_table(c, page_h, left_rows, "Rack Value (kPa)", left_in=0.65, width_in=5.80)
        if right_rows:
            _draw_pdf_half_table(c, page_h, right_rows, "Rack Value (kPa)", left_in=6.88, width_in=5.80)
        c.showPage()

    c.save()

    return {
        "report_pptx":   pptx_name,
        "report_pdf":    pdf_name,
        "slide_count":   total_slides,
        "threshold_key": sel_key,
    }
