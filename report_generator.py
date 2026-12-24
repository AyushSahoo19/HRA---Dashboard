"""
report_generator.py
===================
Generates official executive Haul Road Gradient Reports in both:
  1. PowerPoint (.pptx) — 16:9 widescreen corporate layout
  2. Print-Ready PDF (.pdf) — matching 16:9 landscape layout

Report Structure (matching official Haul Road Gradient Report format):
  - Slide 1: Satellite Image Overview (full color-coded KML + legend)
  - Slide 2: Segment Wise Analysis — Marked Overview Map (KML + S1, S2... pins + legend + footnote)
  - Slide 3+: Segment Wise Analysis — Official Steep Red Summary Table (blue header, bold red Ratio & Degree)
  - Following Slides: Individual Segment-Wise Zoomed Satellite Analysis (zoomed satellite map on left +
    structured Segment Details panel on right for each Steep Red >= 24m segment)
"""

import io
import math
import os
import time
from concurrent.futures import ThreadPoolExecutor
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


# ─────────────────────────────────────────────────────────────────────────────
# Corporate Palette (Matching Official Report Layout)
# ─────────────────────────────────────────────────────────────────────────────
CORP_BLUE_HEX     = "0077C8"
TABLE_HEADER_HEX  = "4472C4"
TABLE_BORDER_HEX  = "8EA9DB"
TABLE_ALT_HEX     = "F2F6FC"
CRIMSON_HEX       = "DC0000"
DARK_INK_HEX      = "141625"
MUTED_HEX         = "64748B"

RGB_CORP_BLUE     = RGBColor(0x00, 0x77, 0xC8)
RGB_TABLE_HDR     = RGBColor(0x44, 0x72, 0xC4)
RGB_WHITE         = RGBColor(0xFF, 0xFF, 0xFF)
RGB_BLACK         = RGBColor(0x14, 0x16, 0x25)
RGB_RED           = RGBColor(0xDC, 0x00, 0x00)
RGB_MUTED         = RGBColor(0x64, 0x74, 0x8B)
RGB_SOFT_BG       = RGBColor(0xF5, 0xF8, 0xFC)
RGB_RED_BG        = RGBColor(0xFE, 0xF2, 0xF2)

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


# ─────────────────────────────────────────────────────────────────────────────
# Font Helper (Windows Calibri/Arial with safe PIL fallback)
# ─────────────────────────────────────────────────────────────────────────────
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


# ─────────────────────────────────────────────────────────────────────────────
# Web Mercator Projection & Google Satellite Tile Stitcher
# ─────────────────────────────────────────────────────────────────────────────
def _latlon_to_world_px(lat: float, lon: float, zoom: int) -> tuple[float, float]:
    lat_clamped = max(-85.05112878, min(85.05112878, lat))
    siny = math.sin(math.radians(lat_clamped))
    n = 2.0 ** zoom
    x = ((lon + 180.0) / 360.0) * n * TILE_SIZE
    y = (0.5 - math.log((1.0 + siny) / (1.0 - siny)) / (4.0 * math.pi)) * n * TILE_SIZE
    return x, y


def _compute_exact_zoom(min_lat: float, max_lat: float, min_lon: float, max_lon: float, width: int, height: int, fill_ratio: float = 0.88, max_z: float = 18.4) -> float:
    """Compute exact fractional Web Mercator zoom so the bbox fills fill_ratio of (width, height)."""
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

    # 1. Try Google Satellite Hybrid across rotating subdomains with brief retry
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

    # 2. Automatic high-res Esri World Imagery satellite fallback (no aggressive rate limits)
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

    # Last-resort fallback (never cached so future attempts can still succeed)
    return _make_fallback_tile()


def _draw_legend_box(img: Image.Image, compact: bool = False):
    draw = ImageDraw.Draw(img)
    w, h = img.size
    box_w = 340 if compact else 415
    row_h = 30 if compact else 36
    pad_m = 14
    box_h = row_h * 3 + 12
    x0 = w - box_w - pad_m
    y0 = h - box_h - pad_m
    x1 = w - pad_m
    y1 = h - pad_m

    # White background with outer border
    draw.rectangle([x0 - 4, y0 - 4, x1 + 4, y1 + 4], fill=(255, 255, 255))
    draw.rectangle([x0, y0, x1, y1], fill=(255, 255, 255), outline=(25, 25, 25), width=2)

    div_x = x1 - (78 if compact else 96)
    font = _load_font(15 if compact else 18, bold=True)
    items = [
        ("Gradient less than or equal to 1:16", (0, 230, 0)),
        ("Gradient Between 1:10 to 1:16",       (255, 230, 0)),
        ("Gradient greater than 1:10",          (255, 20, 20)),
    ]

    for idx, (label, col) in enumerate(items):
        ry0 = y0 + 6 + idx * row_h
        ry1 = ry0 + row_h
        if idx > 0:
            draw.line([(x0, ry0), (x1, ry0)], fill=(35, 35, 35), width=1)
        draw.text((x0 + 10, ry0 + (row_h - (16 if compact else 20)) // 2), label, fill=(15, 15, 15), font=font)
        # Line swatch on right
        ly = ry0 + row_h // 2
        draw.line([(div_x + 12, ly), (x1 - 12, ly)], fill=col, width=5)

    draw.line([(div_x, y0), (div_x, y1)], fill=(35, 35, 35), width=1)


def _draw_pushpin(draw: ImageDraw.ImageDraw, px: float, py: float, label: str, large: bool = False, occupied: list | None = None):
    r = 9 if large else 6
    # Drop shadow
    draw.ellipse([px - r + 2, py - r + 2, px + r + 2, py + r + 2], fill=(0, 0, 0))
    # Bright yellow Google-Earth-style pin dot with crisp dark border
    draw.ellipse([px - r, py - r, px + r, py + r], fill=(255, 224, 20), outline=(20, 20, 20), width=2)
    # Inner red core
    ri = 3 if large else 2
    draw.ellipse([px - ri, py - ri, px + ri, py + ri], fill=(220, 20, 20))

    # Crisp white-outlined label with simple collision avoidance when overview has many pins
    font = _load_font(22 if large else 16, bold=True)
    lw = len(label) * (13 if large else 10)
    lh = 22 if large else 17

    candidates = [
        (px + r + 5, py - lh // 2),          # right
        (px - r - lw - 5, py - lh // 2),     # left
        (px - lw // 2, py - r - lh - 3),     # top
        (px - lw // 2, py + r + 4),          # bottom
        (px + r + 5, py - r - lh),           # top-right
        (px - r - lw - 5, py + r + 3),       # bottom-left
    ]
    tx, ty = candidates[0]
    if occupied is not None:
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
            occupied.append((tx - 2, ty - 2, tx + lw + 2, ty + lh + 2))

    for ox in (-2, -1, 0, 1, 2):
        for oy in (-2, -1, 0, 1, 2):
            if ox == 0 and oy == 0:
                continue
            draw.text((tx + ox, ty + oy), label, fill=(15, 15, 15), font=font)
    draw.text((tx, ty), label, fill=(255, 255, 255), font=font)


def render_satellite_map(
    kml_segments: list,
    markers: list,
    width: int,
    height: int,
    tile_cache: dict,
    show_pins: bool = False,
    focus_marker: dict | None = None,
    compact_legend: bool = False,
) -> Image.Image:
    """
    Stitches Google Satellite Hybrid (with Esri World Imagery fallback) tiles at
    exact fractional zoom so the KML area tightly and sharply fills (width, height),
    then draws color-coded KML lines, pins, and legend.
    """
    if focus_marker and focus_marker.get("coords"):
        lats = [pt[0] for pt in focus_marker["coords"]]
        lons = [pt[1] for pt in focus_marker["coords"]]
        min_lat, max_lat = min(lats), max(lats)
        min_lon, max_lon = min(lons), max(lons)
        pad_lat = max((max_lat - min_lat) * 0.45, 0.00045)
        pad_lon = max((max_lon - min_lon) * 0.45, 0.00050)
        min_lat -= pad_lat
        max_lat += pad_lat
        min_lon -= pad_lon
        max_lon += pad_lon
        exact_zoom = _compute_exact_zoom(min_lat, max_lat, min_lon, max_lon, width, height, fill_ratio=0.84, max_z=18.2)
    else:
        lats, lons = [], []
        for seg in kml_segments:
            for pt in seg.get("coords", []):
                lats.append(pt[0])
                lons.append(pt[1])
        if not lats:
            return _make_fallback_tile().resize((width, height))
        min_lat, max_lat = min(lats), max(lats)
        min_lon, max_lon = min(lons), max(lons)
        exact_zoom = _compute_exact_zoom(min_lat, max_lat, min_lon, max_lon, width, height, fill_ratio=0.90, max_z=17.5)

    # Fetch tiles at integer zoom >= exact_zoom (capped at 18 for crisp 100% tile coverage)
    tile_zoom = min(18, max(12, int(math.ceil(exact_zoom))))
    scale_factor = 2.0 ** (exact_zoom - tile_zoom)  # <= 1.0 when tile_zoom >= exact_zoom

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

    # Download required tiles with polite concurrency (avoids Google rate-limiting)
    needed = [(tile_zoom, tx, ty) for tx in range(tx_min, tx_max + 1) for ty in range(ty_min, ty_max + 1)]
    missing = [k for k in needed if k not in tile_cache]
    if missing:
        with ThreadPoolExecutor(max_workers=4) as pool:
            list(pool.map(lambda k: _fetch_tile(k[0], k[1], k[2], tile_cache), missing))

    stitched = Image.new("RGB", (raw_w, raw_h), (40, 34, 30))
    for _, tx, ty in needed:
        tile = tile_cache.get((tile_zoom, tx, ty))
        if tile is None:
            tile = _fetch_tile(tile_zoom, tx, ty, tile_cache)
        paste_x = int(round(tx * TILE_SIZE - top_left_x))
        paste_y = int(round(ty * TILE_SIZE - top_left_y))
        stitched.paste(tile, (paste_x, paste_y))

    # Smoothly resample satellite basemap to exact target (width, height) BEFORE drawing crisp vector lines
    canvas = stitched.resize((width, height), Image.Resampling.LANCZOS) if (raw_w != width or raw_h != height) else stitched
    draw = ImageDraw.Draw(canvas)

    def to_px(lat: float, lon: float) -> tuple[float, float]:
        wx, wy = _latlon_to_world_px(lat, lon, tile_zoom)
        return ((wx - top_left_x) * scale_factor, (wy - top_left_y) * scale_factor)

    color_map = {
        "Green":  (0, 255, 0),
        "Yellow": (255, 255, 0),
        "Red":    (255, 25, 25),
    }

    # Draw all KML segments
    base_w = 5 if focus_marker else 4
    for seg in kml_segments:
        coords = seg.get("coords", [])
        if len(coords) < 2:
            continue
        pts = [to_px(lat, lon) for lat, lon in coords]
        if all(p[0] < -40 or p[0] > width + 40 or p[1] < -40 or p[1] > height + 40 for p in pts):
            continue
        col = color_map.get(seg.get("color"), (0, 255, 0))
        is_red24 = bool(seg.get("is_red_24m"))
        lw = (base_w + 2) if is_red24 else base_w
        draw.line(pts, fill=(15, 15, 15), width=lw + 2, joint="curve")
        draw.line(pts, fill=col, width=lw, joint="curve")

    # If zoomed into a single Steep Red segment, draw bright emphasis on that segment
    if focus_marker and focus_marker.get("coords"):
        f_pts = [to_px(lat, lon) for lat, lon in focus_marker["coords"]]
        if len(f_pts) >= 2:
            draw.line(f_pts, fill=(255, 255, 255), width=11, joint="curve")
            draw.line(f_pts, fill=(255, 20, 20), width=7, joint="curve")

        p_start = to_px(focus_marker["start_lat"], focus_marker["start_lon"])
        p_end   = to_px(focus_marker["end_lat"], focus_marker["end_lon"])
        _draw_pushpin(draw, p_start[0], p_start[1], focus_marker["start_marker"], large=True)
        _draw_pushpin(draw, p_end[0], p_end[1], focus_marker["end_marker"], large=True)
    elif show_pins:
        occupied_boxes = []
        for m in markers:
            p_start = to_px(m["start_lat"], m["start_lon"])
            p_end   = to_px(m["end_lat"], m["end_lon"])
            _draw_pushpin(draw, p_start[0], p_start[1], m["start_marker"], large=False, occupied=occupied_boxes)
            _draw_pushpin(draw, p_end[0], p_end[1], m["end_marker"], large=False, occupied=occupied_boxes)

    _draw_legend_box(canvas, compact=compact_legend)
    return canvas


def _pil_to_bytes(img: Image.Image) -> io.BytesIO:
    buf = io.BytesIO()
    img.convert("RGB").save(buf, format="JPEG", quality=88, optimize=True)
    buf.seek(0)
    return buf


# ─────────────────────────────────────────────────────────────────────────────
# PPTX Styling Helpers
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


def _add_slide_chrome(slide, title_text: str, date_str: str, slide_num: int, total_slides: int, footnote: str = ""):
    # Top Corporate Blue Banner
    banner = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.25), Inches(0.14), Inches(12.83), Inches(0.54))
    banner.fill.solid()
    banner.fill.fore_color.rgb = RGB_CORP_BLUE
    banner.line.fill.background()

    tf = banner.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.22)
    p = tf.paragraphs[0]
    p.text = title_text
    p.font.name = "Calibri"
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = RGB_WHITE

    # Right date tag inside banner
    date_box = slide.shapes.add_textbox(Inches(10.6), Inches(0.18), Inches(2.35), Inches(0.45))
    dtf = date_box.text_frame
    dtf.vertical_anchor = MSO_ANCHOR.MIDDLE
    dp = dtf.paragraphs[0]
    dp.alignment = PP_ALIGN.RIGHT
    dp.text = f"Date: {date_str}"
    dp.font.name = "Calibri"
    dp.font.size = Pt(12)
    dp.font.bold = True
    dp.font.color.rgb = RGBColor(0xE0, 0xF2, 0xFE)

    # Bottom thin Corporate Blue line
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.25), Inches(7.06), Inches(12.83), Inches(0.025))
    line.fill.solid()
    line.fill.fore_color.rgb = RGB_CORP_BLUE
    line.line.fill.background()

    # Left footer text (footnote or standard report title)
    f_box = slide.shapes.add_textbox(Inches(0.25), Inches(7.10), Inches(11.3), Inches(0.32))
    ftf = f_box.text_frame
    ftf.word_wrap = True
    fp = ftf.paragraphs[0]
    fp.text = footnote if footnote else f"Haul Road Gradient Analysis Report  |  Telemetry Date: {date_str}"
    fp.font.name = "Calibri"
    fp.font.size = Pt(9.5)
    fp.font.italic = bool(footnote)
    fp.font.color.rgb = RGB_MUTED

    # Slide number on bottom right
    n_box = slide.shapes.add_textbox(Inches(11.6), Inches(7.10), Inches(1.48), Inches(0.32))
    np = n_box.text_frame.paragraphs[0]
    np.alignment = PP_ALIGN.RIGHT
    np.text = f"{slide_num} / {total_slides}"
    np.font.name = "Calibri"
    np.font.size = Pt(10)
    np.font.bold = True
    np.font.color.rgb = RGB_CORP_BLUE


# ─────────────────────────────────────────────────────────────────────────────
# Build Official PowerPoint (.pptx)
# ─────────────────────────────────────────────────────────────────────────────
def build_pptx_report(
    out_path: str,
    meta: dict,
    segments: list,
    overview_img: Image.Image,
    marked_img: Image.Image,
    zoomed_imgs: list[tuple[dict, Image.Image]],
):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    date_str = meta.get("date_str", "")
    rows_per_table_slide = 11
    table_chunks = [
        segments[i:i + rows_per_table_slide]
        for i in range(0, max(1, len(segments)), rows_per_table_slide)
    ] if segments else [[]]

    total_slides = 2 + len(table_chunks) + len(zoomed_imgs)
    slide_idx = 0

    # ── Slide 1: Satellite Image Overview ──
    slide_idx += 1
    s1 = prs.slides.add_slide(blank)
    _add_slide_chrome(s1, "Haul Road Gradient Report – Satellite Image Overview", date_str, slide_idx, total_slides)
    s1.shapes.add_picture(_pil_to_bytes(overview_img), Inches(0.25), Inches(0.76), width=Inches(12.83), height=Inches(6.22))

    # ── Slide 2: Segment Wise Analysis (Marked Map) ──
    slide_idx += 1
    s2 = prs.slides.add_slide(blank)
    pin_notes = ", ".join(
        f"{m['start_marker']} – Segment {2 * idx + 1}, {m['end_marker']} – Segment {2 * idx + 2}"
        for idx, (m, _) in enumerate(zoomed_imgs[:8])
    )
    if len(zoomed_imgs) > 8:
        pin_notes += f" ... ({len(zoomed_imgs)} Steep Red segments total)"
    _add_slide_chrome(
        s2,
        "Haul Road Gradient Report – Segment Wise Analysis",
        date_str,
        slide_idx,
        total_slides,
        footnote=pin_notes,
    )
    s2.shapes.add_picture(_pil_to_bytes(marked_img), Inches(0.25), Inches(0.76), width=Inches(12.83), height=Inches(6.22))

    # ── Slide 3+: Official Steep Red Segments Summary Table ──
    table_headers = [
        "S.No.",
        "Segment Interval",
        "Distance (m)",
        "Gradient (Ratio)",
        "Gradient (Degree)",
        "Start Time",
        "End Time",
        "Start Coordinates\n(Lat, Lon)",
        "End Coordinates\n(Lat, Lon)",
    ]
    col_widths = [0.68, 1.48, 1.22, 1.38, 1.44, 1.56, 1.56, 1.75, 1.76]  # sum = 12.83 in

    for chunk_idx, chunk in enumerate(table_chunks):
        slide_idx += 1
        st = prs.slides.add_slide(blank)
        title_suffix = f" (Part {chunk_idx + 1})" if len(table_chunks) > 1 else ""
        _add_slide_chrome(st, f"Haul Road Gradient Report – Segment Wise Analysis{title_suffix}", date_str, slide_idx, total_slides)

        n_rows = len(chunk) + 1
        row_h = min(0.52, 5.7 / max(n_rows, 2))
        tbl_shape = st.shapes.add_table(n_rows, len(table_headers), Inches(0.25), Inches(0.86), Inches(12.83), Inches(row_h * n_rows))
        tbl = tbl_shape.table

        for ci, cw in enumerate(col_widths):
            tbl.columns[ci].width = Inches(cw)

        # Header row
        for ci, h_text in enumerate(table_headers):
            cell = tbl.cell(0, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGB_TABLE_HDR
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            _set_cell_border(cell)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            p.text = h_text
            p.font.name = "Calibri"
            p.font.size = Pt(12)
            p.font.bold = True
            p.font.color.rgb = RGB_WHITE

        # Data rows
        keys = [
            "S.No.",
            "Segment Interval",
            "Distance (m)",
            "Gradient (Ratio)",
            "Gradient (Degree)",
            "Start Time",
            "End Time",
            "Start Coordinates (Lat, Lon)",
            "End Coordinates (Lat, Lon)",
        ]
        for ri, row in enumerate(chunk, start=1):
            for ci, key in enumerate(keys):
                cell = tbl.cell(ri, ci)
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGB_WHITE if ri % 2 == 1 else RGBColor(0xF7, 0xFA, 0xFE)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                _set_cell_border(cell)
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER
                p.text = str(row.get(key, "—"))
                p.font.name = "Calibri"
                p.font.size = Pt(11.5 if ci < 5 else 10.5)
                p.font.bold = True
                if key in ("Gradient (Ratio)", "Gradient (Degree)"):
                    p.font.color.rgb = RGB_RED
                else:
                    p.font.color.rgb = RGB_BLACK

    # ── Slide 4+: Individual Segment-Wise Zoomed Satellite Analysis ──
    for m, z_img in zoomed_imgs:
        slide_idx += 1
        sz = prs.slides.add_slide(blank)
        _add_slide_chrome(
            sz,
            f"Haul Road Gradient Report – Zoomed Segment Analysis ({m['interval']})",
            date_str,
            slide_idx,
            total_slides,
        )

        # Left: Zoomed Satellite Image
        sz.shapes.add_picture(_pil_to_bytes(z_img), Inches(0.25), Inches(0.82), width=Inches(8.15), height=Inches(6.10))

        # Right: Official Segment Details Card
        rx = Inches(8.62)
        rw = Inches(4.46)

        # Card Header Strip
        hdr = sz.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, rx, Inches(0.82), rw, Inches(0.56))
        hdr.fill.solid()
        hdr.fill.fore_color.rgb = RGB_RED
        hdr.line.fill.background()
        htf = hdr.text_frame
        htf.vertical_anchor = MSO_ANCHOR.MIDDLE
        hp = htf.paragraphs[0]
        hp.alignment = PP_ALIGN.CENTER
        hp.text = f"STEEP RED SEGMENT   |   {m['interval']}"
        hp.font.name = "Calibri"
        hp.font.size = Pt(14)
        hp.font.bold = True
        hp.font.color.rgb = RGB_WHITE

        # Segment Detail Specification Table
        signed_str = str(m.get("signed_angle", ""))
        pct_str    = str(m.get("grad_percent", ""))
        detail_rows = [
            ("Segment Interval",    m["interval"],                                     False),
            ("Path Distance",       f"{Number_fmt(m['distance_m'])} m",                False),
            ("Gradient (Ratio)",    m["grad_ratio"],                                   True),
            ("Gradient (Degree)",   f"{m['grad_deg']:.2f}°",                           True),
            ("Signed Angle",        signed_str or f"{m['grad_deg']:.2f}°",             False),
            ("Gradient (%)",        pct_str or "—",                                    False),
            ("Start Time",          m.get("start_time", "—"),                          False),
            ("End Time",            m.get("end_time", "—"),                            False),
            (f"Pin {m['start_marker']} (Lat, Lon)", f"{m['start_lat']:.6f}, {m['start_lon']:.6f}", False),
            (f"Pin {m['end_marker']} (Lat, Lon)",   f"{m['end_lat']:.6f}, {m['end_lon']:.6f}",     False),
        ]

        dtbl_shape = sz.shapes.add_table(len(detail_rows), 2, rx, Inches(1.48), rw, Inches(4.35))
        dtbl = dtbl_shape.table
        dtbl.columns[0].width = Inches(1.92)
        dtbl.columns[1].width = Inches(2.54)

        for ri, (lbl, val, is_red) in enumerate(detail_rows):
            c0 = dtbl.cell(ri, 0)
            c1 = dtbl.cell(ri, 1)
            c0.fill.solid()
            c0.fill.fore_color.rgb = RGB_SOFT_BG
            c1.fill.solid()
            c1.fill.fore_color.rgb = RGB_WHITE
            c0.vertical_anchor = MSO_ANCHOR.MIDDLE
            c1.vertical_anchor = MSO_ANCHOR.MIDDLE
            _set_cell_border(c0)
            _set_cell_border(c1)

            p0 = c0.text_frame.paragraphs[0]
            p0.text = lbl
            p0.font.name = "Calibri"
            p0.font.size = Pt(11)
            p0.font.bold = True
            p0.font.color.rgb = RGB_MUTED

            p1 = c1.text_frame.paragraphs[0]
            p1.text = str(val)
            p1.font.name = "Calibri"
            p1.font.size = Pt(12 if is_red else 11)
            p1.font.bold = True
            p1.font.color.rgb = RGB_RED if is_red else RGB_BLACK

        # Engineering Action Callout Box
        note_box = sz.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, rx, Inches(5.96), rw, Inches(0.96))
        note_box.fill.solid()
        note_box.fill.fore_color.rgb = RGB_RED_BG
        note_box.line.color.rgb = RGBColor(0xFC, 0xA5, 0xA5)
        ntf = note_box.text_frame
        ntf.word_wrap = True
        ntf.vertical_anchor = MSO_ANCHOR.MIDDLE
        ntf.margin_left = Inches(0.14)
        ntf.margin_right = Inches(0.14)
        np1 = ntf.paragraphs[0]
        np1.text = "Engineering Advisory"
        np1.font.name = "Calibri"
        np1.font.size = Pt(10.5)
        np1.font.bold = True
        np1.font.color.rgb = RGB_RED
        np2 = ntf.add_paragraph()
        np2.text = (
            f"Exceeds 1:10 (> 5.71°) haul road gradient limit over {Number_fmt(m['distance_m'])} m. "
            f"Recommended for site inspection, grading, or speed signage."
        )
        np2.font.name = "Calibri"
        np2.font.size = Pt(9.5)
        np2.font.color.rgb = RGB_BLACK

    prs.save(out_path)


def Number_fmt(val) -> str:
    try:
        return f"{float(val):.2f}"
    except Exception:
        return str(val)


# ─────────────────────────────────────────────────────────────────────────────
# Build Matching Landscape Widescreen PDF (.pdf) via ReportLab
# ─────────────────────────────────────────────────────────────────────────────
def _pdf_chrome(c: rl_canvas.Canvas, page_w: float, page_h: float, title: str, date_str: str, page_num: int, total_pages: int, footnote: str = ""):
    # Top Corporate Blue Banner
    c.setFillColor(rl_colors.HexColor(f"#{CORP_BLUE_HEX}"))
    c.rect(0.25 * inch, page_h - 0.68 * inch, page_w - 0.50 * inch, 0.54 * inch, stroke=0, fill=1)

    c.setFillColor(rl_colors.white)
    c.setFont("Helvetica-Bold", 19)
    c.drawString(0.45 * inch, page_h - 0.49 * inch, title)

    c.setFillColor(rl_colors.HexColor("#E0F2FE"))
    c.setFont("Helvetica-Bold", 11)
    c.drawRightString(page_w - 0.42 * inch, page_h - 0.47 * inch, f"Date: {date_str}")

    # Bottom Corporate Blue Rule
    c.setStrokeColor(rl_colors.HexColor(f"#{CORP_BLUE_HEX}"))
    c.setLineWidth(1.5)
    c.line(0.25 * inch, 0.42 * inch, page_w - 0.25 * inch, 0.42 * inch)

    c.setFillColor(rl_colors.HexColor(f"#{MUTED_HEX}"))
    c.setFont("Helvetica-Oblique" if footnote else "Helvetica", 8.5)
    footer_txt = footnote if footnote else f"Haul Road Gradient Analysis Report  |  Telemetry Date: {date_str}"
    c.drawString(0.25 * inch, 0.22 * inch, footer_txt[:155])

    c.setFillColor(rl_colors.HexColor(f"#{CORP_BLUE_HEX}"))
    c.setFont("Helvetica-Bold", 9.5)
    c.drawRightString(page_w - 0.25 * inch, 0.22 * inch, f"{page_num} / {total_pages}")


def build_pdf_report(
    out_path: str,
    meta: dict,
    segments: list,
    overview_img: Image.Image,
    marked_img: Image.Image,
    zoomed_imgs: list[tuple[dict, Image.Image]],
):
    page_w, page_h = 13.333 * inch, 7.5 * inch
    c = rl_canvas.Canvas(out_path, pagesize=(page_w, page_h))

    date_str = meta.get("date_str", "")
    rows_per_slide = 11
    table_chunks = [
        segments[i:i + rows_per_slide]
        for i in range(0, max(1, len(segments)), rows_per_slide)
    ] if segments else [[]]

    total_pages = 2 + len(table_chunks) + len(zoomed_imgs)
    pnum = 0

    # ── Page 1: Satellite Image Overview ──
    pnum += 1
    _pdf_chrome(c, page_w, page_h, "Haul Road Gradient Report – Satellite Image Overview", date_str, pnum, total_pages)
    c.drawImage(ImageReader(_pil_to_bytes(overview_img)), 0.25 * inch, 0.52 * inch, width=12.83 * inch, height=6.22 * inch)
    c.showPage()

    # ── Page 2: Segment Wise Analysis (Marked Map) ──
    pnum += 1
    pin_notes = ", ".join(
        f"{m['start_marker']} – Segment {2 * idx + 1}, {m['end_marker']} – Segment {2 * idx + 2}"
        for idx, (m, _) in enumerate(zoomed_imgs[:8])
    )
    _pdf_chrome(c, page_w, page_h, "Haul Road Gradient Report – Segment Wise Analysis", date_str, pnum, total_pages, footnote=pin_notes)
    c.drawImage(ImageReader(_pil_to_bytes(marked_img)), 0.25 * inch, 0.52 * inch, width=12.83 * inch, height=6.22 * inch)
    c.showPage()

    # ── Page 3+: Official Steep Red Segments Table ──
    headers = [
        "S.No.", "Segment Interval", "Distance (m)", "Gradient (Ratio)",
        "Gradient (Degree)", "Start Time", "End Time", "Start Coords (Lat, Lon)", "End Coords (Lat, Lon)"
    ]
    keys = [
        "S.No.", "Segment Interval", "Distance (m)", "Gradient (Ratio)",
        "Gradient (Degree)", "Start Time", "End Time", "Start Coordinates (Lat, Lon)", "End Coordinates (Lat, Lon)"
    ]
    col_w = [0.68, 1.48, 1.22, 1.38, 1.44, 1.56, 1.56, 1.75, 1.76]

    for chunk_idx, chunk in enumerate(table_chunks):
        pnum += 1
        suffix = f" (Part {chunk_idx + 1})" if len(table_chunks) > 1 else ""
        _pdf_chrome(c, page_w, page_h, f"Haul Road Gradient Report – Segment Wise Analysis{suffix}", date_str, pnum, total_pages)

        y_top = page_h - 0.88 * inch
        hdr_h = 0.48 * inch
        row_h = min(0.46 * inch, (5.4 * inch) / max(len(chunk), 1))

        # Header row
        x = 0.25 * inch
        c.setStrokeColor(rl_colors.HexColor(f"#{TABLE_BORDER_HEX}"))
        c.setLineWidth(0.75)
        for ci, h_txt in enumerate(headers):
            w = col_w[ci] * inch
            c.setFillColor(rl_colors.HexColor(f"#{TABLE_HEADER_HEX}"))
            c.rect(x, y_top - hdr_h, w, hdr_h, stroke=1, fill=1)
            c.setFillColor(rl_colors.white)
            c.setFont("Helvetica-Bold", 9.5)
            c.drawCentredString(x + w / 2, y_top - hdr_h / 2 - 3.5, h_txt)
            x += w

        # Data rows
        for ri, row in enumerate(chunk):
            ry = y_top - hdr_h - (ri + 1) * row_h
            x = 0.25 * inch
            bg = rl_colors.white if ri % 2 == 0 else rl_colors.HexColor(f"#{TABLE_ALT_HEX}")
            for ci, key in enumerate(keys):
                w = col_w[ci] * inch
                c.setFillColor(bg)
                c.rect(x, ry, w, row_h, stroke=1, fill=1)
                if key in ("Gradient (Ratio)", "Gradient (Degree)"):
                    c.setFillColor(rl_colors.HexColor(f"#{CRIMSON_HEX}"))
                    c.setFont("Helvetica-Bold", 10)
                else:
                    c.setFillColor(rl_colors.HexColor(f"#{DARK_INK_HEX}"))
                    c.setFont("Helvetica-Bold" if ci < 3 else "Helvetica", 9.2)
                c.drawCentredString(x + w / 2, ry + row_h / 2 - 3.5, str(row.get(key, "—")))
                x += w
        c.showPage()

    # ── Page 4+: Zoomed Segment Analysis Pages ──
    for m, z_img in zoomed_imgs:
        pnum += 1
        _pdf_chrome(
            c, page_w, page_h,
            f"Haul Road Gradient Report – Zoomed Segment Analysis ({m['interval']})",
            date_str, pnum, total_pages,
        )

        # Left zoomed satellite image
        c.drawImage(ImageReader(_pil_to_bytes(z_img)), 0.25 * inch, 0.56 * inch, width=8.15 * inch, height=6.12 * inch)

        # Right panel header
        rx = 8.62 * inch
        rw = 4.46 * inch
        c.setFillColor(rl_colors.HexColor(f"#{CRIMSON_HEX}"))
        c.roundRect(rx, page_h - 1.38 * inch, rw, 0.52 * inch, 6, stroke=0, fill=1)
        c.setFillColor(rl_colors.white)
        c.setFont("Helvetica-Bold", 12)
        c.drawCentredString(rx + rw / 2, page_h - 1.18 * inch, f"STEEP RED SEGMENT  |  {m['interval']}")

        detail_rows = [
            ("Segment Interval",                    m["interval"],                                              False),
            ("Path Distance",                       f"{Number_fmt(m['distance_m'])} m",                         False),
            ("Gradient (Ratio)",                    m["grad_ratio"],                                            True),
            ("Gradient (Degree)",                   f"{m['grad_deg']:.2f}°",                                    True),
            ("Signed Angle",                        str(m.get("signed_angle", f"{m['grad_deg']:.2f}°")),        False),
            ("Gradient (%)",                        str(m.get("grad_percent", "—")),                            False),
            ("Start Time",                          m.get("start_time", "—"),                                   False),
            ("End Time",                            m.get("end_time", "—"),                                     False),
            (f"Pin {m['start_marker']} (Lat, Lon)", f"{m['start_lat']:.6f}, {m['start_lon']:.6f}",              False),
            (f"Pin {m['end_marker']} (Lat, Lon)",   f"{m['end_lat']:.6f}, {m['end_lon']:.6f}",                  False),
        ]

        y_cursor = page_h - 1.50 * inch
        rh = 0.43 * inch
        w0, w1 = 1.92 * inch, 2.54 * inch
        c.setStrokeColor(rl_colors.HexColor(f"#{TABLE_BORDER_HEX}"))
        c.setLineWidth(0.7)

        for lbl, val, is_red in detail_rows:
            y_cursor -= rh
            c.setFillColor(rl_colors.HexColor("#F5F8FC"))
            c.rect(rx, y_cursor, w0, rh, stroke=1, fill=1)
            c.setFillColor(rl_colors.white)
            c.rect(rx + w0, y_cursor, w1, rh, stroke=1, fill=1)

            c.setFillColor(rl_colors.HexColor(f"#{MUTED_HEX}"))
            c.setFont("Helvetica-Bold", 9.2)
            c.drawString(rx + 8, y_cursor + rh / 2 - 3.5, lbl)

            c.setFillColor(rl_colors.HexColor(f"#{CRIMSON_HEX}" if is_red else f"#{DARK_INK_HEX}"))
            c.setFont("Helvetica-Bold", 10.5 if is_red else 9.5)
            c.drawString(rx + w0 + 8, y_cursor + rh / 2 - 3.5, str(val))

        # Advisory box
        c.setFillColor(rl_colors.HexColor("#FEF2F2"))
        c.setStrokeColor(rl_colors.HexColor("#FCA5A5"))
        c.roundRect(rx, 0.56 * inch, rw, 0.92 * inch, 6, stroke=1, fill=1)
        c.setFillColor(rl_colors.HexColor(f"#{CRIMSON_HEX}"))
        c.setFont("Helvetica-Bold", 9.5)
        c.drawString(rx + 10, 1.24 * inch, "Engineering Advisory")
        c.setFillColor(rl_colors.HexColor(f"#{DARK_INK_HEX}"))
        c.setFont("Helvetica", 8.8)
        c.drawString(rx + 10, 1.00 * inch, f"Exceeds 1:10 (> 5.71 deg) haul road gradient limit over {Number_fmt(m['distance_m'])} m.")
        c.drawString(rx + 10, 0.78 * inch, "Recommended for site inspection, re-grading, or speed signage.")

        c.showPage()

    c.save()


# ─────────────────────────────────────────────────────────────────────────────
# Main Entry Point
# ─────────────────────────────────────────────────────────────────────────────
def generate_official_reports(job_data: dict, output_dir: str) -> dict:
    """
    Renders Google Satellite Overview, Marked Overview, and per-segment Zoomed
    maps, then exports both an official PowerPoint (.pptx) and PDF (.pdf).
    """
    meta         = job_data["meta"]
    segments     = job_data.get("segments", [])
    kml_segments = job_data.get("kml_segments", [])
    markers      = job_data.get("markers_preview", [])

    # Enrich markers with signed_angle & grad_percent from summary rows
    row_by_interval = {r["Segment Interval"]: r for r in segments}
    enriched_markers = []
    for m in markers:
        r = row_by_interval.get(m["interval"], {})
        enriched_markers.append({
            **m,
            "signed_angle": r.get("Signed Angle (°)", f"{m['grad_deg']:.2f}°"),
            "grad_percent": r.get("Gradient (%)", "—"),
        })

    date_str = meta.get("date_str", "report")
    pptx_filename = f"Haul Road Gradient Report({date_str}).pptx"
    pdf_filename  = f"Haul Road Gradient Report({date_str}).pdf"
    pptx_path     = os.path.join(output_dir, pptx_filename)
    pdf_path      = os.path.join(output_dir, pdf_filename)

    # Shared tile cache across all map renders in this report
    tile_cache: dict = {}

    overview_img = render_satellite_map(
        kml_segments, enriched_markers, width=1600, height=780,
        tile_cache=tile_cache, show_pins=False, focus_marker=None, compact_legend=False,
    )
    marked_img = render_satellite_map(
        kml_segments, enriched_markers, width=1600, height=780,
        tile_cache=tile_cache, show_pins=True, focus_marker=None, compact_legend=False,
    )

    zoomed_imgs = []
    for m in enriched_markers:
        z_img = render_satellite_map(
            kml_segments, enriched_markers, width=1060, height=800,
            tile_cache=tile_cache, show_pins=True, focus_marker=m, compact_legend=True,
        )
        zoomed_imgs.append((m, z_img))

    build_pptx_report(pptx_path, meta, segments, overview_img, marked_img, zoomed_imgs)
    build_pdf_report(pdf_path, meta, segments, overview_img, marked_img, zoomed_imgs)

    return {
        "report_pptx": pptx_filename,
        "report_pdf":  pdf_filename,
        "slide_count": 2 + max(1, math.ceil(len(segments) / 11)) + len(zoomed_imgs),
    }
