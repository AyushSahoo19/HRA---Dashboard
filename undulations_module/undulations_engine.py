"""
undulations_engine.py
---------------------
Unified, web-ready Haul Road Undulations analysis engine faithfully implementing
the complete pipeline defined in Base_Scripts/prompt.md and Base_Scripts/*.py:

  1. Load raw or pre-processed Komatsu/Komnet telemetry (.csv, .xlsx, .xlsm, .xls)
  2. Calculate Rack and Bias from the 4 suspension pressure cylinders (if absent):
       Rack = ((Sus_Press_FR_komnet + Sus_Press_RL_komnet) - (Sus_Press_FL_komnet + Sus_Press_RR_komnet)) / 10.0
       Bias = ((Sus_Press_FR_komnet + Sus_Press_RR_komnet) - (Sus_Press_FL_komnet + Sus_Press_RL_komnet)) / 10.0
  3. Convert DDMM.MMMM GPS coordinates (N/S/E/W) to decimal degrees
  4. Split paths whenever consecutive GPS_Time gaps exceed MAX_GAP_SECONDS (30 s)
  5. Skip zero-length line segments (prevents Google Earth geometry errors)
  6. Generate colored KML files (Blue <12, Green 12..threshold, Red >threshold)
     with deduplicated red warning markers (R1..Rn, B1..Bn)
  7. Generate deduplicated Rack_High_Pressure.csv and Bias_High_Pressure.csv
     (5-decimal coordinate rounding ~1 m, keeping highest |value|, preserving order)
  8. Package individual files, per-threshold ZIPs, or full structured ZIP archives.
"""

from __future__ import annotations

import csv
import datetime
import io
import os
import re
import zipfile
from dataclasses import dataclass, field
from typing import Any, BinaryIO, Dict, Iterable, List, Optional, Sequence, Tuple, Union
from xml.sax.saxutils import escape as xml_escape

# ── Constants (mirrored from Base_Scripts) ───────────────────────────────────
MAX_GAP_SECONDS = 30
COORD_PRECISION = 5  # ~1 m resolution for coordinate deduplication
LOW_PRESSURE_CUTOFF = 12.0

RAW_SUSPENSION_COLUMNS = (
    "Sus_Press_FR_komnet",
    "Sus_Press_FL_komnet",
    "Sus_Press_RR_komnet",
    "Sus_Press_RL_komnet",
)
REQUIRED_GPS_COLUMNS = ("GPS_Latitude", "GPS_Longitude", "GPS_Time")

MONTH_ABBR = {
    1: "Jan",
    2: "Feb",
    3: "Mar",
    4: "Apr",
    5: "May",
    6: "Jun",
    7: "Jul",
    8: "Aug",
    9: "Sept",
    10: "Oct",
    11: "Nov",
    12: "Dec",
}


class UndulationAnalysisError(ValueError):
    """Raised when the uploaded dataset cannot be parsed or lacks required columns."""


@dataclass(frozen=True)
class ThresholdConfig:
    """Configuration for a single undulation pressure threshold (kPa)."""

    value: float
    key: str
    band: str
    label: str
    severity: str
    use_dataset_label: bool = False

    def folder_name(self, dataset_label: Optional[str] = None) -> str:
        if self.use_dataset_label and dataset_label:
            return f"Output_{dataset_label}"
        return f"Output_{self.key}"

    def rack_kml_filename(self, dataset_label: Optional[str] = None) -> str:
        if self.use_dataset_label and dataset_label:
            return f"Rack_{dataset_label}.kml"
        return f"Rack_{self.key}.kml"

    def bias_kml_filename(self, dataset_label: Optional[str] = None) -> str:
        if self.use_dataset_label and dataset_label:
            return f"Bias_{dataset_label}.kml"
        return f"Bias_{self.key}.kml"

    def kml_doc_suffix(self, dataset_label: Optional[str] = None) -> str:
        val_str = format_threshold_number(self.value)
        prefix = f"{dataset_label} " if dataset_label else ""
        return f"({prefix}>{val_str})"


@dataclass
class DeduplicationStats:
    original_rows: int = 0
    unique_coords: int = 0
    removed_rows: int = 0
    duplicate_groups: int = 0
    large_clusters: int = 0  # >= 5 rows at same rounded coordinate

    def to_dict(self) -> Dict[str, int]:
        return {
            "original_rows": self.original_rows,
            "unique_coords": self.unique_coords,
            "removed_rows": self.removed_rows,
            "duplicate_groups": self.duplicate_groups,
            "large_clusters": self.large_clusters,
        }


@dataclass
class HighPressurePoint:
    point_name: str
    latitude: float
    longitude: float
    value: float
    abs_value: float

    def to_dict(self) -> Dict[str, Any]:
        return {
            "point_name": self.point_name,
            "latitude": self.latitude,
            "longitude": self.longitude,
            "value": self.value,
            "abs_value": self.abs_value,
        }


@dataclass
class ThresholdOutput:
    """Complete output artifacts and structured data for one threshold range."""

    config: ThresholdConfig
    folder_name: str
    rack_kml_filename: str
    bias_kml_filename: str
    rack_csv_filename: str
    bias_csv_filename: str
    rack_kml_content: str
    bias_kml_content: str
    rack_csv_content: str
    bias_csv_content: str
    rack_points: List[HighPressurePoint]
    bias_points: List[HighPressurePoint]
    rack_dedup_stats: DeduplicationStats
    bias_dedup_stats: DeduplicationStats

    def to_summary_dict(self, base_download_url: Optional[str] = None) -> Dict[str, Any]:
        key = self.config.key
        files: Dict[str, Dict[str, Any]] = {
            "rack_kml": {
                "filename": self.rack_kml_filename,
                "mime_type": "application/vnd.google-earth.kml+xml",
                "size_bytes": len(self.rack_kml_content.encode("utf-8")),
            },
            "bias_kml": {
                "filename": self.bias_kml_filename,
                "mime_type": "application/vnd.google-earth.kml+xml",
                "size_bytes": len(self.bias_kml_content.encode("utf-8")),
            },
            "rack_csv": {
                "filename": self.rack_csv_filename,
                "mime_type": "text/csv",
                "size_bytes": len(self.rack_csv_content.encode("utf-8")),
            },
            "bias_csv": {
                "filename": self.bias_csv_filename,
                "mime_type": "text/csv",
                "size_bytes": len(self.bias_csv_content.encode("utf-8")),
            },
        }
        if base_download_url:
            prefix = base_download_url.rstrip("/")
            for kind, meta in files.items():
                meta["download_url"] = f"{prefix}/{key}/{kind}"

        rack_max = max((p.abs_value for p in self.rack_points), default=0.0)
        bias_max = max((p.abs_value for p in self.bias_points), default=0.0)

        result: Dict[str, Any] = {
            "key": key,
            "threshold_kpa": self.config.value,
            "band": self.config.band,
            "label": self.config.label,
            "severity": self.config.severity,
            "folder_name": self.folder_name,
            "rack_count": len(self.rack_points),
            "bias_count": len(self.bias_points),
            "total_undulations": len(self.rack_points) + len(self.bias_points),
            "max_abs_rack_kpa": round(rack_max, 2),
            "max_abs_bias_kpa": round(bias_max, 2),
            "rack_dedup_stats": self.rack_dedup_stats.to_dict(),
            "bias_dedup_stats": self.bias_dedup_stats.to_dict(),
            "rack_points": [p.to_dict() for p in self.rack_points],
            "bias_points": [p.to_dict() for p in self.bias_points],
            "files": files,
        }
        if base_download_url:
            result["zip_download_url"] = f"{base_download_url.rstrip('/')}/{key}/zip"
        return result


@dataclass
class AnalysisResult:
    """Full analysis result returned by analyze_file / analyze_bytes."""

    source_filename: str
    dataset_label: str
    processed_csv_filename: str
    processed_csv_content: str
    rack_bias_calculated: bool
    total_rows: int
    valid_gps_points: int
    route_segment_count: int
    session_splits: int
    max_abs_rack_kpa: float
    max_abs_bias_kpa: float
    bounds: Optional[Dict[str, float]]
    thresholds: Dict[str, ThresholdOutput]
    route_segments: List[Dict[str, Any]] = field(default_factory=list)

    def get_file(self, threshold_key: str, file_kind: str) -> Tuple[str, bytes, str]:
        """Return (filename, content_bytes, mime_type) for a requested artifact."""
        if threshold_key not in self.thresholds:
            raise KeyError(f"Unknown threshold key: {threshold_key}")
        out = self.thresholds[threshold_key]
        mapping = {
            "rack_kml": (
                out.rack_kml_filename,
                out.rack_kml_content.encode("utf-8"),
                "application/vnd.google-earth.kml+xml",
            ),
            "bias_kml": (
                out.bias_kml_filename,
                out.bias_kml_content.encode("utf-8"),
                "application/vnd.google-earth.kml+xml",
            ),
            "rack_csv": (
                out.rack_csv_filename,
                out.rack_csv_content.encode("utf-8"),
                "text/csv; charset=utf-8",
            ),
            "bias_csv": (
                out.bias_csv_filename,
                out.bias_csv_content.encode("utf-8"),
                "text/csv; charset=utf-8",
            ),
        }
        if file_kind not in mapping:
            raise KeyError(
                f"Unknown file kind '{file_kind}'. Expected one of: {', '.join(mapping)}"
            )
        return mapping[file_kind]

    def build_threshold_zip(self, threshold_key: str) -> Tuple[str, bytes]:
        """Build an in-memory ZIP archive containing the KML & CSV outputs for one threshold."""
        if threshold_key not in self.thresholds:
            raise KeyError(f"Unknown threshold key: {threshold_key}")
        out = self.thresholds[threshold_key]
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(f"{out.folder_name}/{out.rack_kml_filename}", out.rack_kml_content)
            zf.writestr(f"{out.folder_name}/{out.bias_kml_filename}", out.bias_kml_content)
            zf.writestr(f"{out.folder_name}/{out.rack_csv_filename}", out.rack_csv_content)
            zf.writestr(f"{out.folder_name}/{out.bias_csv_filename}", out.bias_csv_content)
        return f"{out.folder_name}.zip", buf.getvalue()

    def build_full_zip(self, include_processed_csv: bool = True) -> Tuple[str, bytes]:
        """Build an in-memory ZIP archive with all Output_* folders + optional _processed.csv."""
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            if include_processed_csv:
                zf.writestr(self.processed_csv_filename, self.processed_csv_content)
            for out in self.thresholds.values():
                zf.writestr(
                    f"{out.folder_name}/{out.rack_kml_filename}", out.rack_kml_content
                )
                zf.writestr(
                    f"{out.folder_name}/{out.bias_kml_filename}", out.bias_kml_content
                )
                zf.writestr(
                    f"{out.folder_name}/{out.rack_csv_filename}", out.rack_csv_content
                )
                zf.writestr(
                    f"{out.folder_name}/{out.bias_csv_filename}", out.bias_csv_content
                )
        safe_label = sanitize_slug(self.dataset_label) or "Undulations"
        return f"{safe_label}_Undulations_Outputs.zip", buf.getvalue()

    def write_to_directory(
        self, output_root: str, include_processed_csv: bool = True
    ) -> List[str]:
        """Write the full Output_* folder structure and _processed.csv to disk."""
        os.makedirs(output_root, exist_ok=True)
        written: List[str] = []
        if include_processed_csv:
            proc_path = os.path.join(output_root, self.processed_csv_filename)
            with open(proc_path, "w", encoding="utf-8", newline="") as f:
                f.write(self.processed_csv_content)
            written.append(proc_path)

        for out in self.thresholds.values():
            folder_path = os.path.join(output_root, out.folder_name)
            os.makedirs(folder_path, exist_ok=True)
            for fname, content in (
                (out.rack_kml_filename, out.rack_kml_content),
                (out.bias_kml_filename, out.bias_kml_content),
                (out.rack_csv_filename, out.rack_csv_content),
                (out.bias_csv_filename, out.bias_csv_content),
            ):
                fpath = os.path.join(folder_path, fname)
                with open(fpath, "w", encoding="utf-8", newline="") as f:
                    f.write(content)
                written.append(fpath)
        return written

    def to_summary_dict(
        self,
        base_download_url: Optional[str] = None,
        include_route: bool = False,
    ) -> Dict[str, Any]:
        """Serialize analysis metadata, KPIs, and per-threshold outputs to JSON-safe dict."""
        summary: Dict[str, Any] = {
            "source_filename": self.source_filename,
            "dataset_label": self.dataset_label,
            "processed_csv_filename": self.processed_csv_filename,
            "rack_bias_calculated": self.rack_bias_calculated,
            "stats": {
                "total_rows": self.total_rows,
                "valid_gps_points": self.valid_gps_points,
                "route_segment_count": self.route_segment_count,
                "session_splits": self.session_splits,
                "max_abs_rack_kpa": round(self.max_abs_rack_kpa, 2),
                "max_abs_bias_kpa": round(self.max_abs_bias_kpa, 2),
                "bounds": self.bounds,
            },
            "thresholds": [
                out.to_summary_dict(base_download_url=base_download_url)
                for out in self.thresholds.values()
            ],
        }
        if base_download_url:
            prefix = base_download_url.rstrip("/")
            summary["downloads"] = {
                "processed_csv_url": f"{prefix}/processed-csv",
                "all_zip_url": f"{prefix}/all-zip",
            }
        if include_route:
            summary["route_segments"] = self.route_segments
        return summary


# ── Threshold Presets & Helpers ──────────────────────────────────────────────

def format_threshold_number(value: float) -> str:
    """Format 14.0 -> '14', 14.5 -> '14.5', 16.1 -> '16.1'."""
    if float(value).is_integer():
        return str(int(value))
    return f"{value:g}"


def threshold_key_from_value(value: float) -> str:
    """Format 14.0 -> '14', 14.5 -> '14_5', 16.1 -> '16_1'."""
    return format_threshold_number(value).replace(".", "_")


def band_from_value(value: float) -> str:
    """Map threshold value into user-facing band ('14+', '16+', '17+', '18+')."""
    if value < 16.0:
        return "14+"
    if value < 17.0:
        return "16+"
    if value < 18.0:
        return "17+"
    return "18+"


def severity_from_value(value: float) -> str:
    if value < 14.5:
        return "Moderate"
    if value < 16.0:
        return "Elevated"
    if value < 17.0:
        return "High"
    if value < 18.0:
        return "Severe"
    return "Critical"


def get_preset_thresholds(preset: str = "official") -> List[ThresholdConfig]:
    """
    Return predefined threshold configurations:
      - 'official'      : [14.0, 14.5, 16.1, 17.5, 18.9] (exact Base_Scripts/prompt.md pipeline)
      - 'integer_bands' : [14.0, 16.0, 17.0, 18.0]       (simplified >14, >16, >17, >18 bands)
    """
    p = (preset or "official").strip().lower()
    if p == "official":
        return [
            ThresholdConfig(14.0, "14", "14+", "> 14.0 kPa", "Moderate", False),
            ThresholdConfig(14.5, "14_5", "14+", "> 14.5 kPa", "Elevated", False),
            ThresholdConfig(16.1, "16_1", "16+", "> 16.1 kPa (Default)", "High", True),
            ThresholdConfig(17.5, "17_5", "17+", "> 17.5 kPa", "Severe", False),
            ThresholdConfig(18.9, "18_9", "18+", "> 18.9 kPa", "Critical", False),
        ]
    if p in ("integer_bands", "integer", "bands", "simple"):
        return [
            ThresholdConfig(14.0, "14", "14+", "> 14 kPa", "Moderate", False),
            ThresholdConfig(16.0, "16", "16+", "> 16 kPa", "High", False),
            ThresholdConfig(17.0, "17", "17+", "> 17 kPa", "Severe", False),
            ThresholdConfig(18.0, "18", "18+", "> 18 kPa", "Critical", False),
        ]
    raise UndulationAnalysisError(
        f"Unknown threshold preset '{preset}'. Use 'official' or 'integer_bands'."
    )


def build_custom_thresholds(values: Sequence[float]) -> List[ThresholdConfig]:
    """Build ThresholdConfig entries for an arbitrary list of kPa values."""
    configs: List[ThresholdConfig] = []
    seen: set[str] = set()
    for raw in values:
        v = float(raw)
        if v <= 0:
            raise UndulationAnalysisError(f"Threshold must be positive, got {raw}")
        key = threshold_key_from_value(v)
        if key in seen:
            continue
        seen.add(key)
        val_str = format_threshold_number(v)
        is_default = abs(v - 16.1) < 1e-9
        configs.append(
            ThresholdConfig(
                value=v,
                key=key,
                band=band_from_value(v),
                label=f"> {val_str} kPa" + (" (Default)" if is_default else ""),
                severity=severity_from_value(v),
                use_dataset_label=is_default,
            )
        )
    if not configs:
        raise UndulationAnalysisError("At least one threshold value must be provided.")
    return sorted(configs, key=lambda c: c.value)


def sanitize_slug(text: str) -> str:
    """Keep only alphanumeric, underscore, and hyphen characters for safe filenames."""
    return re.sub(r"[^A-Za-z0-9_-]+", "_", text.strip()).strip("_")


def infer_dataset_label(filename: str) -> str:
    """
    Infer a concise label like 'Nov5' from Komatsu dump filenames such as
    'RD20261105091450-HD785-7-N11266.csv', falling back to a sanitized file stem.
    """
    stem = os.path.splitext(os.path.basename(filename))[0]
    match = re.search(r"RD\d{4}(\d{2})(\d{2})", stem, flags=re.IGNORECASE)
    if match:
        month_num = int(match.group(1))
        day_num = int(match.group(2))
        if 1 <= month_num <= 12 and 1 <= day_num <= 31:
            return f"{MONTH_ABBR[month_num]}{day_num}"
    return sanitize_slug(stem) or "Dataset"


# ── Parsing Helpers (Exact Base_Scripts Parity + Excel Safety) ───────────────

def parse_coordinate(coord_val: Any) -> Optional[float]:
    """
    Parse coordinate in Komnet DDMM.MMMM format (e.g., N2156.7591, E08522.9615)
    into signed decimal degrees.
    """
    if coord_val is None:
        return None
    coord_str = str(coord_val).strip()
    if not coord_str:
        return None

    direction = coord_str[0].upper()
    if direction not in ("N", "S", "E", "W"):
        return None

    value_str = coord_str[1:].strip()
    try:
        float(value_str)
    except ValueError:
        return None

    decimal_point_index = value_str.find(".")
    if decimal_point_index == -1:
        return None

    integer_part = value_str[:decimal_point_index]
    fractional_part = value_str[decimal_point_index:]

    if len(integer_part) < 3:
        degrees = 0.0
        minutes = float(value_str)
    else:
        minutes_str = integer_part[-2:] + fractional_part
        degrees_str = integer_part[:-2]
        degrees = float(degrees_str)
        minutes = float(minutes_str)

    decimal_degrees = degrees + (minutes / 60.0)
    if direction in ("S", "W"):
        decimal_degrees = -decimal_degrees
    return decimal_degrees


def parse_gps_time(time_val: Any) -> Optional[int]:
    """
    Parse GPS_Time into seconds since midnight.
    Handles:
      - Raw CSV strings: '034455.000', '110257.000', '44006'
      - Excel numeric cells: 34455.0, 34455, 110257.0
      - Excel time/datetime cells: datetime.time(3, 44, 55)
      - Colon-delimited time strings: '03:44:55'
    """
    if time_val is None:
        return None
    if isinstance(time_val, datetime.datetime):
        return time_val.hour * 3600 + time_val.minute * 60 + time_val.second
    if isinstance(time_val, datetime.time):
        return time_val.hour * 3600 + time_val.minute * 60 + time_val.second

    raw = str(time_val).strip()
    if not raw:
        return None

    if ":" in raw:
        parts = raw.split(":")
        try:
            h = int(parts[0])
            m = int(parts[1])
            s = int(float(parts[2])) if len(parts) > 2 else 0
            return h * 3600 + m * 60 + s
        except (ValueError, IndexError):
            return None

    try:
        # Strip fractional seconds (.000 or Excel .0) BEFORE zero-padding to HHMMSS
        integer_part = raw.split(".")[0].strip()
        if not integer_part:
            return None
        t = integer_part.zfill(6)
        h = int(t[0:2])
        m = int(t[2:4])
        s = int(t[4:6])
        return h * 3600 + m * 60 + s
    except Exception:
        return None


def _cell_to_str(val: Any) -> str:
    """Convert an Excel/CSV cell value into a clean string representation."""
    if val is None:
        return ""
    if isinstance(val, datetime.datetime):
        return val.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(val, datetime.date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, datetime.time):
        return val.strftime("%H%M%S")
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val)


def _locate_header_and_rows(raw_rows: List[List[str]]) -> Tuple[List[str], List[List[str]]]:
    """Find the header row (handles optional blank or title rows in Excel sheets)."""
    expected_markers = set(REQUIRED_GPS_COLUMNS) | set(RAW_SUSPENSION_COLUMNS) | {"Rack", "Bias"}
    for idx, row in enumerate(raw_rows[:20]):
        cleaned = {cell.strip() for cell in row if cell is not None}
        if len(cleaned & expected_markers) >= 3:
            header = list(row)
            data_rows = [r for r in raw_rows[idx + 1 :] if any(c.strip() for c in r)]
            return header, data_rows

    # Fallback: first non-empty row
    for idx, row in enumerate(raw_rows):
        if any(cell.strip() for cell in row):
            return list(row), [r for r in raw_rows[idx + 1 :] if any(c.strip() for c in r)]

    raise UndulationAnalysisError("Uploaded file is empty or contains no readable rows.")


def load_tabular_bytes(
    data: bytes,
    filename: str,
    sheet_name: Optional[str] = None,
) -> Tuple[List[str], List[List[str]]]:
    """Parse CSV (.csv) or Excel (.xlsx, .xlsm, .xls) bytes into (header, rows)."""
    ext = os.path.splitext(filename.lower())[1]

    if ext in (".xlsx", ".xlsm"):
        try:
            import openpyxl
        except ImportError as exc:
            raise UndulationAnalysisError(
                "openpyxl is required to parse .xlsx/.xlsm Excel files. "
                "Install it with: pip install openpyxl"
            ) from exc

        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        try:
            ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
            raw_rows: List[List[str]] = []
            for row in ws.iter_rows(values_only=True):
                raw_rows.append([_cell_to_str(cell) for cell in row])
        finally:
            wb.close()
        return _locate_header_and_rows(raw_rows)

    if ext == ".xls":
        try:
            import xlrd
        except ImportError as exc:
            raise UndulationAnalysisError(
                "xlrd is required to parse legacy .xls files (pip install xlrd), "
                "or re-save the workbook as .xlsx or .csv."
            ) from exc

        book = xlrd.open_workbook(file_contents=data)
        sheet = book.sheet_by_name(sheet_name) if sheet_name else book.sheet_by_index(0)
        raw_rows = [
            [_cell_to_str(sheet.cell_value(r, c)) for c in range(sheet.ncols)]
            for r in range(sheet.nrows)
        ]
        return _locate_header_and_rows(raw_rows)

    # Default: CSV (handles UTF-8 BOM and Latin-1 fallback)
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = data.decode("latin-1")

    reader = csv.reader(io.StringIO(text))
    raw_rows = list(reader)
    return _locate_header_and_rows(raw_rows)


# ── Step 1: Rack & Bias Calculation (calculate_rack_bias.py parity) ──────────

def ensure_rack_and_bias(
    header: List[str], rows: List[List[str]]
) -> Tuple[List[str], List[List[str]], bool]:
    """
    Ensure 'Rack' and 'Bias' columns exist in the dataset.
    Returns (new_header, processed_rows, was_calculated).
    """
    header_out = list(header)
    header_clean = [h.strip() for h in header_out]

    if "Rack" in header_clean and "Bias" in header_clean:
        return header_out, [list(r) for r in rows], False

    missing_raw = [col for col in RAW_SUSPENSION_COLUMNS if col not in header_clean]
    if missing_raw:
        raise UndulationAnalysisError(
            "Dataset is missing 'Rack'/'Bias' columns AND missing raw suspension "
            f"pressure columns: {', '.join(missing_raw)}"
        )

    fr_idx = header_clean.index("Sus_Press_FR_komnet")
    fl_idx = header_clean.index("Sus_Press_FL_komnet")
    rr_idx = header_clean.index("Sus_Press_RR_komnet")
    rl_idx = header_clean.index("Sus_Press_RL_komnet")

    add_rack = "Rack" not in header_clean
    add_bias = "Bias" not in header_clean
    base_len = len(header_out)
    if add_rack:
        header_out.append("Rack")
    if add_bias:
        header_out.append("Bias")

    processed_rows: List[List[str]] = []
    for row in rows:
        out_row = list(row)
        if len(out_row) < base_len:
            out_row.extend([""] * (base_len - len(out_row)))
        try:
            fr = float(out_row[fr_idx])
            fl = float(out_row[fl_idx])
            rr = float(out_row[rr_idx])
            rl = float(out_row[rl_idx])
            rack = ((fr + rl) - (fl + rr)) / 10.0
            bias = ((fr + rr) - (fl + rl)) / 10.0
            rack_str = f"{rack:.2f}"
            bias_str = f"{bias:.2f}"
        except (IndexError, ValueError):
            rack_str = "0.00"
            bias_str = "0.00"

        if add_rack:
            out_row.append(rack_str)
        if add_bias:
            out_row.append(bias_str)
        processed_rows.append(out_row)

    return header_out, processed_rows, True


def serialize_csv(header: Sequence[str], rows: Iterable[Sequence[Any]]) -> str:
    """Serialize header + rows into standard RFC-4180 CSV text (CRLF-normalized to LF or standard)."""
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\n")
    writer.writerow(header)
    writer.writerows(rows)
    return buf.getvalue()


# ── Step 2 & 3: KML / CSV Generation & Deduplication ─────────────────────────

def _style_url(abs_val: float, threshold: float) -> str:
    if abs_val < LOW_PRESSURE_CUTOFF:
        return "#style_trans_blue"
    if abs_val <= threshold:
        return "#style_trans_green"
    return "#style_trans_red"


def _build_kml_document(doc_name: str, body_parts: List[str]) -> str:
    safe_name = xml_escape(doc_name)
    kml_header = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<kml xmlns="http://www.opengis.net/kml/2.2">\n'
        "  <Document>\n"
        f"    <name>{safe_name}</name>\n"
        '    <Style id="style_trans_blue">\n'
        "      <LineStyle>\n"
        "        <color>40ff0000</color>\n"
        "        <width>4</width>\n"
        "      </LineStyle>\n"
        "    </Style>\n"
        '    <Style id="style_trans_green">\n'
        "      <LineStyle>\n"
        "        <color>4000ff00</color>\n"
        "        <width>4</width>\n"
        "      </LineStyle>\n"
        "    </Style>\n"
        '    <Style id="style_trans_red">\n'
        "      <LineStyle>\n"
        "        <color>400000ff</color>\n"
        "        <width>4</width>\n"
        "      </LineStyle>\n"
        "    </Style>\n"
        '    <Style id="style_trans_black">\n'
        "      <LineStyle>\n"
        "        <color>40000000</color>\n"
        "        <width>4</width>\n"
        "      </LineStyle>\n"
        "    </Style>\n"
        '    <Style id="style_red_spot">\n'
        "      <IconStyle>\n"
        "        <color>ff0000ff</color>\n"
        "        <scale>0.6</scale>\n"
        "        <Icon>\n"
        "          <href>http://maps.google.com/mapfiles/kml/pal2/icon18.png</href>\n"
        "        </Icon>\n"
        "      </IconStyle>\n"
        "    </Style>\n"
    )
    kml_footer = "  </Document>\n</kml>\n"
    return kml_header + "".join(body_parts) + kml_footer


def _deduplicate_candidates(
    candidates: List[Dict[str, float]], label_prefix: str
) -> Tuple[List[HighPressurePoint], DeduplicationStats]:
    """
    Deduplicate high-pressure points by (round(lat, 5), round(lon, 5)),
    keeping the entry with the highest |value|, preserving first-occurrence order,
    and renumbering sequentially (R1..Rn or B1..Bn).
    """
    best: Dict[Tuple[float, float], Dict[str, float]] = {}
    group_sizes: Dict[Tuple[float, float], int] = {}

    for c in candidates:
        coord_key = (round(c["lat"], COORD_PRECISION), round(c["lon"], COORD_PRECISION))
        group_sizes[coord_key] = group_sizes.get(coord_key, 0) + 1
        if coord_key not in best or c["abs_val"] > best[coord_key]["abs_val"]:
            best[coord_key] = c

    seen: set[Tuple[float, float]] = set()
    ordered_points: List[HighPressurePoint] = []
    counter = 1
    for c in candidates:
        coord_key = (round(c["lat"], COORD_PRECISION), round(c["lon"], COORD_PRECISION))
        if coord_key not in seen:
            seen.add(coord_key)
            chosen = best[coord_key]
            ordered_points.append(
                HighPressurePoint(
                    point_name=f"{label_prefix}{counter}",
                    latitude=chosen["lat"],
                    longitude=chosen["lon"],
                    value=chosen["val"],
                    abs_value=chosen["abs_val"],
                )
            )
            counter += 1

    duplicates = {k: v for k, v in group_sizes.items() if v > 1}
    large_clusters = {k: v for k, v in duplicates.items() if v >= 5}
    stats = DeduplicationStats(
        original_rows=len(candidates),
        unique_coords=len(ordered_points),
        removed_rows=len(candidates) - len(ordered_points),
        duplicate_groups=len(duplicates),
        large_clusters=len(large_clusters),
    )
    return ordered_points, stats


def _generate_metric_output(
    points: List[Dict[str, Any]],
    metric_key: str,
    threshold: float,
    label_prefix: str,
    doc_name: str,
    csv_value_header: str,
) -> Tuple[str, str, List[HighPressurePoint], DeduplicationStats]:
    """Generate KML content, deduplicated CSV content, and point records for Rack or Bias."""
    body_parts: List[str] = []
    candidates: List[Dict[str, float]] = []

    for i in range(len(points) - 1):
        p1 = points[i]
        p2 = points[i + 1]

        t1 = p1["gps_time"]
        t2 = p2["gps_time"]
        if t1 is not None and t2 is not None:
            gap = t2 - t1
            if gap < 0:
                gap += 86400
            if gap > MAX_GAP_SECONDS:
                continue

        val = p1[metric_key]
        if val is None:
            continue
        abs_val = abs(val)

        if p1["lon"] != p2["lon"] or p1["lat"] != p2["lat"]:
            style = _style_url(abs_val, threshold)
            body_parts.append(
                f"    <Placemark>\n"
                f"      <styleUrl>{style}</styleUrl>\n"
                f"      <LineString>\n"
                f"        <coordinates>\n"
                f"          {p1['lon']},{p1['lat']},0\n"
                f"          {p2['lon']},{p2['lat']},0\n"
                f"        </coordinates>\n"
                f"      </LineString>\n"
                f"    </Placemark>\n"
            )

        if abs_val > threshold:
            candidates.append(
                {"lat": p1["lat"], "lon": p1["lon"], "val": val, "abs_val": abs_val}
            )

    dedup_points, stats = _deduplicate_candidates(candidates, label_prefix)

    csv_rows: List[List[Any]] = []
    for pt in dedup_points:
        body_parts.append(
            f"    <Placemark>\n"
            f"      <name>{pt.point_name}</name>\n"
            f"      <styleUrl>#style_red_spot</styleUrl>\n"
            f"      <Point>\n"
            f"        <coordinates>{pt.longitude},{pt.latitude},0</coordinates>\n"
            f"      </Point>\n"
            f"    </Placemark>\n"
        )
        csv_rows.append([pt.point_name, pt.latitude, pt.longitude, pt.value])

    kml_content = _build_kml_document(doc_name, body_parts)
    csv_content = serialize_csv(
        ["Point Name", "Latitude", "Longitude", csv_value_header], csv_rows
    )
    return kml_content, csv_content, dedup_points, stats


# ── Main Public Entry Points ─────────────────────────────────────────────────

def analyze_bytes(
    data: bytes,
    filename: str,
    *,
    dataset_label: Optional[str] = None,
    preset: str = "official",
    thresholds: Optional[Sequence[float]] = None,
    sheet_name: Optional[str] = None,
    include_route_segments: bool = False,
) -> AnalysisResult:
    """
    Execute the complete Haul Road Undulations pipeline on uploaded CSV or Excel bytes.

    Parameters
    ----------
    data : bytes
        Raw bytes of the uploaded .csv, .xlsx, .xlsm, or .xls file.
    filename : str
        Original filename (used for extension detection and default naming).
    dataset_label : str, optional
        Short human label (e.g., 'Nov5', 'Nov8'). Auto-inferred from filename if omitted.
    preset : str, default 'official'
        'official' ([14.0, 14.5, 16.1, 17.5, 18.9] per Base_Scripts/prompt.md)
        or 'integer_bands' ([14.0, 16.0, 17.0, 18.0]). Ignored if `thresholds` is given.
    thresholds : Sequence[float], optional
        Custom list of kPa thresholds to evaluate (overrides `preset`).
    sheet_name : str, optional
        Excel worksheet name (defaults to the active / first sheet).
    include_route_segments : bool, default False
        When True, populates `result.route_segments` for interactive web map plotting.
    """
    if not data:
        raise UndulationAnalysisError("Uploaded file is empty.")

    raw_header, raw_rows = load_tabular_bytes(data, filename, sheet_name=sheet_name)
    proc_header, proc_rows, calculated = ensure_rack_and_bias(raw_header, raw_rows)
    header_clean = [h.strip() for h in proc_header]

    missing_gps = [col for col in REQUIRED_GPS_COLUMNS if col not in header_clean]
    if missing_gps:
        raise UndulationAnalysisError(
            f"Dataset is missing required GPS columns: {', '.join(missing_gps)}"
        )

    rack_idx = header_clean.index("Rack")
    bias_idx = header_clean.index("Bias")
    lat_idx = header_clean.index("GPS_Latitude")
    lon_idx = header_clean.index("GPS_Longitude")
    gps_time_idx = header_clean.index("GPS_Time")

    resolved_label = (
        sanitize_slug(dataset_label) if dataset_label else infer_dataset_label(filename)
    )
    stem = os.path.splitext(os.path.basename(filename))[0]
    processed_csv_filename = (
        f"{stem}.csv" if stem.endswith("_processed") else f"{stem}_processed.csv"
    )
    processed_csv_content = serialize_csv(proc_header, proc_rows)

    threshold_configs = (
        build_custom_thresholds(thresholds)
        if thresholds is not None
        else get_preset_thresholds(preset)
    )

    # Parse GPS + telemetry rows once and reuse across all thresholds
    points: List[Dict[str, Any]] = []
    max_abs_rack = 0.0
    max_abs_bias = 0.0
    min_lat = float("inf")
    max_lat = float("-inf")
    min_lon = float("inf")
    max_lon = float("-inf")

    for row in proc_rows:
        try:
            lat = parse_coordinate(row[lat_idx])
            lon = parse_coordinate(row[lon_idx])
            if lat is None or lon is None:
                continue

            gps_time = parse_gps_time(row[gps_time_idx])
            try:
                rack_val: Optional[float] = float(row[rack_idx])
                if abs(rack_val) > max_abs_rack:
                    max_abs_rack = abs(rack_val)
            except (ValueError, TypeError):
                rack_val = None

            try:
                bias_val: Optional[float] = float(row[bias_idx])
                if abs(bias_val) > max_abs_bias:
                    max_abs_bias = abs(bias_val)
            except (ValueError, TypeError):
                bias_val = None

            if lat < min_lat:
                min_lat = lat
            if lat > max_lat:
                max_lat = lat
            if lon < min_lon:
                min_lon = lon
            if lon > max_lon:
                max_lon = lon

            points.append(
                {
                    "lat": lat,
                    "lon": lon,
                    "gps_time": gps_time,
                    "rack": rack_val,
                    "bias": bias_val,
                }
            )
        except IndexError:
            continue

    # Compute route-level diagnostics (and optional interactive map segments)
    route_segment_count = 0
    session_splits = 0
    route_segments: List[Dict[str, Any]] = []

    for i in range(len(points) - 1):
        p1 = points[i]
        p2 = points[i + 1]
        t1, t2 = p1["gps_time"], p2["gps_time"]
        if t1 is not None and t2 is not None:
            gap = t2 - t1
            if gap < 0:
                gap += 86400
            if gap > MAX_GAP_SECONDS:
                session_splits += 1
                continue
        if p1["lon"] != p2["lon"] or p1["lat"] != p2["lat"]:
            route_segment_count += 1
            if include_route_segments:
                route_segments.append(
                    {
                        "lat1": p1["lat"],
                        "lon1": p1["lon"],
                        "lat2": p2["lat"],
                        "lon2": p2["lon"],
                        "rack": p1["rack"],
                        "bias": p1["bias"],
                    }
                )

    bounds = (
        {
            "min_lat": min_lat,
            "max_lat": max_lat,
            "min_lon": min_lon,
            "max_lon": max_lon,
        }
        if points
        else None
    )

    threshold_outputs: Dict[str, ThresholdOutput] = {}
    for cfg in threshold_configs:
        suffix = cfg.kml_doc_suffix(resolved_label)
        rack_kml, rack_csv, rack_pts, rack_stats = _generate_metric_output(
            points=points,
            metric_key="rack",
            threshold=cfg.value,
            label_prefix="R",
            doc_name=f"Rack Analysis {suffix}",
            csv_value_header="Rack Value (kPa)",
        )
        bias_kml, bias_csv, bias_pts, bias_stats = _generate_metric_output(
            points=points,
            metric_key="bias",
            threshold=cfg.value,
            label_prefix="B",
            doc_name=f"Bias Analysis {suffix}",
            csv_value_header="Bias Value (kPa)",
        )
        threshold_outputs[cfg.key] = ThresholdOutput(
            config=cfg,
            folder_name=cfg.folder_name(resolved_label),
            rack_kml_filename=cfg.rack_kml_filename(resolved_label),
            bias_kml_filename=cfg.bias_kml_filename(resolved_label),
            rack_csv_filename="Rack_High_Pressure.csv",
            bias_csv_filename="Bias_High_Pressure.csv",
            rack_kml_content=rack_kml,
            bias_kml_content=bias_kml,
            rack_csv_content=rack_csv,
            bias_csv_content=bias_csv,
            rack_points=rack_pts,
            bias_points=bias_pts,
            rack_dedup_stats=rack_stats,
            bias_dedup_stats=bias_stats,
        )

    return AnalysisResult(
        source_filename=os.path.basename(filename),
        dataset_label=resolved_label,
        processed_csv_filename=processed_csv_filename,
        processed_csv_content=processed_csv_content,
        rack_bias_calculated=calculated,
        total_rows=len(proc_rows),
        valid_gps_points=len(points),
        route_segment_count=route_segment_count,
        session_splits=session_splits,
        max_abs_rack_kpa=max_abs_rack,
        max_abs_bias_kpa=max_abs_bias,
        bounds=bounds,
        thresholds=threshold_outputs,
        route_segments=route_segments,
    )


def analyze_file(
    file_or_path: Union[str, os.PathLike[str], BinaryIO],
    filename: Optional[str] = None,
    **kwargs: Any,
) -> AnalysisResult:
    """Convenience wrapper accepting either a filesystem path or an open binary file stream."""
    if isinstance(file_or_path, (str, os.PathLike)):
        path_str = os.fspath(file_or_path)
        with open(path_str, "rb") as fh:
            data = fh.read()
        resolved_name = filename or os.path.basename(path_str)
    else:
        data = file_or_path.read()
        resolved_name = filename or getattr(file_or_path, "name", "uploaded.csv")
    return analyze_bytes(data, resolved_name, **kwargs)
