"""
api_flask.py
------------
Isolated Flask Blueprint for Haul Road Undulations Analysis.
Exposes all standard /api/undulations/* routes from Undulations_WebApp_Export
plus on-demand Official PPTX & PDF report generation and disk-backed job
persistence for multi-worker Gunicorn safety on Railway.
"""

from __future__ import annotations

import os
import pickle
import shutil
import time
import uuid
from typing import Dict, List, Optional, Tuple

from flask import Blueprint, Response, abort, jsonify, request, send_from_directory

from .undulations_engine import AnalysisResult, UndulationAnalysisError, analyze_bytes
from .undulations_report import generate_undulations_reports

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
UNDULATIONS_OUT_DIR = os.path.join(BASE_DIR, "outputs", "undulations")
os.makedirs(UNDULATIONS_OUT_DIR, exist_ok=True)

JOB_TTL_SECONDS = 3600
MAX_CACHED_JOBS = 50
_JOB_STORE: Dict[str, Tuple[float, AnalysisResult]] = {}

undulations_bp = Blueprint("undulations", __name__, url_prefix="/api/undulations")


def _job_dir(job_id: str) -> str:
    return os.path.join(UNDULATIONS_OUT_DIR, job_id)


def _save_job(job_id: str, result: AnalysisResult) -> None:
    _JOB_STORE[job_id] = (time.time(), result)
    jdir = _job_dir(job_id)
    os.makedirs(jdir, exist_ok=True)
    try:
        with open(os.path.join(jdir, "result.pkl"), "wb") as f:
            pickle.dump(result, f)
    except Exception:
        pass


def _evict_expired() -> None:
    now = time.time()
    for jid in [k for k, (ts, _) in _JOB_STORE.items() if now - ts > JOB_TTL_SECONDS]:
        _JOB_STORE.pop(jid, None)
    while len(_JOB_STORE) > MAX_CACHED_JOBS:
        oldest = min(_JOB_STORE, key=lambda k: _JOB_STORE[k][0])
        _JOB_STORE.pop(oldest, None)


def _get_job(job_id: str) -> Optional[AnalysisResult]:
    if not job_id or not job_id.isalnum():
        return None
    _evict_expired()
    entry = _JOB_STORE.get(job_id)
    if entry:
        return entry[1]
    pkl_path = os.path.join(_job_dir(job_id), "result.pkl")
    if os.path.isfile(pkl_path):
        try:
            with open(pkl_path, "rb") as f:
                res = pickle.load(f)
            _JOB_STORE[job_id] = (time.time(), res)
            return res
        except Exception:
            return None
    return None


def _parse_bool(val: Optional[str]) -> bool:
    return str(val or "").strip().lower() in ("1", "true", "yes", "on")


@undulations_bp.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok", "active_jobs": len(_JOB_STORE)})


@undulations_bp.route("/analyze", methods=["POST"])
def analyze():
    if "file" not in request.files:
        return jsonify({"detail": "Missing multipart 'file' field."}), 400

    uploaded = request.files["file"]
    filename = uploaded.filename or "uploaded.csv"
    ext = os.path.splitext(filename.lower())[1]
    if ext not in (".csv", ".xlsx", ".xlsm", ".xls"):
        return jsonify({
            "detail": f"Unsupported file type '{ext}'. Please upload a .csv, .xlsx, .xlsm, or .xls telemetry file."
        }), 400

    data = uploaded.read()
    dataset_label = request.form.get("dataset_label") or None
    preset = request.form.get("preset") or "official"
    sheet_name = request.form.get("sheet_name") or None
    include_route = _parse_bool(request.form.get("include_route"))

    thresholds_raw = request.form.get("thresholds")
    parsed_thresholds: Optional[List[float]] = None
    if thresholds_raw and thresholds_raw.strip():
        try:
            parsed_thresholds = [
                float(x.strip()) for x in thresholds_raw.split(",") if x.strip()
            ]
        except ValueError:
            return jsonify({
                "detail": f"Invalid thresholds '{thresholds_raw}'. Use comma-separated numbers."
            }), 400

    try:
        # Always compute route_segments internally so Official PPT/PDF maps have full routes
        result = analyze_bytes(
            data=data,
            filename=filename,
            dataset_label=dataset_label,
            preset=preset,
            thresholds=parsed_thresholds,
            sheet_name=sheet_name,
            include_route_segments=True,
        )
    except UndulationAnalysisError as exc:
        return jsonify({"detail": str(exc)}), 400
    except Exception as exc:
        return jsonify({"detail": f"Failed to process file: {exc}"}), 500

    _evict_expired()
    job_id = uuid.uuid4().hex
    _save_job(job_id, result)

    base_url = f"/api/undulations/jobs/{job_id}/download"
    payload = result.to_summary_dict(
        base_download_url=base_url,
        include_route=include_route,
    )
    payload["job_id"] = job_id
    return jsonify(payload)


@undulations_bp.route("/jobs/<job_id>", methods=["GET"])
def get_job(job_id: str):
    result = _get_job(job_id)
    if result is None:
        return jsonify({"detail": "Job not found or expired."}), 404
    include_route = _parse_bool(request.args.get("include_route"))
    base_url = f"/api/undulations/jobs/{job_id}/download"
    payload = result.to_summary_dict(
        base_download_url=base_url,
        include_route=include_route,
    )
    payload["job_id"] = job_id
    return jsonify(payload)


@undulations_bp.route("/jobs/<job_id>/download/processed-csv", methods=["GET"])
def download_processed_csv(job_id: str):
    result = _get_job(job_id)
    if result is None:
        return jsonify({"detail": "Job not found or expired."}), 404
    return Response(
        result.processed_csv_content.encode("utf-8"),
        mimetype="text/csv; charset=utf-8",
        headers={
            "Content-Disposition": f'attachment; filename="{result.processed_csv_filename}"'
        },
    )


@undulations_bp.route("/jobs/<job_id>/download/all-zip", methods=["GET"])
def download_all_zip(job_id: str):
    result = _get_job(job_id)
    if result is None:
        return jsonify({"detail": "Job not found or expired."}), 404
    include_proc = request.args.get("include_processed_csv", "true").lower() != "false"
    zip_name, zip_bytes = result.build_full_zip(include_processed_csv=include_proc)
    return Response(
        zip_bytes,
        mimetype="application/zip",
        headers={"Content-Disposition": f'attachment; filename="{zip_name}"'},
    )


@undulations_bp.route("/jobs/<job_id>/download/<threshold_key>/zip", methods=["GET"])
def download_threshold_zip(job_id: str, threshold_key: str):
    result = _get_job(job_id)
    if result is None:
        return jsonify({"detail": "Job not found or expired."}), 404
    try:
        zip_name, zip_bytes = result.build_threshold_zip(threshold_key)
    except KeyError as exc:
        return jsonify({"detail": str(exc)}), 404
    return Response(
        zip_bytes,
        mimetype="application/zip",
        headers={"Content-Disposition": f'attachment; filename="{zip_name}"'},
    )


@undulations_bp.route("/jobs/<job_id>/download/<threshold_key>/<file_kind>", methods=["GET"])
def download_single(job_id: str, threshold_key: str, file_kind: str):
    result = _get_job(job_id)
    if result is None:
        return jsonify({"detail": "Job not found or expired."}), 404
    try:
        fname, content, mime = result.get_file(threshold_key, file_kind)
    except KeyError as exc:
        return jsonify({"detail": str(exc)}), 404
    return Response(
        content,
        mimetype=mime,
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )


@undulations_bp.route("/jobs/<job_id>/generate-report", methods=["POST"])
def generate_report(job_id: str):
    result = _get_job(job_id)
    if result is None:
        return jsonify({"detail": "Job not found or expired. Please run analysis first."}), 404

    payload_in = request.get_json(silent=True) or {}
    threshold_key = payload_in.get("threshold_key") or request.form.get("threshold_key") or None
    reports_dir = os.path.join(_job_dir(job_id), "reports")

    try:
        rep = generate_undulations_reports(
            result=result,
            output_dir=reports_dir,
            threshold_key=threshold_key,
        )
        return jsonify({
            "job_id":        job_id,
            "threshold_key": rep["threshold_key"],
            "slide_count":   rep["slide_count"],
            "report_pptx":   rep["report_pptx"],
            "report_pdf":    rep["report_pdf"],
            "pptx_url":      f"/api/undulations/jobs/{job_id}/download/report/{rep['report_pptx']}",
            "pdf_url":       f"/api/undulations/jobs/{job_id}/download/report/{rep['report_pdf']}",
        })
    except Exception as exc:
        return jsonify({"detail": f"Undulations report generation failed: {exc}"}), 500


@undulations_bp.route("/jobs/<job_id>/download/report/<path:filename>", methods=["GET"])
def download_report_file(job_id: str, filename: str):
    if not job_id or not job_id.isalnum():
        abort(400)
    reports_dir = os.path.abspath(os.path.join(_job_dir(job_id), "reports"))
    target = os.path.abspath(os.path.join(reports_dir, filename))
    if not target.startswith(reports_dir) or not os.path.isfile(target):
        abort(404)
    return send_from_directory(reports_dir, filename, as_attachment=True)


@undulations_bp.route("/jobs/<job_id>", methods=["DELETE"])
def delete_job(job_id: str):
    removed = _JOB_STORE.pop(job_id, None) is not None
    if job_id and job_id.isalnum():
        shutil.rmtree(_job_dir(job_id), ignore_errors=True)
    return jsonify({"deleted": removed, "job_id": job_id})
