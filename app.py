"""
app.py
======
Standalone Flask web application for Haul Road Gradient Analysis.
Allows users to upload haul truck telemetry files (.csv, .xlsx, .xls),
run the gradient analysis pipeline with one click, preview the Steep Red
Segments (>= 24 m), and download the three main output files:
  1. Steep Red Segments(<date>).csv
  2. Steep Red Segments Marked(<date>).kml
  3. Segment Paths Color Coded(<date>).kml
"""

import json
import os
import shutil
import uuid
from datetime import timedelta
from flask import Flask, render_template, request, jsonify, send_from_directory, abort, redirect
from werkzeug.utils import secure_filename
from processor import process_telemetry_file, DEFAULT_MIN_RED_LENGTH_M
from report_generator import generate_official_reports
from undulations_module import undulations_bp
from saas_module import (
    init_db,
    auth_bp,
    billing_bp,
    admin_bp,
    get_current_user,
    get_active_subscription,
    has_active_access,
    record_analysis_history,
)

BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR  = os.path.join(BASE_DIR, "uploads")
OUTPUT_DIR  = os.path.join(BASE_DIR, "outputs")
ALLOWED_EXT = {".csv", ".xlsx", ".xls"}

os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY") or "dev-hra-secret-key-change-in-production"
app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(days=14)
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # 100 MB max upload
app.config["TEMPLATES_AUTO_RELOAD"] = True
app.config["SEND_FILE_MAX_AGE_DEFAULT"] = 0

init_db()
app.register_blueprint(auth_bp)
app.register_blueprint(billing_bp)
app.register_blueprint(admin_bp)
app.register_blueprint(undulations_bp)


@app.before_request
def enforce_subscription_paywall():
    path = request.path or "/"
    public_exact = {"/health", "/api/undulations/health", "/login", "/signup", "/logout", "/pricing", "/api/me"}
    public_prefixes = ("/static/", "/api/billing/", "/admin", "/api/admin/")
    if path in public_exact or path.startswith(public_prefixes):
        return None

    user = get_current_user()
    is_api = path.startswith("/api/") or path.startswith("/download/")
    if not user:
        if is_api:
            return jsonify({"error": "Authentication required. Please log in."}), 401
        return redirect("/login")

    if not has_active_access(user):
        if is_api:
            return jsonify({
                "error": "Active Monthly or Yearly subscription required. Visit /pricing to subscribe."
            }), 402
        return redirect("/pricing")
    return None


@app.after_request
def add_no_cache_headers(response):
    if response.content_type and any(
        t in response.content_type for t in ("text/html", "text/css", "javascript")
    ):
        response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    return response


@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok"}), 200


@app.route("/", methods=["GET"])
def index():
    user = get_current_user()
    sub = get_active_subscription(user.id) if user else None
    return render_template("index.html", current_user=user, active_sub=sub)


@app.route("/api/process", methods=["POST"])
def api_process():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded. Please select a CSV or Excel telemetry file."}), 400

    uploaded = request.files["file"]
    if not uploaded or not uploaded.filename:
        return jsonify({"error": "Empty filename. Please choose a valid file."}), 400

    original_name = secure_filename(uploaded.filename)
    ext = os.path.splitext(original_name)[1].lower()
    if ext not in ALLOWED_EXT:
        return jsonify({
            "error": f"Unsupported file type '{ext}'. Please upload a .csv, .xlsx, or .xls file."
        }), 400

    try:
        min_len = float(request.form.get("min_length", DEFAULT_MIN_RED_LENGTH_M))
        if min_len < 1.0 or min_len > 1000.0:
            min_len = DEFAULT_MIN_RED_LENGTH_M
    except ValueError:
        min_len = DEFAULT_MIN_RED_LENGTH_M

    job_id = uuid.uuid4().hex[:12]
    job_upload_dir = os.path.join(UPLOAD_DIR, job_id)
    job_output_dir = os.path.join(OUTPUT_DIR, job_id)
    os.makedirs(job_upload_dir, exist_ok=True)
    os.makedirs(job_output_dir, exist_ok=True)

    saved_input_path = os.path.join(job_upload_dir, original_name)
    uploaded.save(saved_input_path)

    try:
        result = process_telemetry_file(
            input_path=saved_input_path,
            output_dir=job_output_dir,
            min_red_length_m=min_len,
        )
        # Persist lightweight job payload for on-demand Official PPT/PDF report generation
        with open(os.path.join(job_output_dir, "job_data.json"), "w", encoding="utf-8") as jf:
            json.dump(result, jf)

        user = get_current_user()
        if user:
            record_analysis_history(
                user_id=user.id,
                suite="gradient",
                filename=uploaded.filename,
                dataset_label=result["meta"].get("date_str", ""),
                summary={
                    "steep_red_count": result["meta"].get("steep_red_count", 0),
                    "valid_points":    result["meta"].get("valid_points", 0),
                    "steepest_ratio":  result["meta"].get("steepest_ratio", "N/A"),
                },
            )

        return jsonify({
            "job_id":          job_id,
            "filename":        uploaded.filename,
            "meta":            result["meta"],
            "files":           result["files"],
            "segments":        result["segments"],
            "track_preview":   result["track_preview"],
            "markers_preview": result["markers_preview"],
            "kml_segments":    result["kml_segments"],
        })
    except ValueError as ve:
        shutil.rmtree(job_upload_dir, ignore_errors=True)
        shutil.rmtree(job_output_dir, ignore_errors=True)
        return jsonify({"error": str(ve)}), 400
    except Exception as exc:
        shutil.rmtree(job_upload_dir, ignore_errors=True)
        shutil.rmtree(job_output_dir, ignore_errors=True)
        return jsonify({"error": f"Processing failed: {exc}"}), 500


@app.route("/api/generate-report/<job_id>", methods=["POST"])
def api_generate_report(job_id: str):
    if not job_id.isalnum():
        return jsonify({"error": "Invalid job ID."}), 400
    job_output_dir = os.path.join(OUTPUT_DIR, job_id)
    job_json_path  = os.path.join(job_output_dir, "job_data.json")
    if not os.path.isfile(job_json_path):
        return jsonify({"error": "Analysis job not found. Please upload and analyze a file first."}), 404

    try:
        with open(job_json_path, "r", encoding="utf-8") as jf:
            job_data = json.load(jf)
        report_info = generate_official_reports(job_data, job_output_dir)
        return jsonify({
            "job_id":      job_id,
            "report_pptx": report_info["report_pptx"],
            "report_pdf":  report_info["report_pdf"],
            "slide_count": report_info["slide_count"],
        })
    except Exception as exc:
        return jsonify({"error": f"Report generation failed: {exc}"}), 500


@app.route("/download/<job_id>/<path:filename>", methods=["GET"])
def download_file(job_id: str, filename: str):
    if not job_id.isalnum():
        abort(400)
    job_output_dir = os.path.join(OUTPUT_DIR, job_id)
    target = os.path.abspath(os.path.join(job_output_dir, filename))
    if not target.startswith(os.path.abspath(job_output_dir)) or not os.path.isfile(target):
        abort(404)
    return send_from_directory(job_output_dir, filename, as_attachment=True)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5050))
    host = "0.0.0.0" if os.environ.get("PORT") else "127.0.0.1"
    print(f"\n============================================================")
    print(f"  Haul Road Gradient Analysis Web App")
    print(f"  Running at: http://{host}:{port}")
    print(f"============================================================\n")
    app.run(host=host, port=port, debug=False)
