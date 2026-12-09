"""
app.py - Flask REST API for SOC Assistant
Provides endpoints for log upload, threat retrieval, stats, and report generation.
"""

import os
from functools import wraps
from dotenv import load_dotenv
from flask import Flask, request, jsonify, send_from_directory, Response, session, redirect
from flask_cors import CORS
from werkzeug.utils import secure_filename

load_dotenv()

from database        import init_db, insert_log_event, insert_threat, get_all_threats, \
                            get_all_log_events, get_threat_stats, get_top_ips, clear_all_data
from log_parser      import auto_detect_and_parse
from threat_detector import detect_threats
from report_generator import generate_report

SOC_USERNAME = os.getenv("SOC_USERNAME", "admin")
SOC_PASSWORD = os.getenv("SOC_PASSWORD", "soc@2026")

# ---------------------------------------------------------------------------
# App setup
# ---------------------------------------------------------------------------
BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
FRONTEND_DIR = os.path.join(BASE_DIR, "..", "frontend")
UPLOAD_FOLDER = os.path.join(BASE_DIR, "uploads")
SAMPLE_LOGS_DIR = os.path.join(BASE_DIR, "sample_logs")

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

app = Flask(__name__, static_folder=FRONTEND_DIR)
app.secret_key = os.getenv("SECRET_KEY", "change-me-in-production")
CORS(app, supports_credentials=True)

ALLOWED_EXTENSIONS = {"log", "txt"}

@app.after_request
def add_header(response):
    response.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
    response.headers["Pragma"] = "no-cache"
    response.headers["Expires"] = "0"
    return response

# ---------------------------------------------------------------------------
# Auth helpers
# ---------------------------------------------------------------------------
def login_required(f):
    """Decorator: redirect to login if not authenticated."""
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("authenticated"):
            # API requests get 401; page requests get redirect
            if request.path.startswith("/api/"):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect("/login")
        return f(*args, **kwargs)
    return decorated

def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


# ---------------------------------------------------------------------------
# Serve Frontend
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Auth Routes
# ---------------------------------------------------------------------------
@app.route("/login")
def serve_login():
    if session.get("authenticated"):
        return redirect("/")
    return send_from_directory(FRONTEND_DIR, "login.html")

@app.route("/api/auth/login", methods=["POST"])
def api_login():
    data = request.get_json(silent=True) or {}
    username = data.get("username", "").strip()
    password = data.get("password", "").strip()
    if username == SOC_USERNAME and password == SOC_PASSWORD:
        session["authenticated"] = True
        session["username"] = username
        return jsonify({"status": "success", "username": username})
    return jsonify({"error": "Invalid username or password"}), 401

@app.route("/api/auth/logout", methods=["POST"])
def api_logout():
    session.clear()
    return jsonify({"status": "success", "message": "Logged out"})

@app.route("/api/auth/check", methods=["GET"])
def api_auth_check():
    if session.get("authenticated"):
        return jsonify({"authenticated": True, "username": session.get("username")})
    return jsonify({"authenticated": False}), 401

# ---------------------------------------------------------------------------
# Static Routes (protected)
# ---------------------------------------------------------------------------
@app.route("/")
@login_required
def serve_index():
    return send_from_directory(FRONTEND_DIR, "index.html")

@app.route("/<path:filename>")
def serve_static(filename):
    # Allow login page and its assets without auth
    public = {"login.html", "login.css"}
    if filename in public or filename.startswith("favicon"):
        return send_from_directory(FRONTEND_DIR, filename)
    if not session.get("authenticated"):
        return redirect("/login")
    return send_from_directory(FRONTEND_DIR, filename)


# ---------------------------------------------------------------------------
# API: Upload & Analyze Log File
# ---------------------------------------------------------------------------
@app.route("/api/analyze", methods=["POST"])
def analyze_log():
    """
    Accepts: multipart/form-data with a 'file' field OR JSON with 'sample' key.
    Clears previous data, parses the log, detects threats, stores results.
    """
    content = None
    filename = ""

    data = request.get_json(silent=True) or {}

    if "file" in request.files:
        file = request.files["file"]
        if file.filename == "":
            return jsonify({"error": "No file selected"}), 400
        if not allowed_file(file.filename):
            return jsonify({"error": "Only .log and .txt files are allowed"}), 400
        filename = secure_filename(file.filename)
        content  = file.read().decode("utf-8", errors="ignore")

    elif "url" in data:
        url = data["url"].strip()
        if not url.startswith(("http://", "https://")):
            return jsonify({"error": "Invalid URL. Must start with http:// or https://"}), 400
        
        # If the URL points to our live_log endpoint, read directly from sample_logs instantly
        if "/api/live_log/" in url:
            filename = url.split("/")[-1].split("?")[0]
            sample_path = os.path.join(SAMPLE_LOGS_DIR, filename)
            if not os.path.exists(sample_path):
                return jsonify({"error": f"Live log file '{filename}' not found"}), 404
            with open(sample_path, "r", encoding="utf-8", errors="ignore") as f:
                content = f.read()
        else:
            try:
                import requests
                import urllib3
                urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
                resp = requests.get(url, verify=False, timeout=10)
                resp.raise_for_status()
                content = resp.text
                filename = url.split("/")[-1].split("?")[0] or "online_log.log"
            except Exception as e:
                return jsonify({"error": f"Failed to fetch online log: {str(e)}"}), 400

    elif "sample" in data:
        sample_name = data["sample"]
        sample_path = os.path.join(SAMPLE_LOGS_DIR, sample_name)
        if not os.path.exists(sample_path):
            return jsonify({"error": f"Sample log '{sample_name}' not found"}), 404
        with open(sample_path, "r", encoding="utf-8", errors="ignore") as f:
            content = f.read()
        filename = sample_name

    else:
        return jsonify({"error": "Provide a log file, URL, or sample name"}), 400

    # ── Parse ────────────────────────────────────────────────────────────
    events, log_format = auto_detect_and_parse(content)
    if not events:
        return jsonify({"error": "No recognizable log entries found in the file."}), 422

    # ── Detect threats (fast, rule-based) ────────────────────────────────
    threats = detect_threats(events)

    # ── Save log events immediately ──────────────────────────────────────
    for ev in events:
        insert_log_event(
            ev["timestamp"], ev["log_type"], ev["source_ip"],
            ev["username"], ev["event_type"], ev["raw_line"]
        )

    # ── Resolve GeoIP immediately so map markers appear instantly! ───────
    from geoip import get_geoip_batch
    threat_ips = [t["source_ip"] for t in threats]
    geo_results = get_geoip_batch(threat_ips)

    for t in threats:
        lat, lon, country, city = geo_results.get(t["source_ip"], (None, None, None, None))
        insert_threat(
            t["threat_type"], t["severity"], t["source_ip"], t["username"],
            t["description"], t["ai_explanation"], t["event_count"],
            t["first_seen"], t["last_seen"],
            lat=lat, lon=lon, country=country, city=city
        )

    # ── Background enrichment: AI explanations only (async) ──────────────
    import threading
    def enrich_in_background(threats_snapshot):
        try:
            from database import get_connection
            import concurrent.futures

            def get_ai(t):
                from threat_detector import _get_ai_explanation
                return t, _get_ai_explanation(t["threat_type"], t["description"])

            with concurrent.futures.ThreadPoolExecutor(max_workers=6) as ex:
                ai_results = list(ex.map(get_ai, threats_snapshot))

            conn = get_connection()
            for t, ai_exp in ai_results:
                conn.execute("""
                    UPDATE threats
                    SET ai_explanation=?
                    WHERE source_ip=? AND threat_type=? AND first_seen=?
                """, (ai_exp, t["source_ip"], t["threat_type"], t["first_seen"]))
            conn.commit()
            conn.close()
            print(f"[BG] Enriched {len(threats_snapshot)} threats with AI.")
        except Exception as e:
            print(f"[BG] Enrichment error: {e}")

    if threats:
        threading.Thread(target=enrich_in_background, args=(threats,), daemon=True).start()

    return jsonify({
        "status":        "success",
        "filename":      filename,
        "log_format":    log_format,
        "events_parsed": len(events),
        "threats_found": len(threats),
    })


# ---------------------------------------------------------------------------
# API: Clear History (Manual user trigger only)
# ---------------------------------------------------------------------------
@app.route("/api/clear", methods=["POST"])
def clear_history():
    """Manually clears all log events and threats from the database when requested by user."""
    clear_all_data()
    return jsonify({"status": "success", "message": "History cleared successfully"})


# ---------------------------------------------------------------------------
# API: Get Threats
# ---------------------------------------------------------------------------
@app.route("/api/threats", methods=["GET"])
def api_threats():
    return jsonify(get_all_threats())


# ---------------------------------------------------------------------------
# API: Get Log Events
# ---------------------------------------------------------------------------
@app.route("/api/logs", methods=["GET"])
def api_logs():
    return jsonify(get_all_log_events(limit=300))


# ---------------------------------------------------------------------------
# API: Dashboard Stats
# ---------------------------------------------------------------------------
@app.route("/api/stats", methods=["GET"])
def api_stats():
    return jsonify({
        "severity_counts": get_threat_stats(),
        "top_ips":         get_top_ips(10),
    })


# ---------------------------------------------------------------------------
# API: List Sample Logs
# ---------------------------------------------------------------------------
@app.route("/api/samples", methods=["GET"])
def api_samples():
    try:
        files = [f for f in os.listdir(SAMPLE_LOGS_DIR) if f.endswith((".log", ".txt"))]
    except FileNotFoundError:
        files = []
    return jsonify(files)


# ---------------------------------------------------------------------------
# API: Generate & Download Report
# ---------------------------------------------------------------------------
@app.route("/api/report", methods=["GET"])
def api_report():
    threats = get_all_threats()
    if not threats:
        return jsonify({"error": "No threats to report. Analyze a log file first."}), 404
    stats   = get_threat_stats()
    top_ips = get_top_ips()
    report  = generate_report(threats, stats, top_ips)
    return Response(
        report,
        mimetype="text/plain",
        headers={"Content-Disposition": "attachment; filename=soc_incident_report.txt"}
    )


# ---------------------------------------------------------------------------
# API: Serve Raw Live Log Files over HTTP for Online URL Testing
# ---------------------------------------------------------------------------
@app.route("/api/live_log/<filename>", methods=["GET"])
def serve_live_log(filename):
    """Returns raw text of sample logs over HTTP for live URL testing."""
    sample_path = os.path.join(SAMPLE_LOGS_DIR, filename)
    if not os.path.exists(sample_path):
        return jsonify({"error": f"Live log file '{filename}' not found"}), 404
    with open(sample_path, "r", encoding="utf-8", errors="ignore") as f:
        content = f.read()
    return content, 200, {"Content-Type": "text/plain; charset=utf-8"}


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    init_db()
    print("\n" + "="*55)
    print("  [SOC Assistant] AI Security Log Analyzer")
    print("="*55)
    print("  Dashboard: http://localhost:5000")
    print("  Press Ctrl+C to stop the server")
    print("="*55 + "\n")
    app.run(debug=False, host="0.0.0.0", port=5000)
