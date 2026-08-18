"""
Simple QR-based Attendance System
- One submission per IP per QR code (class) per day
- Geofencing (must be physically inside CIT campus radius)
- One submission per roll number per class per day (checked against Excel itself)
- No database - Excel file is the storage
"""

from flask import Flask, request, jsonify, render_template, send_file, abort
from openpyxl import Workbook, load_workbook
from math import radians, sin, cos, sqrt, atan2
from datetime import datetime, date
import os

app = Flask(__name__)

# ------------------------------------------------------------------
# CONFIG
# ------------------------------------------------------------------

# Chennai Institute of Technology, Kundrathur, Chennai (Puduppair)
# Center: Google Maps pin for CIT campus
# Radius: ~209m to farthest campus edge (TCS iON / southwest) + ~40m GPS buffer
#CIT_LAT = 12.972616
#CIT_LNG = 80.045238
CIT_LAT = 13.004161
CIT_LNG = 80.093653
GEOFENCE_RADIUS_METERS = 300

# Classrooms - reuse the same campus geofence for all classes for now.
# (If you want per-building precision later, give each class its own lat/lng.)
CLASSES = ["Partha", "Kaveri", "Sh1","Sh2"]

DEPARTMENTS = [
    "CSE",
    "IT",
    "AIDS",
    "AIML",
    "CSBS",
    "CZ",
    "ECE",
    "EEE",
    "MECH",
    "MCT",
    "ACT",
    "BME",
    "CIVIL",
    "VLSI",
]

SHEET_HEADERS = ["Roll No", "Name", "Dept", "Place", "Timestamp", "IP"]

# Locality zones around CIT (most specific first).
PLACE_ZONES = [
    {"name": "CIT Campus, Puduppair", "lat": 12.972616, "lng": 80.045238, "radius_m": 400},
    {"name": "Puduppair", "lat": 12.9705, "lng": 80.0445, "radius_m": 2500},
    {"name": "Kundrathur", "lat": 12.9578, "lng": 80.0842, "radius_m": 5000},
    {"name": "Moulivakkam", "lat": 12.9650, "lng": 80.0620, "radius_m": 3500},
    {"name": "Kolapakkam", "lat": 12.9780, "lng": 80.0380, "radius_m": 3000},
]

ATTENDANCE_DIR = "attendance"
os.makedirs(ATTENDANCE_DIR, exist_ok=True)


# ------------------------------------------------------------------
# HELPERS
# ------------------------------------------------------------------

def haversine(lat1, lng1, lat2, lng2):
    """Distance in meters between two GPS points."""
    R = 6371000
    dlat = radians(lat2 - lat1)
    dlng = radians(lng2 - lng1)
    a = sin(dlat / 2) ** 2 + cos(radians(lat1)) * cos(radians(lat2)) * sin(dlng / 2) ** 2
    return R * 2 * atan2(sqrt(a), sqrt(1 - a))


def get_sheet_path(class_name, session_date):
    return os.path.join(ATTENDANCE_DIR, f"{class_name}_{session_date}.xlsx")


def resolve_place(lat, lng):
    """Map GPS coordinates to the nearest known locality name."""
    for zone in PLACE_ZONES:
        if haversine(lat, lng, zone["lat"], zone["lng"]) <= zone["radius_m"]:
            return zone["name"]

    nearest = min(
        PLACE_ZONES,
        key=lambda zone: haversine(lat, lng, zone["lat"], zone["lng"]),
    )
    if haversine(lat, lng, nearest["lat"], nearest["lng"]) <= 8000:
        return nearest["name"]
    return "Unknown area"


def format_place(lat, lng):
    place_name = resolve_place(lat, lng)
    return f"{place_name} ({lat:.6f}, {lng:.6f})"


def ensure_sheet_headers(ws):
    headers = [cell.value for cell in ws[1]]
    if headers == SHEET_HEADERS:
        return
    if headers and headers[3] == "Place (Coordinates)":
        ws.cell(1, 4, "Place")
        return
    if headers == ["Roll No", "Name", "Place (Coordinates)", "Timestamp", "IP"]:
        ws.insert_cols(3)
        ws.cell(1, 3, "Dept")
        return
    if ws.max_row == 0 or not headers[0]:
        for col, header in enumerate(SHEET_HEADERS, start=1):
            ws.cell(1, col, header)


def get_or_create_sheet(class_name, session_date):
    path = get_sheet_path(class_name, session_date)
    if os.path.exists(path):
        wb = load_workbook(path)
        ws = wb.active
        ensure_sheet_headers(ws)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = class_name
        ws.append(SHEET_HEADERS)
    return wb, ws, path


def get_client_ip():
    student_ip = request.headers.get('X-Forwarded-For', request.remote_addr)
    if isinstance(student_ip, str):
        student_ip = student_ip.split(',')[0].strip()
    return student_ip


def ip_already_marked(ws, student_ip):
    for row in ws.iter_rows(min_row=2, values_only=True):
        if len(row) >= 6 and row[5] and str(row[5]).strip() == student_ip:
            return True
    return False


def roll_already_marked(ws, roll_no):
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and str(row[0]).strip().lower() == roll_no.strip().lower():
            return True
    return False


def parse_session_date(date_str=None):
    if not date_str:
        return date.today()
    try:
        return datetime.strptime(date_str, "%Y-%m-%d").date()
    except ValueError:
        return None


def count_attendance(class_name, session_date):
    path = get_sheet_path(class_name, session_date.isoformat())
    if not os.path.exists(path):
        return 0
    wb = load_workbook(path, read_only=True)
    ws = wb.active
    count = max(ws.max_row - 1, 0)
    wb.close()
    return count


def get_faculty_summary(session_date):
    session_key = session_date.isoformat()
    summary = []
    for class_name in CLASSES:
        filename = f"{class_name}_{session_key}.xlsx"
        path = get_sheet_path(class_name, session_key)
        has_file = os.path.exists(path)
        summary.append({
            "class_name": class_name,
            "count": count_attendance(class_name, session_date) if has_file else 0,
            "filename": filename,
            "has_file": has_file,
        })
    return summary


# ------------------------------------------------------------------
# ROUTES
# ------------------------------------------------------------------

@app.route('/scan')
def scan():
    """Page opened when student scans the classroom QR code."""
    class_name = request.args.get('class', '')
    if class_name not in CLASSES:
        return "Invalid class QR code.", 400
    return render_template('scan.html', class_name=class_name, departments=DEPARTMENTS)


@app.route('/submit', methods=['POST'])
def submit():
    data = request.get_json(force=True)

    roll_no = str(data.get('roll', '')).strip()
    name = str(data.get('name', '')).strip()
    dept = str(data.get('dept', '')).strip()
    class_name = data.get('class', '')
    lat = data.get('lat')
    lng = data.get('lng')

    # --- basic validation ---
    if not roll_no or not name or not dept:
        return jsonify({"status": "error", "message": "Roll number, name, and department are required."}), 400

    if dept not in DEPARTMENTS:
        return jsonify({"status": "error", "message": "Please select a valid department."}), 400

    if class_name not in CLASSES:
        return jsonify({"status": "error", "message": "Invalid class."}), 400

    if lat is None or lng is None:
        return jsonify({"status": "error", "message": "Location not received. Enable GPS and try again."}), 400

    student_ip = get_client_ip()

    # --- 1. Geofencing ---
    try:
        lat = float(lat)
        lng = float(lng)
    except (TypeError, ValueError):
        return jsonify({"status": "error", "message": "Invalid location data."}), 400

    distance = haversine(lat, lng, CIT_LAT, CIT_LNG)
    if distance > GEOFENCE_RADIUS_METERS:
        return jsonify({
            "status": "error",
            "message": f"You are outside the campus geofence ({int(distance)}m away). Attendance not allowed."
        }), 403

    # --- 2. Load today's sheet for this class ---
    session_date = date.today().isoformat()
    wb, ws, path = get_or_create_sheet(class_name, session_date)

    # --- 3. One submission per IP per QR code (class) per day ---
    if ip_already_marked(ws, student_ip):
        return jsonify({
            "status": "error",
            "message": f"This device has already submitted attendance for {class_name} today."
        }), 409

    # --- 4. One submission per roll number per class per day ---
    if roll_already_marked(ws, roll_no):
        return jsonify({
            "status": "error",
            "message": f"Attendance already submitted for Roll No {roll_no} in {class_name} today."
        }), 409

    # --- 5. Record entry ---
    place_str = format_place(lat, lng)
    timestamp = datetime.now().strftime("%H:%M:%S")
    ws.append([roll_no, name, dept, place_str, timestamp, student_ip])
    wb.save(path)

    return jsonify({
        "status": "success",
        "message": f"Attendance marked for {name} ({roll_no}, {dept}) in {class_name}."
    })


@app.route('/faculty')
def faculty_dashboard():
    """Faculty view: attendance counts and Excel downloads for all classes."""
    session_date = parse_session_date(request.args.get('date'))
    if session_date is None:
        return "Invalid date. Use YYYY-MM-DD.", 400

    summary = get_faculty_summary(session_date)
    total_count = sum(item["count"] for item in summary)
    return render_template(
        'faculty.html',
        summary=summary,
        session_date=session_date.isoformat(),
        total_count=total_count,
    )


@app.route('/faculty/download/<class_name>')
def faculty_download(class_name):
    """Download attendance Excel for a class on a given date."""
    if class_name not in CLASSES:
        abort(404)

    session_date = parse_session_date(request.args.get('date'))
    if session_date is None:
        return "Invalid date. Use YYYY-MM-DD.", 400

    path = get_sheet_path(class_name, session_date.isoformat())
    if not os.path.exists(path):
        abort(404)

    return send_file(
        path,
        as_attachment=True,
        download_name=f"{class_name}_{session_date.isoformat()}.xlsx",
    )


@app.route('/')
def index():
    return (
        "QR Attendance Server is running.<br>"
        "Faculty dashboard: <a href='/faculty'>/faculty</a><br>"
        "Generate QR codes with qr_generator.py"
    )


if __name__ == '__main__':
    # host='0.0.0.0' so it's reachable by phones on the same college WiFi
    app.run(host='0.0.0.0', port=5000, debug=True)
