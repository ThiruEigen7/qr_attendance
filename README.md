# QR-Based Attendance System (Simple, No-DB Version)

## What this does
- Faculty generates a QR code per class per day.
- Student scans it → opens a mobile page → enters roll no + name → GPS auto-captured.
- Server checks:
  1. **IP restriction** — must be on college WiFi subnet.
  2. **Geofencing** — must be physically within campus radius (Chennai Institute of Technology coordinates preloaded).
  3. **One submission per roll number per class per day** — checked directly against that day's Excel file.
- Valid entries are appended to `attendance/ClassX_YYYY-MM-DD.xlsx` with columns:
  **Roll No | Name | Place (Coordinates) | Timestamp**

## Setup

```bash
pip install flask openpyxl qrcode
```

## Before running: configure two things in `server.py`

1. **`ALLOWED_IP_PREFIX`** — set this to your actual college WiFi subnet.
   Find it by connecting a laptop to college WiFi and running `ipconfig` (Windows) or `ifconfig`/`ip a` (Mac/Linux) — look for the IPv4 address, e.g. `192.168.0.x` → prefix is `"192.168.0."`.

2. **`GEOFENCE_RADIUS_METERS`** — currently set to 200m around the CIT coordinates found for you (12.971581, 80.043419). Walk to the actual classroom/block with your phone's GPS app and check the real reading — campus-wide 200m may be too loose or too tight depending on your building layout. Adjust as needed.

## Running the server

```bash
python server.py
```

This starts the server on `http://0.0.0.0:5000` — reachable by any phone on the same WiFi at `http://<your-laptop-IP>:5000`.

## Generating daily QR codes (faculty)

1. Open `qr_generator.py` and set `SERVER_URL` to your laptop's local IP (e.g. `http://192.168.1.10:5000`), or your deployed domain if hosted online.
2. Run:
   ```bash
   python qr_generator.py
   ```
3. This creates `qr_codes/ClassA.png`, `ClassB.png`, `ClassC.png`. Display the relevant one on the classroom projector/screen for that class.

## Known limitations (accepted trade-offs per your simplified design)

- **No login** — a student physically present can still type a friend's roll number/name if they choose to. This design blocks *outside* proxy attendance (geofencing) and *accidental/repeat* duplicates (one-per-roll-no check), but doesn't stop deliberate in-person impersonation without adding face verification or OTP later.
- **IP restriction is a weak signal** on shared campus WiFi (many students share the same subnet, which is fine — that's expected) but can be bypassed via mobile data/VPN. It's a light extra layer, not the primary control — geofencing + duplicate-check are your real protections.
- Each class currently shares one campus-wide geofence center. If your classrooms are far apart across a large campus, consider giving each entry in `CLASSES`/`CLASS_LOCATIONS` its own lat/lng for tighter accuracy.

## File structure

```
attendance_system/
├── server.py              # Flask backend (IP check, geofencing, Excel write)
├── qr_generator.py        # Run daily to generate QR codes
├── templates/
│   └── scan.html           # Student-facing scan/submit page
├── qr_codes/                # Generated QR PNGs land here
└── attendance/               # Excel sheets land here, one per class per day
```
