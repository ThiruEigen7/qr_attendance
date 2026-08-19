# QR-Based Attendance System

A lightweight, database-free, GPS-geofenced QR attendance web application built with Flask and openpyxl.

## Features
- **Faculty Dashboard (`/faculty`)**: One-click to start/close attendance sessions, display dynamic QR codes for classroom projectors, and download `.xlsx` spreadsheets.
- **Student Scan Page (`/scan?class=...`)**: Mobile-friendly form requesting GPS location to verify physical campus presence.
- **Geofencing Verification**: Verifies student coordinates against campus center point and radius.
- **Anti-Fraud Controls**:
  - One submission per device/IP per class per day.
  - One submission per roll number per class per day.
- **Render Ready**: Configured with Gunicorn and reverse proxy header support for HTTPS.

---

## File Structure

```
attendance_system/
├── server.py              # Flask application & core attendance logic
├── gunicorn.conf.py       # Production server configuration for Render
├── requirements.txt       # Dependencies
├── DEPLOY.md              # Deployment guide
├── templates/
│   ├── faculty.html       # Faculty dashboard
│   ├── qr_display.html    # Full-screen projector view
│   ├── scan.html          # Student mobile attendance submission page
│   └── scan_closed.html   # Notice shown when attendance session is closed
├── attendance/            # Generated Excel spreadsheets (.gitkeep)
├── qr_codes/              # Generated QR code images (.gitkeep)
└── sessions/              # Active session state JSON files (.gitkeep)
```

---

## Quick Start (Local)

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Start development server
python server.py
```
Open `http://localhost:5000/faculty` in your browser.

---

## Deployment
See [DEPLOY.md](file:///home/que-arch/Downloads/attendance_system/DEPLOY.md) for full step-by-step instructions on deploying to **Render**.
