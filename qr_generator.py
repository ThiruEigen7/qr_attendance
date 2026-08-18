"""
Run this once each day (or class period) to generate fresh QR codes.
Faculty displays the relevant PNG on the classroom projector/screen.

Usage:
    python qr_generator.py
"""

import qrcode
from datetime import date
import os

# CHANGE THIS to your server's actual address.
# - If testing on the same WiFi: use your laptop's local IP, e.g. "http://192.168.1.10:5000"
# - If deployed: use your real domain, e.g. "https://attendance.yourcollege.edu"
SERVER_URL = "http://192.168.1.10:5000"

CLASSES = ["Partha", "Kaveri", "Sh1","Sh2"]

OUTPUT_DIR = "qr_codes"
os.makedirs(OUTPUT_DIR, exist_ok=True)

today = date.today().isoformat()

for cls in CLASSES:
    url = f"{SERVER_URL}/scan?class={cls}"
    img = qrcode.make(url)
    filepath = os.path.join(OUTPUT_DIR, f"{cls}.png")
    img.save(filepath)
    print(f"Generated QR for {cls} -> {filepath}  ({url})")

print(f"\nAll QR codes generated for {today}. Display the relevant PNG in each classroom.")
