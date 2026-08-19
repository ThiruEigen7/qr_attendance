# Deployment Guide — QR Attendance System

## Deploying on Render (Recommended)

Render provides free HTTPS hosting, which is essential because mobile browsers require HTTPS to allow GPS location access.

### 1. Push Code to GitHub
Ensure all your files are committed and pushed to your GitHub repository.

### 2. Create Web Service on Render
1. Go to [Render Dashboard](https://dashboard.render.com/) and click **New +** -> **Web Service**.
2. Connect your GitHub repository.
3. Configure the service settings:
   - **Name**: `qr-attendance` (or your preferred name)
   - **Language**: `Python 3`
   - **Branch**: `main`
   - **Region**: Any (e.g. `Oregon (US West)` or `Singapore`)
   - **Root Directory**: *(Leave empty)*
   - **Build Command**: `pip install -r requirements.txt`
   - **Start Command**: `gunicorn server:app`
   - **Instance Type**: `Free`

### 3. Environment Variables on Render
- **Required?** **No.** Render automatically sets `PORT`, and default campus coordinates and classroom names are built into the app.
- **Optional Environment Variables:**
  If you want to customize values from the Render dashboard without editing code, you can add:

  | Variable | Default Value | Description |
  |---|---|---|
  | `GEOFENCE_RADIUS_METERS` | `800` | Campus radius in meters |
  | `CIT_LAT` | `12.972616` | Campus center latitude |
  | `CIT_LNG` | `80.045238` | Campus center longitude |
  | `CLASSES` | `Partha,Kaveri,Sh1,Sh2,F1,F2,F3` | Comma-separated class names |
  | `FLASK_DEBUG` | `0` | Debug mode (keep 0 for production) |

### 4. Important: Free Tier Ephemeral Storage Note
Render's Free Web Service spins down after 15 minutes of inactivity and disk changes reset on reboot.
- **Workflow**: During class, faculty opens the session and displays the QR code.
- **At the end of class**: Faculty must click **Download Excel** on `/faculty` to save the attendance spreadsheet.

---

## Daily Faculty Workflow

1. Go to `https://<your-render-subdomain>.onrender.com/faculty`.
2. Click **Open Attendance** for the classroom.
3. Click **Display** to project the live QR code on the projector or screen.
4. Students scan the QR code on their phones, grant GPS permission, fill in roll number/name/dept, and submit.
5. Click **Close** when the lecture ends.
6. Click **Download Excel** to save the attendance sheet locally.

---

## Local Development

```bash
# 1. Create virtual environment & install dependencies
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt

# 2. Run local development server
python server.py
```
Open `http://localhost:5000/faculty` in your browser.
