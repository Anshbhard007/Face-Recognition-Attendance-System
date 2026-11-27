# FaceAttend Pro - Face Recognition Attendance Management System

A desktop attendance system written in Python. Faces are detected with **OpenCV YuNet** and recognised with **OpenCV SFace**; everything is stored in a local **SQLite** database. The GUI uses **Tkinter/ttk** (no web server, no browser).

## Project structure

```
face_attendance/
  app.py             the whole application (classes: Database, ModelManager, FaceEngine,
                     CameraThread, AttendanceService, ReportService, CredentialStore,
                     NotificationService, one class per GUI page, and App)
  requirements.txt
  README.md
  models/            ONNX models (downloaded automatically on first run)
  database/          attendance.db (created automatically on first run)
  exports/           default location offered for CSV / PDF / Excel / backups
```

`models/`, `database/` and `exports/` are created automatically when you start the app.

## 1. Install

Python 3.9+ is recommended.

```bash
pip install opencv-python numpy pandas Pillow matplotlib openpyxl reportlab twilio
```

Or: `pip install -r requirements.txt`

Tkinter ships with Python on Windows and macOS. On Debian/Ubuntu install it with `sudo apt install python3-tk`.

Optional (secure password storage in the OS keyring): `pip install keyring`

## 2. Run

```bash
python app.py
```

## 3. ONNX models

On first start the app downloads two files from the official OpenCV Model Zoo into `models/` (about 40 MB in total):

| File | Purpose |
|---|---|
| `face_detection_yunet_2023mar.onnx` | YuNet face detector |
| `face_recognition_sface_2021dec.onnx` | SFace face embeddings (128 values per face) |

The download runs in the background. If it fails (no internet, firewall), the app keeps working but camera features are disabled and **Settings -> Check / download models** shows the reason. You can also download both files manually from
<https://github.com/opencv/opencv_zoo> (folders `models/face_detection_yunet` and `models/face_recognition_sface`; the files are stored with Git-LFS, so use the "Download raw file" button) and place them in `models/` with exactly the names above.

## 4. First-time setup order

1. **Sessions & Locations** - add a few sessions (e.g. Morning Lecture) and locations (e.g. Room 101).
2. **Classes & Timetable** - create classes, then add weekly timetable entries.
3. **Enroll Person** - choose a class, fill the form, start the camera and capture at least 3 samples.
4. **Classes -> View / assign students** if someone belongs to more than one class.
5. **Live Attendance** (or press **Start attendance** on a timetable entry).

Nothing in the app is pre-filled with sample data. Every number comes from your database.

## 5. How attendance is calculated

* **Check-in** is created when a recognised person is marked. A UNIQUE constraint on *(person, date, class, session, timetable slot)* blocks duplicates.
* **Late**: the check-in is later than the scheduled start of the timetable slot plus the grace period (Settings, default 10 min). Without a timetable slot there is no scheduled time, so lateness is not evaluated.
* **Check-out** is a separate action (Live Attendance -> Action: Check-out) or an authorised manual check-out on the Records page.
* **Hours** are only calculated when both a check-in and a later check-out exist. Otherwise the report says "Not available". Hours are never estimated.
* **Scheduled days** come from the timetable x class enrolment, up to today (classes later today are not counted yet).
* **Absent (confirmed)** means attendance *was* taken for that class on that day (somebody has a record) and this person has none.
* **No data** means nobody has a record for that class that day, so absence cannot be confirmed. By default these days are excluded from the percentage. Tick *Count scheduled days with no attendance data as absent* in Settings to include them.
* Several sessions on one day count as **one** present day; they are listed separately on the Session-wise tab. A day is "Late" if the first session attended that day was late.

## 6. Email (SMTP)

Open **Email & WhatsApp -> Email (SMTP)**.

| Field | Gmail example |
|---|---|
| SMTP server | `smtp.gmail.com` |
| Port | `587` (STARTTLS) or `465` (SSL) |
| Sender / login | your full address |
| Password | an **app password** (Google Account -> Security -> 2-Step Verification -> App passwords) |

Press **Save settings**, then **Test connection** (logs in without sending) and **Send test email**. Outlook/Office 365 uses `smtp.office365.com`, port 587.

**Where the password lives:** never in SQLite. The app looks in this order: environment variable `ATTENDANCE_SMTP_PASSWORD`, the OS keyring (if `keyring` is installed and you ticked the box), then memory for the current session only.

A successful send means *the SMTP server accepted the message*. SMTP cannot confirm that it reached the inbox, and the app never claims it did.

## 7. WhatsApp (Twilio)

1. Create a Twilio account and open **Messaging -> Try it out -> Send a WhatsApp message** (the Sandbox).
2. From the recipient's phone, send the sandbox join code to the sandbox number. Each recipient must do this once.
3. In the app: **Email & WhatsApp -> WhatsApp (Twilio)**
   * Account SID: from the Twilio console
   * Auth Token: from the Twilio console (kept out of the database)
   * WhatsApp sender: the sandbox number, e.g. `+14155238886`
   * Recipient: international format, e.g. `+919876543210`
4. **Save settings -> Test connection -> Send test message**.

Notes:
* For production you need an approved WhatsApp Business sender.
* WhatsApp only allows free-form messages inside a 24-hour window after the recipient wrote to you. Business-initiated messages outside that window must use a **template approved by WhatsApp**; free-form messages may be rejected (the error appears in the log and in Alerts).
* Twilio replying "queued/accepted" is **not** delivery. Use **Notification log -> Check delivery status** to ask Twilio for the real status (delivered / read / undelivered / failed).

## 8. Environment variables

| Variable | Used for |
|---|---|
| `ATTENDANCE_SMTP_PASSWORD` | SMTP password / app password |
| `TWILIO_ACCOUNT_SID` | Twilio Account SID (overrides the field in the app) |
| `TWILIO_AUTH_TOKEN` | Twilio Auth Token |

Windows (PowerShell, current session): `$env:TWILIO_AUTH_TOKEN="xxxx"`
Windows (permanent): `setx TWILIO_AUTH_TOKEN "xxxx"` (then open a new terminal)
macOS / Linux: `export TWILIO_AUTH_TOKEN="xxxx"`

Start `python app.py` from the same terminal afterwards.

## 9. Backup and restore

**Settings -> Backup database** writes a consistent copy of the live database (SQLite backup API).
**Restore backup** validates the file first (SQLite integrity check + required tables), shows how many people/records it contains, asks for confirmation, saves a safety copy of the current data (`database/pre_restore_*.db`) and only then replaces the data. Older backups are migrated to the current schema automatically.

## 10. Optional admin PIN

Settings -> Authorisation. When a PIN is set it is required to delete people, add manual records or manual check-outs, restore backups and send parent notifications. It is stored only as a salted PBKDF2 hash. This is a convenience safeguard for a shared PC, not a full user-account system.

## 11. Limitations (please read)

* **Recognition accuracy** depends on lighting, camera quality, distance and pose. The default threshold (0.363) is the value recommended by the SFace authors for cosine similarity; tune it in Settings. Lower = more matches but more false accepts. Always test with your own people. Very similar-looking people (e.g. twins) can be confused.
* **Liveness / anti-spoofing is NOT provided.** The optional "require face movement" check only notices pixel change inside the face box. A video played on a phone also moves. Do not rely on it to stop someone holding up a photo or video. For high-security use you need a dedicated anti-spoofing model or hardware (depth/IR camera).
* **Privacy:** only 128-number embeddings are stored, not photos. Enrolment thumbnails exist only in memory until you save. Embeddings are still biometric data: protect the `database/` folder and follow your local data-protection rules and consent requirements.
* **Total hours** need a check-out. If people never check out, reports show "Not available" instead of guessing.
* **Automatic summaries** are sent only while the application is running and only if you enabled both options on the *Daily absentee summary* tab.
* **Deleting a person** removes their face data, guardian details and class membership but keeps their attendance history (stored with their own copy of ID and name). Re-using the same ID later will link to that old history.
* The app uses one local SQLite file and is intended for a single computer.

## 12. Troubleshooting

| Problem | What to try |
|---|---|
| "Cannot open camera" | Close other apps using the webcam; use **Scan cameras** on Live Attendance; try camera index 1 |
| Models missing | Settings -> Check / download models, or copy the two `.onnx` files into `models/` |
| `No module named tkinter` | `sudo apt install python3-tk` (Linux) |
| Email "Authentication failed" | Use an app password; check port/security pair (587 + STARTTLS, 465 + SSL) |
| WhatsApp error 63015/63016 | Recipient has not joined the sandbox, or a template is required |
| Faces rarely recognised | Better light, face the camera, enrol 5+ samples with small pose changes, lower the threshold slightly |
#   F a c e - R e c o g n i t i o n - A t t e n d a n c e - S y s t e m  
 